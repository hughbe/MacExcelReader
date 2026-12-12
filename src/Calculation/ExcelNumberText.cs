using System.Buffers;
using System.Globalization;

namespace MacExcelReader;

/// <summary>
/// Text that Excel reads as a number where one is needed (VALUE, arithmetic on text): any form a number can be typed in,
/// such as <c>1,234</c>, <c>$5</c>, <c>12%</c>, <c>1E3</c> or <c>" 12 "</c>, and dates and times (docs/Calculation.md).
/// </summary>
internal static class ExcelNumberText
{
    private static readonly string[] s_months =
        ["JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE", "JULY", "AUGUST", "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER"];

    private static readonly SearchValues<char> s_letters = SearchValues.Create("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz");

    // The fewest letters of a month's name a date may give.
    private const int MinMonthLetters = 3;

    public static bool TryParse(string text, out double value) => TryParse(text, out value, out int _);

    // The same, saying whether the text was a date or time rather than a number.
    public static bool TryParse(string text, out double value, out bool date)
    {
        bool parsed = TryParse(text, out value, out int format);
        date = format != 0;
        return parsed;
    }

    /// <summary>
    /// The same, with the built-in number format a typed entry of that form gets (`Typed Formats`, `Typed Entries`): a
    /// currency amount $#,##0 or, typed with a decimal point, $#,##0.00; a percentage 0% or 0.00%; any other number
    /// General (0); a date m/d/yy, d-mmm-yy, d-mmm or mmm-yy by the parts it was typed with; a time h:mm or h:mm:ss,
    /// with AM/PM when typed with it; a date with a time m/d/yy h:mm.
    /// </summary>
    public static bool TryParse(string text, out double value, out int format) => TryParse(text, DateTime.Today.Year, out value, out format);

    /// <summary>The same, a date typed with no year (d-mmm) falling in <paramref name="year"/>, the clock's.</summary>
    public static bool TryParse(string text, int year, out double value, out int format)
        => TryParse(text, ExcelVersion.Excel100, year, out value, out format);

    /// <summary>
    /// The same as a release reads it (`Arithmetic Typed` in 1.00, 1.01, 1.03, 1.04 and 1.5): Excel 1.01 reads dates in
    /// other forms, 1.03 a month and a day or two numbers as a day in the clock's year, and 1.5 commas only between
    /// groups of three digits.
    /// </summary>
    public static bool TryParse(string text, ExcelVersion version, int year, out double value, out int format)
    {
        var span = text.AsSpan().Trim(' ');
        value = 0;
        format = 0;
        if (span.IsEmpty)
        {
            return false;
        }

        if ((version < ExcelVersion.Excel150 || CommasGroupThousands(span)) && TryParseNumber(span, out value, out format))
        {
            return true;
        }

        return version switch
        {
            ExcelVersion.Excel100 => TryParseDateTime(span, year, out value, out format),
            _ => TryParseSignedDateTime101(text.AsSpan().TrimEnd(' '), year, version, out value, out format),
        };
    }

    // Excel 1.01 reads a date or time only from the text's first character, so a space before it refuses the text, and
    // Excel 1.03 takes a minus sign there, with nothing between, as a negative date or time: "-1-3" is -(3 January) and
    // "-1:30 PM" -0.5625, where "- 1-3", "--1-3" and "+1-3" are no number (`Fuzz Questions 2`, `Fuzz Questions 3`).
    private static bool TryParseSignedDateTime101(ReadOnlySpan<char> span, int year, ExcelVersion version, out double value, out int format)
    {
        (value, format) = (0, 0);
        bool negative = version >= ExcelVersion.Excel103 && span.StartsWith('-');
        if (negative)
        {
            span = span[1..];
        }

        if (span.IsEmpty || span[0] == ' ' || !TryParseDateTime101(span, year, version, timeAllowed: true, out value, out format))
        {
            return false;
        }

        if (negative)
        {
            value = ExcelArithmetic.Negate(value);
        }

        return true;
    }

    // Excel 1.5 refuses a comma not followed by at least three digits: `1,23` and `1,2` are text, `1,2345` is 12345
    // (`Value Typed 1.5`, `Commas 1.5`).
    private static bool CommasGroupThousands(ReadOnlySpan<char> span)
    {
        for (int i = span.IndexOf(','); i >= 0; i = span.IndexOf(','))
        {
            span = span[(i + 1)..];
            if (span.Length < 3 || !char.IsAsciiDigit(span[0]) || !char.IsAsciiDigit(span[1]) || !char.IsAsciiDigit(span[2]))
            {
                return false;
            }
        }

        return true;
    }

    // The built-in formats of typed numbers, dates and times (spec §7).
    private const int Currency = 5, CurrencyDecimals = 6, Percent = 7, PercentDecimals = 8, MonthDayYear = 10,
        DayMonthYear = 11, DayMonth = 12, MonthYear = 13, HourMinuteAmPm = 14, HourMinuteSecondAmPm = 15, HourMinute = 16,
        HourMinuteSecond = 17, DateAndTime = 18;

    /// <summary>
    /// A date or time as DATEVALUE and TIMEVALUE read it (Excel 1.5), the forms a typed entry takes; a date with no year
    /// is in <paramref name="year"/>.
    /// </summary>
    public static bool TryParseDateValue(string text, int year, out double serial)
    {
        return TryParseSignedDateTime101(text.AsSpan().TrimEnd(' '), year, ExcelVersion.Excel150, out serial, out _);
    }

    // A number (`Typed Entries`): in parentheses or after a sign, either negative, then a dollar sign or after it a
    // sign, each of them followed by any spaces; then what Excel's scanner reads (11.0d): digits with commas among them,
    // a decimal point, an exponent, however long the text (`Long Number Text`: 255 digits are a number), the digits past
    // the 14th dropped and the double worked out by its str2num; then a
    // percent sign, after any spaces, where there was no dollar sign. Its format: currency or percent, with decimals
    // where a decimal point was typed.
    private static bool TryParseNumber(ReadOnlySpan<char> span, out double value, out int format)
    {
        value = 0;
        format = 0;
        bool negative = false, signed = false, currency = false, percent = false;
        if (span[0] == '(' && span[^1] == ')')
        {
            negative = signed = true;
            span = span[1..^1].Trim(' ');
        }
        else if (span[0] is '+' or '-')
        {
            negative = span[0] == '-';
            signed = true;
            span = span[1..].TrimStart(' ');
        }

        if (!span.IsEmpty && span[0] == '$')
        {
            currency = true;
            span = span[1..].TrimStart(' ');
            if (!signed && !span.IsEmpty && span[0] is '+' or '-')
            {
                negative = span[0] == '-';
                span = span[1..].TrimStart(' ');
            }
        }

        if (!currency && !span.IsEmpty && span[^1] == '%')
        {
            percent = true;
            span = span[..^1].TrimEnd(' ');
        }

        if (span.IsEmpty || !(char.IsAsciiDigit(span[0]) || span[0] == '.'))
        {
            return false;
        }

        // The scanner takes the percent sign itself, straight after the digits.
        Span<char> digits = stackalloc char[span.Length + 1];
        span.CopyTo(digits);
        digits[span.Length] = '%';
        var number = percent ? digits : digits[..span.Length];
        if (Internal.ExcelDecimal.Scan(number, commas: true, percent: percent, out value) != number.Length)
        {
            value = 0;
            return false;
        }

        if (negative)
        {
            value = ExcelArithmetic.Negate(value);
        }

        bool decimals = span.Contains('.');
        format = currency ? decimals ? CurrencyDecimals : Currency : percent ? decimals ? PercentDecimals : Percent : 0;
        return true;
    }

    // A date, a time (h:mm, h:mm:ss, h with AM or PM), or a date and then, after a space, a time.
    private static bool TryParseDateTime(ReadOnlySpan<char> span, int defaultYear, out double value, out int format)
    {
        if (TryParseDate(span, defaultYear, out int length, out value, out format))
        {
            // Excel 1.00 also takes a hyphen after the date: "1-3-84-" is 3 January 1984 (`Fuzz Questions 3`).
            if (length == span.Length || span[length..] is "-")
            {
                return true;
            }

            if (span[length] == ' ' && TryParseTime(span[length..].TrimStart(' '), out double time, out _))
            {
                value += time;
                format = DateAndTime;
                return true;
            }
        }

        if (TryParseTime(span, out value, out format))
        {
            return true;
        }

        // A time, spaces and then a date: "1:30 5/6/84" is 6 May 1984 at 1:30, "1:30-5/6/84" and "1:30 Jan" text (`Text
        // Around Times`, `Time Then Date`).
        for (int cut = 1; cut < span.Length; cut++)
        {
            if (span[cut] != ' ')
            {
                continue;
            }

            var rest = span[cut..].TrimStart(' ');
            if (TryParseTime(span[..cut], out double time, out _) && TryParseDate(rest, defaultYear, out int dateLength, out value, out _)
                && dateLength == rest.Length)
            {
                value += time;
                format = DateAndTime;
                return true;
            }
        }

        (value, format) = (0, 0);
        return false;
    }

    // The kinds of part a date is typed in.
    private enum DatePart : byte
    {
        Number,
        Month,
    }

    // A date from the start of the text (`Typed Entries`): up to three parts, each a number or a month's name (its
    // first three letters, then any letters), separated by a slash, a hyphen or a comma, with any spaces around it, or
    // by spaces alone; but after two parts spaces alone end the date, a time following. Its parts give its form and
    // format: numbers m/d/yy; a day, a month and a year either way round, d-mmm-yy (`1-Jan-84`, `Jan 31, 1984`); a day
    // and a month d-mmm, in the clock's year; a month and a year mmm-yy, on the 1st (`Jan 31` is January 1931). Two
    // numbers (`1/31`) are no date.
    private static bool TryParseDate(ReadOnlySpan<char> span, int defaultYear, out int length, out double serial, out int format)
    {
        (length, serial, format) = (0, 0, 0);
        Span<int> values = stackalloc int[3];
        Span<DatePart> kinds = stackalloc DatePart[3];
        int count = 0, at = 0;
        while (true)
        {
            int start = at;
            if (at < span.Length && char.IsAsciiDigit(span[at]))
            {
                while (at < span.Length && char.IsAsciiDigit(span[at]) && at - start < 5)
                {
                    at++;
                }

                if (!int.TryParse(span[start..at], NumberStyles.None, CultureInfo.InvariantCulture, out values[count]))
                {
                    return false;
                }

                kinds[count] = DatePart.Number;
            }
            else
            {
                while (at < span.Length && char.IsAsciiLetter(span[at]))
                {
                    at++;
                }

                if (!TryMonth(span[start..at], out values[count]))
                {
                    return false;
                }

                kinds[count] = DatePart.Month;
            }

            count++;
            int end = at;
            while (at < span.Length && span[at] == ' ')
            {
                at++;
            }

            bool punctuation = at < span.Length && span[at] is '/' or '-' or ',';
            if (at == span.Length || (!punctuation && (count >= 2 || at == end)))
            {
                at = end;
                break;
            }

            // Punctuation after the third part ends the date before it, for the caller to judge.
            if (count == 3)
            {
                at = end;
                break;
            }

            if (punctuation)
            {
                at++;
                while (at < span.Length && span[at] == ' ')
                {
                    at++;
                }
            }
        }

        int year = defaultYear, month, day;
        switch (count, kinds[0], kinds[1], kinds[count - 1])
        {
            case (3, DatePart.Number, DatePart.Number, DatePart.Number):
                (month, day, year, format) = (values[0], values[1], values[2], MonthDayYear);
                break;
            case (3, DatePart.Number, DatePart.Month, DatePart.Number):
                (day, month, year, format) = (values[0], values[1], values[2], DayMonthYear);
                break;
            case (3, DatePart.Month, DatePart.Number, DatePart.Number):
                (month, day, year, format) = (values[0], values[1], values[2], DayMonthYear);
                break;
            case (2, DatePart.Number, DatePart.Month, _):
                (day, month, format) = (values[0], values[1], DayMonth);
                break;
            case (2, DatePart.Month, DatePart.Number, _):
                (month, day, year, format) = (values[0], 1, values[1], MonthYear);
                break;
            default:
                return false;
        }

        length = at;
        return TryDate(year, month, day, out serial);
    }

    // A part of a date and what separates it from the next: a slash, hyphen or comma (and whether spaces follow it), or
    // spaces alone.
    private record struct Part(DatePart Kind, int Value, int End, char Separator, bool SpaceAfter);

    // Excel 1.01's dates and those of the releases after it (`Arithmetic Typed 1.01`, `1.03`, `1.04`, `1.5`; `Value
    // Typed 1.5`, `Datevalue Typed 1.5`): up to three parts separated as in Excel 1.00's, a space between any two, and
    // then after the date, after a space, a time. Three numbers are m/d/yy; a day, a month and a year d-mmm-yy (`31 Jan
    // 1984`, `31-January-1984`); a month, a day and a year only as mmm d, yyyy, the comma straight after the day and a
    // space after it (`Jan 31,1984`, `Jan-31-84` are refused); a day and a month in the clock's year; a month and a
    // number, but for a comma between them, the year (`Dec 99`, `Jan 1984`). From 1.03 (dayInYear) two numbers are m/d
    // in the clock's year (`1/31`), and a month and a number that day in the clock's year when it is one (`Jan 31`,
    // `Jan 1`). FORMULA gives a month and a day d-mmm, and two numbers m/d/yy in 1.03 and d-mmm in 1.5 (`Typed Entries
    // 1.03`, `1.5`). A time may also come first, a date after it (TryParseTimeThenDate).
    private static bool TryParseDateTime101(ReadOnlySpan<char> span, int defaultYear, ExcelVersion version, bool timeAllowed, out double value, out int format)
    {
        Span<Part> parts = stackalloc Part[3];
        int count = 0, at = 0;
        while (count < 3)
        {
            int start = at;
            DatePart kind;
            int number;
            if (at < span.Length && char.IsAsciiDigit(span[at]))
            {
                while (at < span.Length && char.IsAsciiDigit(span[at]) && at - start < 5)
                {
                    at++;
                }

                number = int.Parse(span[start..at], NumberStyles.None, CultureInfo.InvariantCulture);
                kind = DatePart.Number;
            }
            else
            {
                while (at < span.Length && char.IsAsciiLetter(span[at]))
                {
                    at++;
                }

                if (!TryMonth(span[start..at], out number))
                {
                    break;
                }

                kind = DatePart.Month;
            }

            int end = at;
            while (at < span.Length && span[at] == ' ')
            {
                at++;
            }

            char separator = ' ';
            bool spaceAfter = false;
            if (at < span.Length && span[at] is '/' or '-' or ',')
            {
                separator = span[at++];
                int after = at;
                while (at < span.Length && span[at] == ' ')
                {
                    at++;
                }

                spaceAfter = at > after;
            }
            else if (at == end)
            {
                separator = '\0';
            }

            parts[count++] = new Part(kind, number, end, separator, spaceAfter);
            if (separator == '\0' || at == span.Length)
            {
                break;
            }
        }

        // The longest date that the rest of the text, a time or nothing, follows.
        for (int n = count; n >= 2; n--)
        {
            int end = parts[n - 1].End;
            double time = 0;
            if (end != span.Length && (!timeAllowed || span[end] != ' ' || !TryParseTimeAfterDate(span[end..].TrimStart(' '), defaultYear, version, out time)))
            {
                continue;
            }

            if (TryDate101(parts[..n], defaultYear, version, out value, out format))
            {
                if (end != span.Length)
                {
                    value += time;
                    format = DateAndTime;
                }

                return true;
            }
        }

        // A number or a month's name alone before a time, as after one, adds nothing: "5 1:30 6", "5 1:30-6-84" and
        // "Jan 1:30 5" are 1:30 (`Text Around Times`).
        if (timeAllowed && count >= 1 && parts[0].End < span.Length && span[parts[0].End] == ' '
            && TryParseTimeAfterDate(span[parts[0].End..].TrimStart(' '), defaultYear, version, out value))
        {
            format = HourMinute;
            return true;
        }

        if (timeAllowed && TryParseTimeThenDate(span, defaultYear, version, afterDate: false, out value, out format))
        {
            return true;
        }

        (value, format) = (0, 0);
        return false;
    }

    // A number after a time is read as a year: of up to two digits, or three or four worth 100 or more ("1:30-05",
    // "1:30-0100" and "1:30-9999" are 1:30, "1:30-099", "1:30-0001" and "1:30-10000" text; `Time Then Date`, `Text
    // Around Times`).
    private static bool IsYearText(ReadOnlySpan<char> span)
        => !span.IsEmpty && span.Length <= MaxYearDigits && !span.ContainsAnyExceptInRange('0', '9')
            && (span.Length <= ShortYearDigits || int.Parse(span, NumberStyles.None, CultureInfo.InvariantCulture) >= FirstLongYear);

    private const int MaxYearDigits = 4, ShortYearDigits = 2, FirstLongYear = 100;

    // Numbers joined by slashes or hyphens, each read as a year.
    private static bool AreYearTexts(ReadOnlySpan<char> span)
    {
        foreach (var part in span.SplitAny('/', '-'))
        {
            if (!IsYearText(span[part]))
            {
                return false;
            }
        }

        return true;
    }

    // A time after a date and a space may be followed as a time alone is (TryParseTimeThenDate) by numbers joined by
    // slashes or hyphens, each read as a year, which add nothing: "1-3 1:30-5/6", "1-3 1:30-13/6", "1-3 1:30-5/6/84" and
    // "1-3 1:30 5" are 3 January at 1:30 from 1.03, "5/6/84 1:30-5" 6 May 1984 at 1:30 from 1.01; "1-3 1:30-Jan",
    // "1-3 1:30-5 Jan", "1-3 1:30-0000" and "1-3 1:30-10000" are text (`Month Spellings`, `Text Around Times`). That any
    // such numbers may follow is inferred: "1/3/84 1:30-1-3-84" is text (docs/Calculation.md, "Open questions").
    private static bool TryParseTimeAfterDate(ReadOnlySpan<char> span, int defaultYear, ExcelVersion version, out double time)
        => TryParseTimeThenDate(span, defaultYear, version, afterDate: true, out time, out _);

    // From 1.01 a time may be followed, after any spaces, by a hyphen or a slash, or by the spaces alone, and then by
    // nothing, by a number read as a year or a month's name, which add nothing, or by a date as the release reads
    // one, which is added to it: "1:30-9999", "1:30 Jan" and "1:30-" are 1:30, "1:30-1-3-84" 3 January 1984 at 1:30,
    // and from 1.03 "1:30-5/6" and "1:30 5/6" 6 May at 1:30; "1:30-10000", "1:30-099", "1:30-Janx", "1:30- 5",
    // "1:30,5/6", "1:30-5/6-" and "1:30-5/6 1:00" are text (`Time Then Date`, `Month Spellings`). The format of a time
    // with a date after it is assumed to be a date and time's.
    private static bool TryParseTimeThenDate(ReadOnlySpan<char> span, int defaultYear, ExcelVersion version, bool afterDate, out double value, out int format)
    {
        for (int cut = 1; cut <= span.Length; cut++)
        {
            if (cut < span.Length && span[cut] is not ('-' or '/' or ' '))
            {
                continue;
            }

            if (!TryParseTime(span[..cut].TrimEnd(' '), out value, out format))
            {
                continue;
            }

            var rest = span[cut..].TrimStart(' ');
            if (!rest.IsEmpty && rest[0] is '-' or '/')
            {
                rest = rest[1..];
            }

            if (rest.IsEmpty || IsYearText(rest))
            {
                return true;
            }

            if (afterDate)
            {
                if (AreYearTexts(rest))
                {
                    return true;
                }

                continue;
            }

            if (!rest.ContainsAnyExcept(s_letters) && TryMonth(rest, out _))
            {
                return true;
            }

            if (TryParseDateTime101(rest, defaultYear, version, timeAllowed: false, out double date, out _))
            {
                value += date;
                format = DateAndTime;
                return true;
            }
        }

        (value, format) = (0, 0);
        return false;
    }

    private static bool TryDate101(ReadOnlySpan<Part> parts, int defaultYear, ExcelVersion version, out double serial, out int format)
    {
        bool dayInYear = version >= ExcelVersion.Excel103;
        serial = 0;
        format = 0;
        var (first, second) = (parts[0], parts[1]);
        int year = defaultYear, month, day;
        if (parts.Length == 3)
        {
            var third = parts[2];
            switch (first.Kind, second.Kind, third.Kind)
            {
                case (DatePart.Number, DatePart.Number, DatePart.Number) when first.Separator is '/' or '-' && second.Separator is '/' or '-':
                    (month, day, year, format) = (first.Value, second.Value, third.Value, MonthDayYear);
                    break;
                case (DatePart.Number, DatePart.Month, DatePart.Number) when first.Separator != ',' && second.Separator != ',':
                    (day, month, year, format) = (first.Value, second.Value, third.Value, DayMonthYear);
                    break;
                case (DatePart.Month, DatePart.Number, DatePart.Number) when first.Separator == ' ' && second is { Separator: ',', SpaceAfter: true }:
                    (month, day, year, format) = (first.Value, second.Value, third.Value, DayMonthYear);
                    break;
                default:
                    return false;
            }
        }
        else
        {
            switch (first.Kind, second.Kind)
            {
                case (DatePart.Number, DatePart.Number) when dayInYear && first.Separator is '/' or '-':
                    // Two numbers that are no day of the month are a month and a year (`5/32` May 1932, `12/99` December
                    // 1999, `1/1984`; `Month Spellings`).
                    if (TryDate(defaultYear, first.Value, second.Value, out serial))
                    {
                        format = version >= ExcelVersion.Excel150 ? DayMonth : MonthDayYear;
                        return true;
                    }

                    (month, day, year, format) = (first.Value, 1, second.Value, MonthYear);
                    break;
                case (DatePart.Number, DatePart.Month) when first.Separator != ',':
                    (day, month, format) = (first.Value, second.Value, DayMonth);
                    break;
                case (DatePart.Month, DatePart.Number) when first.Separator != ',':
                    if (dayInYear && TryDate(defaultYear, first.Value, second.Value, out serial))
                    {
                        format = DayMonth;
                        return true;
                    }

                    (month, day, year, format) = (first.Value, 1, second.Value, MonthYear);
                    break;
                default:
                    return false;
            }
        }

        return TryDate(year, month, day, out serial);
    }

    private static bool TryDate(int year, int month, int day, out double serial)
    {
        serial = 0;
        if (year < 100)
        {
            year += 1900;
        }

        if (month is < 1 or > 12 || day < 1 || year is < 1904 or > 2040 || day > DateTime.DaysInMonth(year, month))
        {
            return false;
        }

        // The Macintosh's date routines count seconds from 1904 in 32 bits, which ends on 6 February 2040 (Display.md):
        // a later date is refused (`Joins and Times 1.00`).
        if (new DateTime(year, month, day) > new DateTime(2040, 2, 6))
        {
            return false;
        }

        serial = ExcelDates.Serial(year, month, day);
        return true;
    }

    private static bool TryParseTime(ReadOnlySpan<char> span, out double time, out int format)
    {
        time = 0;
        format = HourMinute;

        int hourOffset = 0;
        if (span.EndsWith("AM", StringComparison.OrdinalIgnoreCase) || span.EndsWith("PM", StringComparison.OrdinalIgnoreCase))
        {
            hourOffset = char.ToUpperInvariant(span[^2]) == 'P' ? 12 : 0;
            span = span[..^2].TrimEnd(' ');
            hourOffset = hourOffset == 0 ? -1 : hourOffset;
        }

        // h:mm, h:mm:ss in whole seconds (h:mm: with none), or with AM or PM an hour alone (`12 AM`); 24:00 and
        // 13:30:59.5 are refused (`Joins and Times 1.00`, `Functions 1.5 Edges`, `Fuzz Questions 3`).
        Span<Range> parts = stackalloc Range[4];
        int count = span.Split(parts, ':');
        int minute = 0, second = 0;
        if (count is < 1 or > 3 || (count == 1 && hourOffset == 0) || !TryInt(span[parts[0]], out int hour)
            || (count > 1 && !TryInt(span[parts[1]], out minute)) || (count == 3 && !span[parts[2]].IsEmpty && !TryInt(span[parts[2]], out second)))
        {
            return false;
        }

        if (hourOffset != 0)
        {
            if (hour is < 1 or > 12)
            {
                return false;
            }

            hour = hour % 12 + (hourOffset > 0 ? 12 : 0);
        }

        if (hour > 23 || minute > 59 || second > 59)
        {
            return false;
        }

        format = (count == 3, hourOffset != 0) switch
        {
            (true, true) => HourMinuteSecondAmPm,
            (true, false) => HourMinuteSecond,
            (false, true) => HourMinuteAmPm,
            _ => HourMinute,
        };

        time = (hour * 3600 + minute * 60 + second) / 86400.0;
        return true;
    }

    private static bool TryInt(ReadOnlySpan<char> span, out int value)
        => int.TryParse(span.Trim(' '), NumberStyles.None, CultureInfo.InvariantCulture, out value);

    // A month's name: the start of its full name, three letters or more (`Jan`, `Janu`, `Sept`, `January`; `Ja`, `Janx`
    // and `Januaryx` are none, in every release: `Month Spellings`).
    private static bool TryMonth(ReadOnlySpan<char> span, out int month)
    {
        for (month = 1; month <= 12; month++)
        {
            if (span.Length >= MinMonthLetters && s_months[month - 1].AsSpan().StartsWith(span, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        month = 0;
        return false;
    }
}
