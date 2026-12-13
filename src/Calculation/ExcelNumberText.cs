using System.Buffers;
using System.Globalization;

namespace MacExcelReader;

/// <summary>
/// Text that Excel reads as a number where one is needed (VALUE, arithmetic on text): any form a number can be typed in,
/// such as <c>1,234</c>, <c>$5</c>, <c>12%</c>, <c>1E3</c> or <c>" 12 "</c>, and dates and times (docs/Calculation.md).
/// </summary>
internal static class ExcelNumberText
{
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
        => TryParse(text.AsSpan(), version, year, out value, out format);

    /// <inheritdoc cref="TryParse(string, ExcelVersion, int, out double, out int)"/>
    public static bool TryParse(ReadOnlySpan<char> text, ExcelVersion version, int year, out double value, out int format)
        => TryParse(text, version, ExcelInternational.UnitedStates, year, out value, out format);

    /// <summary>
    /// The same on a System with its own settings (docs/Calculation.md): from Excel 1.01 a number is typed with the
    /// System's decimal point, thousands separator and currency symbol, and a date in its order, with its separators and
    /// month names. Excel 1.00 reads none of them.
    /// </summary>
    public static bool TryParse(ReadOnlySpan<char> text, ExcelVersion version, ExcelInternational system, int year, out double value, out int format)
    {
        var span = text.Trim(' ');
        value = 0;
        format = 0;
        if (span.IsEmpty)
        {
            return false;
        }

        if (version == ExcelVersion.Excel100)
        {
            system = ExcelInternational.UnitedStates;
        }

        if (TryParseNumber(span, system, version, out value, out format))
        {
            return true;
        }

        return version switch
        {
            ExcelVersion.Excel100 => TryReadDateTime100(span, year, out value, out format),
            _ => TryReadDateTime(text.TrimEnd(' '), year, version, system, out value, out format),
        };
    }

    // The longest text translated on the stack, and the character a point or comma that is no separator becomes.
    private const int MaxStackText = 256;
    private const char NotANumber = '\uFFFF';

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
    public static bool TryParseDateValue(string text, int year, ExcelInternational system, out double serial)
    {
        return TryReadDateTime(text.AsSpan().TrimEnd(' '), year, ExcelVersion.Excel150, system, out serial, out _);
    }

    // A number (`Typed Entries`): in parentheses or after a sign, either negative, then a dollar sign or after it a
    // sign, each of them followed by any spaces; then what Excel's scanner reads (11.0d): digits with commas among them,
    // a decimal point, an exponent, however long the text (`Long Number Text`: 255 digits are a number), the digits past
    // the 14th dropped and the double worked out by its str2num; then a
    // percent sign, after any spaces, where there was no dollar sign. Its format: currency or percent, with decimals
    // where a decimal point was typed.
    // The System's currency symbol stands where the dollar sign does from Excel 1.01: before the number where the
    // System puts it first, otherwise after it (where a percent sign would be).
    private static bool TryParseNumber(ReadOnlySpan<char> span, ExcelInternational system, ExcelVersion version, out double value, out int format)
    {
        string symbol = system.CurrencyWord;
        bool symbolFirst = (system.CurrencyFormat & ExcelCurrencyFormat.SymbolFirst) != 0;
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

        if (symbolFirst && span.StartsWith(symbol, StringComparison.Ordinal))
        {
            currency = true;
            span = span[symbol.Length..].TrimStart(' ');
            if (!signed && !span.IsEmpty && span[0] is '+' or '-')
            {
                negative = span[0] == '-';
                span = span[1..].TrimStart(' ');
            }
        }

        if (!symbolFirst && span.EndsWith(symbol, StringComparison.Ordinal))
        {
            currency = true;
            span = span[..^symbol.Length].TrimEnd(' ');
        }

        if (!currency && !span.IsEmpty && span[^1] == '%')
        {
            percent = true;
            span = span[..^1].TrimEnd(' ');
        }

        // The digits with the System's decimal point and thousands separator as the American ones the scanner reads; a
        // point or comma that is neither is no part of a number. The scanner takes the percent sign itself, straight
        // after the digits.
        Span<char> digits = span.Length < MaxStackText ? stackalloc char[span.Length + 1] : new char[span.Length + 1];
        for (int i = 0; i < span.Length; i++)
        {
            char c = span[i];
            digits[i] = c == system.DecimalSeparator ? '.' : c == system.ThousandsSeparator ? ',' : c is '.' or ',' ? NotANumber : c;
        }

        digits[span.Length] = '%';
        var number = percent ? digits : digits[..span.Length];
        if (number.IsEmpty || !(char.IsAsciiDigit(number[0]) || number[0] == '.')
            || (version >= ExcelVersion.Excel150 && !CommasGroupThousands(number))
            || Internal.ExcelDecimal.Scan(number, commas: true, percent: percent, out value) != number.Length)
        {
            value = 0;
            return false;
        }

        if (negative)
        {
            value = ExcelArithmetic.Negate(value);
        }

        bool decimals = number.Contains('.');
        format = currency ? decimals ? CurrencyDecimals : Currency : percent ? decimals ? PercentDecimals : Percent : 0;
        return true;
    }


    // The serial of a date from 1904 to 6 February 2040, a two-digit year in the 1900s. A day of 0 or past the month's
    // end is refused, a negative one counts back from the month's start: in Excel 1.03 `Jan Feb` is January's day −2,
    // February's number negated, 29 December of the year before (`Typed Time Range`).
    private static bool TryDate(int year, int month, int day, out double serial)
    {
        serial = 0;
        if (year < 100)
        {
            year += 1900;
        }

        // The Macintosh's date routines count seconds from 1904 in 32 bits, which ends on 6 February 2040 (Display.md):
        // a later date is refused (`Joins and Times 1.00`).
        if (month is < 1 or > 12 || day == 0 || year is < 1904 or > 2040 || day > DateTime.DaysInMonth(year, month)
            || (year == 2040 && (month > 2 || (month == 2 && day > 6))))
        {
            return false;
        }

        serial = ExcelDates.Serial(year, month, 1) + day - 1;
        return true;
    }

    // A part of a typed date or time not given.
    private const int Unset = -1;

    // The most days a month has: a number to 31 after a month's name is its day from Excel 1.03.
    private const int MaxDay = 31;

    // The most digits a number in a typed date or time may have.
    private const int MaxDateDigits = 4;

    // What a word in a typed date or time is: a month, 1 to 12, AM or PM, or nothing (NoWord).
    private const int NoWord = 0, AmWord = 13, PmWord = 14;

    // The days of each month, February's in a leap year.
    private static ReadOnlySpan<byte> MonthDays => [31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];

    // Reads the letters at the text's position as a word: a month's name, the start of its full name three letters or
    // more (`Jan`, `Sept`, `January`; `Ja`, `Janx`, `Januaryx` are none: `Month Spellings`), or AM or PM or the start of
    // either (`A`, `pm`), in any case.
    // From Excel 1.01 the month names, AM and PM are the System's.
    private static int ReadDateWord(ReadOnlySpan<char> text, ref int at, ExcelInternational system)
    {
        int start = at;
        while (at < text.Length && char.IsLetter(text[at]))
        {
            at++;
        }

        return DateWord(text[start..at], system);
    }

    private static int DateWord(ReadOnlySpan<char> word, ExcelInternational system)
    {
        if (word.Length >= MinMonthLetters)
        {
            for (int month = 1; month <= system.MonthNames.Count; month++)
            {
                if (system.MonthNames[month - 1].AsSpan().StartsWith(word, StringComparison.OrdinalIgnoreCase))
                {
                    return month;
                }
            }

            return NoWord;
        }

        // AM and PM, or the System's words for them.
        return word.IsEmpty ? NoWord
            : "AM".AsSpan().StartsWith(word, StringComparison.OrdinalIgnoreCase) || system.MorningText.AsSpan().Trim(' ').StartsWith(word, StringComparison.OrdinalIgnoreCase) ? AmWord
            : "PM".AsSpan().StartsWith(word, StringComparison.OrdinalIgnoreCase) || system.EveningText.AsSpan().Trim(' ').StartsWith(word, StringComparison.OrdinalIgnoreCase) ? PmWord
            : NoWord;
    }

    private const int SecondsPerMinute = 60, SecondsPerHour = 3600, SecondsPerDay = 86400;

    private static double TimeOfDay(int hour, int minute, int second)
        => (hour * SecondsPerHour + Math.Max(minute, 0) * SecondsPerMinute + Math.Max(second, 0)) / (double)SecondsPerDay;

    // ---- Excel 1.00 ----

    // The group a number of a typed date or time belongs to, as the separator after it says.
    private enum DateGroup : sbyte
    {
        Invalid = -1,
        None,
        Date,
        Time,
    }

    // Excel 1.00 reads a typed date or time in one pass over its numbers and words (`Typed Entries`, `Time Then Date`,
    // `Text Around Times`, `Month Spellings`). The separator after a number puts it in a group: a slash, hyphen or comma,
    // or a month's name, the date; a colon, or AM or PM, the time; spaces and then a number, or the end of the text, the
    // group it continues, closing it. A number that opens a group needs a separator. In the date the numbers are the month
    // (a first number from 1 to 12), the day and then the year; a month's name takes the place of a number given as the
    // month, which becomes the day. In the time they are the hour, the minute and the second. A month given as a number
    // needs a day and a year, a month's name a day or a year; with no year, a day after the month's name is the year
    // (`Jan 31` is January 1931) and one before it is in the clock's year.
    private static bool TryReadDateTime100(ReadOnlySpan<char> text, int clockYear, out double value, out int format)
    {
        // Excel 1.00 reads no System settings: its words are the American ones.
        var system = ExcelInternational.UnitedStates;
        (value, format) = (0, 0);
        int month = 0, day = Unset, year = Unset, hour = Unset, minute = Unset, second = Unset;
        bool monthIsNumber = false, dayBeforeMonth = false, amPm = false;
        var group = DateGroup.None;
        int at = 0;
        while (at < text.Length)
        {
            char c = text[at];
            if (char.IsAsciiLetter(c))
            {
                int word = ReadDateWord(text, ref at, system);
                DateGroup after;
                if (word is >= 1 and <= 12 && (month == 0 || (monthIsNumber && day == Unset)))
                {
                    if (dayBeforeMonth && day > MonthDays[word - 1])
                    {
                        return false;
                    }

                    if (monthIsNumber)
                    {
                        (day, dayBeforeMonth) = (month, true);
                    }

                    (month, monthIsNumber) = (word, false);
                    after = ReadSeparator100(text, ref at);
                    group = after == DateGroup.None && !dayBeforeMonth ? DateGroup.Date : after;
                }
                else if (word is AmWord or PmWord)
                {
                    if (hour is < 0 or > 12)
                    {
                        return false;
                    }

                    hour = word == PmWord ? hour < 12 ? hour + 12 : hour : hour == 12 ? 0 : hour;
                    amPm = true;
                    group = after = ReadSeparator100(text, ref at);
                }
                else
                {
                    return false;
                }

                if (after is not (DateGroup.None or DateGroup.Date))
                {
                    return false;
                }
            }
            else if (char.IsAsciiDigit(c))
            {
                if (!TryReadDateNumber(text, ref at, out int number))
                {
                    return false;
                }

                var after = ReadSeparator100(text, ref at);
                if (after == DateGroup.Invalid || (group == DateGroup.None ? after == DateGroup.None : after != DateGroup.None && after != group))
                {
                    return false;
                }

                var current = group == DateGroup.None ? after : group;
                group = after;
                if (current == DateGroup.Date)
                {
                    if (day != Unset)
                    {
                        if (year != Unset)
                        {
                            return false;
                        }

                        year = number <= 99 ? number + 1900 : number;
                    }
                    else if (month != 0)
                    {
                        day = number;
                    }
                    else if (number is >= 1 and <= 12)
                    {
                        (month, monthIsNumber) = (number, true);
                    }
                    else
                    {
                        (day, dayBeforeMonth) = (number, true);
                    }
                }
                else if (number > 59 || !TrySetTimePart(ref hour, ref minute, ref second, number))
                {
                    return false;
                }
            }
            else if (c == ' ')
            {
                at++;
            }
            else
            {
                return false;
            }
        }

        if (month != 0 ? monthIsNumber ? day == Unset || year == Unset : day == Unset && year == Unset : hour == Unset)
        {
            return false;
        }

        double serial = 0;
        if (month != 0)
        {
            int dateYear = year;
            if (year == Unset && !dayBeforeMonth)
            {
                (dateYear, day) = (day <= 99 ? day + 1900 : day, Unset);
            }

            if (!TryDate(dateYear == Unset ? clockYear : dateYear, month, day == Unset ? 1 : day, out serial))
            {
                return false;
            }

            format = monthIsNumber ? MonthDayYear : day == Unset ? MonthYear : year == Unset ? DayMonth : DayMonthYear;
        }

        value = serial;
        if (hour != Unset)
        {
            format = month != 0 ? DateAndTime : (amPm ? HourMinuteAmPm : HourMinute) + (second != Unset ? 1 : 0);
            value += TimeOfDay(hour, minute, second);
        }

        return true;
    }

    // The group the separator after a number or word opens, read past it: spaces then a month's name a date, AM or PM
    // a time, either without being read; a slash, hyphen or comma a date; a colon a time; spaces then a number, or the
    // end, none. Anything else, a full stop among them, refuses the text.
    private static DateGroup ReadSeparator100(ReadOnlySpan<char> text, ref int at)
    {
        // Excel 1.00 reads no System settings: its words are the American ones.
        var system = ExcelInternational.UnitedStates;
        while (at < text.Length && text[at] == ' ')
        {
            at++;
        }

        if (at == text.Length || char.IsAsciiDigit(text[at]))
        {
            return DateGroup.None;
        }

        int peek = at;
        switch (text[at])
        {
            case ',' or '-' or '/':
                at++;
                return DateGroup.Date;
            case ':':
                at++;
                return DateGroup.Time;
            case var letter when char.IsAsciiLetter(letter):
                return ReadDateWord(text, ref peek, system) switch
                {
                    >= 1 and <= 12 => DateGroup.Date,
                    AmWord or PmWord => DateGroup.Time,
                    _ => DateGroup.Invalid,
                };
            default:
                return DateGroup.Invalid;
        }
    }

    // Reads a number of up to four digits.
    private static bool TryReadDateNumber(ReadOnlySpan<char> text, ref int at, out int number)
    {
        int start = at;
        number = 0;
        while (at < text.Length && char.IsAsciiDigit(text[at]))
        {
            number = number * 10 + (text[at++] - '0');
            if (at - start > MaxDateDigits)
            {
                return false;
            }
        }

        return true;
    }

    // A time's next part: the hour (to 23), the minute and the second; a fourth refuses the text.
    private static bool TrySetTimePart(ref int hour, ref int minute, ref int second, int number)
    {
        if (hour == Unset)
        {
            hour = number;
            return number <= 23;
        }

        if (minute == Unset)
        {
            minute = number;
            return true;
        }

        if (second == Unset)
        {
            second = number;
            return true;
        }

        return false;
    }

    // ---- Excel 1.01 and later ----

    // What follows a token of a typed date or time.
    private enum DateSeparator : sbyte
    {
        Invalid = -1,
        None,
        Space,
        Date,
        Time,
        // The separator after the day in the international long date, ", " (Excel reads the system's).
        LongDate,
    }

    // The most tokens a typed date or time may have.
    private const int MaxDateTokens = 7;

    // A number of three or four digits in a typed date or time must be 100 or more (`1:30-099` is text).
    private const int ShortYearDigits = 2, FirstLongYear = 100;

    // The values a month's name, AM and PM give their tokens: a month its number negated.
    private const int AmToken = -22, PmToken = -21;

    // Excel 1.01 and later read a typed date or time as up to seven tokens, each a number of up to four digits (three or
    // four worth 100 or more), a month's name, AM or PM after a space, or spaces where a token should start (which take
    // no value, so the values after them fall one place earlier), with the separator after each (`Time Then Date`,
    // `Text Around Times`, `Month Spellings`). The time starts at the first token a colon follows, the one before it
    // followed by a space, and runs to the first other separator, AM or PM joining it; no colon follows it. The date is
    // the tokens before the time, or those after it when the time comes first; one token alone is no date and adds
    // nothing (`1:30-9999` and `5 1:30 6` are 1:30). A date of two or three tokens, nothing but a space after it, is three
    // numbers m/d/yy; from 1.03 two numbers m/d in the clock's year, or m/yy when they are no day there (`5/32`); with a
    // month's name anywhere in the text a month and a number mmm-yy (from 1.03 a number to 31 the day, in the clock's
    // year), a day, a month and a year, or a month, a day, ", " and a year. Excel 1.03 takes a minus sign first as a
    // negative date or time.
    private static bool TryReadDateTime(ReadOnlySpan<char> text, int clockYear, ExcelVersion version, ExcelInternational system, out double value, out int format)
    {
        (value, format) = (0, 0);
        bool negative = version >= ExcelVersion.Excel103 && text.StartsWith('-');
        if (negative)
        {
            text = text[1..];
        }

        // Excel 1.04 takes one month's name and one AM or PM; 1.01 and 1.03 any number (`Typed Date Code`).
        bool oneOfEachWord = version >= ExcelVersion.Excel104;
        Span<int> values = stackalloc int[MaxDateTokens];
        Span<DateSeparator> separators = stackalloc DateSeparator[MaxDateTokens];
        values.Fill(Unset);
        int count = 0, valueCount = 0, at = 0;
        bool monthWord = false, amPmWord = false;
        while (at < text.Length)
        {
            if (count == MaxDateTokens)
            {
                return false;
            }

            char c = text[at];
            if (char.IsAsciiLetter(c))
            {
                int word = ReadDateWord(text, ref at, system);
                if (word is >= 1 and <= 12 && !(oneOfEachWord && monthWord))
                {
                    monthWord = true;
                    values[valueCount++] = -word;
                }
                else if (word is AmWord or PmWord && !(oneOfEachWord && amPmWord) && count > 0 && separators[count - 1] == DateSeparator.Space)
                {
                    amPmWord = true;
                    separators[count - 1] = DateSeparator.Time;
                    values[valueCount++] = word == PmWord ? PmToken : AmToken;
                }
                else
                {
                    return false;
                }
            }
            else if (char.IsAsciiDigit(c))
            {
                int start = at;
                if (!TryReadDateNumber(text, ref at, out int number) || (at - start > ShortYearDigits && number < FirstLongYear))
                {
                    return false;
                }

                values[valueCount++] = number;
            }
            else if (c == ' ')
            {
                while (at < text.Length && text[at] == ' ')
                {
                    at++;
                }
            }
            else
            {
                return false;
            }

            var separator = ReadSeparator(text, ref at, system, version);
            if (separator == DateSeparator.Invalid)
            {
                return false;
            }

            separators[count++] = separator;
        }

        if (!TryReadTime(values[..count], separators[..count], out int hour, out int minute, out int second, out bool twelveHour,
            out int dateStart, out int dateEnd)
            || !TryReadDate(values, separators, dateStart, dateEnd, monthWord, clockYear, version, system.DateOrder, system.LongDateMonthFirst, out int month, out int day, out int year, out bool numeric))
        {
            return false;
        }

        double serial = 0;
        if (month == Unset)
        {
            if (day != Unset || year != Unset || hour < 0)
            {
                return false;
            }
        }
        else
        {
            if (year is >= 0 and <= 99)
            {
                year += 1900;
            }

            if ((numeric && (year < 0 || day < 0)) || (day == Unset && year == Unset)
                || !TryDate(year == Unset ? clockYear : year, month, day == Unset ? 1 : day, out serial))
            {
                return false;
            }

            // Two numbers are d-mmm or mmm-yy from 1.04, and keep m/d/yy in 1.03 whatever they are (`Typed Entries 1.03`;
            // `Intl Probe 2`, where 5/13 is May 1913 shown 5/1/13).
            bool twoNumbers = !monthWord && !numeric;
            format = numeric || (twoNumbers && version < ExcelVersion.Excel104) ? MonthDayYear
                : day == Unset ? MonthYear : year == Unset ? DayMonth : DayMonthYear;
        }

        value = serial;
        if (hour != Unset)
        {
            // Excel 1.5 refuses an hour past 23 or a minute or second past 59. Earlier releases count the parts as they
            // are, rolling over into the next days (`24:00` is 1, `1:75` 2:15). A word's value read as a minute is a
            // signed number, as a second an unsigned 16-bit one: in 1.01 and 1.03 `12 AM PM` is 12:00 less 22 minutes,
            // and `1:30 AM PM` 13:30 and 65,514 seconds, 1 day and 7:41:54 (`Typed Date Code`, `Typed Time Range`).
            if (version >= ExcelVersion.Excel150 && (hour > 23 || minute > 59 || second > 59))
            {
                return false;
            }

            format = month != Unset ? DateAndTime : (twelveHour ? HourMinuteAmPm : HourMinute) + (second != Unset ? 1 : 0);
            int seconds = hour * SecondsPerHour + (minute == Unset ? 0 : minute) * SecondsPerMinute + (second == Unset ? 0 : (ushort)second);
            value += seconds / SecondsPerDay;
            value += (double)(seconds % SecondsPerDay) / SecondsPerDay;
        }

        if (negative)
        {
            value = ExcelArithmetic.Negate(value);
        }

        return true;
    }

    // What follows a token, read past it: spaces (then a token or the end); a slash or hyphen; a colon; ", ", the long
    // date's separator; or nothing. Anything else, a comma alone or a full stop among them, refuses the text.
    // The System's date separator is a date's too, and from Excel 1.5 its time separator a time's; the separators of its
    // long date (", " in the United States) are the long date's, and the words it puts after times are passed over.
    private static DateSeparator ReadSeparator(ReadOnlySpan<char> text, ref int at, ExcelInternational system, ExcelVersion version)
    {
        int start = at;
        SkipSuffix(text, ref at, system);
        while (at < text.Length && text[at] == ' ')
        {
            at++;
        }

        var spaces = at > start ? DateSeparator.Space : DateSeparator.None;
        if (at == text.Length || char.IsLetterOrDigit(text[at]))
        {
            return spaces;
        }

        char c = text[at];
        if (c is '/' or '-' || c == system.DateSeparator)
        {
            at++;
            return DateSeparator.Date;
        }

        if (c == ':' || (version >= ExcelVersion.Excel150 && c == system.TimeSeparator))
        {
            at++;
            return DateSeparator.Time;
        }

        foreach (string separator in system.LongDateSeparators)
        {
            if (!separator.AsSpan().Trim(' ').IsEmpty && text[at..].StartsWith(separator, StringComparison.Ordinal))
            {
                at += separator.Length;
                return DateSeparator.LongDate;
            }
        }

        return DateSeparator.Invalid;
    }

    private static void SkipSuffix(ReadOnlySpan<char> text, ref int at, ExcelInternational system)
    {
        foreach (string suffix in system.TimeSuffixes)
        {
            if (suffix.Length > 0 && text[at..].StartsWith(suffix, StringComparison.Ordinal))
            {
                at += suffix.Length;
                return;
            }
        }
    }

    // The time among the tokens, and where the date is: before the time, or after it when the time comes first.
    private static bool TryReadTime(ReadOnlySpan<int> values, ReadOnlySpan<DateSeparator> separators, out int hour, out int minute,
        out int second, out bool twelveHour, out int dateStart, out int dateEnd)
    {
        (hour, minute, second, twelveHour, dateStart, dateEnd) = (Unset, Unset, Unset, false, 0, separators.Length - 1);
        int first = IndexOfTime(separators);
        if (first < 0)
        {
            return true;
        }

        if (first > 0 && separators[first - 1] != DateSeparator.Space)
        {
            return false;
        }

        int last = first;
        while (last < separators.Length - 1 && separators[last] == DateSeparator.Time)
        {
            last++;
        }

        int next = first;
        hour = values[next++];

        // A word last is AM or PM: one a month gave (or a token with no value) counts as AM.
        if (values[last] < 0)
        {
            twelveHour = true;
            if (hour > 12)
            {
                return false;
            }

            hour = values[last] == PmToken ? hour < 12 ? hour + 12 : hour : hour == 12 ? 0 : hour;
            last--;
        }

        if (next <= last)
        {
            minute = values[next++];
        }

        if (next <= last)
        {
            second = values[next++];
        }

        if (next <= last || IndexOfTime(separators[next..]) >= 0)
        {
            return false;
        }

        if (twelveHour)
        {
            last++;
        }

        (dateStart, dateEnd) = first == 0 ? (last + 1, separators.Length - 1) : (0, first - 1);
        return true;
    }

    private static int IndexOfTime(ReadOnlySpan<DateSeparator> separators)
    {
        for (int i = 0; i < separators.Length; i++)
        {
            if (separators[i] == DateSeparator.Time)
            {
                return i;
            }
        }

        return -1;
    }

    // The date the tokens from dateStart to dateEnd give; one token or none give none.
    private static bool TryReadDate(ReadOnlySpan<int> values, ReadOnlySpan<DateSeparator> separators, int dateStart, int dateEnd,
        bool monthWord, int clockYear, ExcelVersion version, ExcelDateOrder order, bool monthFirst, out int month, out int day, out int year, out bool numeric)
    {
        (month, day, year, numeric) = (Unset, Unset, Unset, !monthWord);
        if (dateEnd <= dateStart)
        {
            return true;
        }

        if (dateEnd - dateStart > 2 || separators[dateEnd] > DateSeparator.Space)
        {
            return false;
        }

        bool three = dateEnd - dateStart == 2;
        var (first, second, last) = (values[dateStart], values[dateStart + 1], values[dateEnd]);
        var (afterFirst, afterSecond) = (separators[dateStart], separators[dateStart + 1]);
        if (!monthWord)
        {
            if (!three && afterFirst == DateSeparator.Date && version >= ExcelVersion.Excel103)
            {
                // Two numbers by the System's date order: month first a month and a day, or a month and a year when
                // they are no day; day first a day and a month when the second is a month, else a month and a year;
                // year first a month and a day when the first is a month, else a year and a month.
                numeric = false;
                switch (order)
                {
                    case ExcelDateOrder.MonthDayYear:
                        month = first;
                        if (month is >= 1 and <= 12 && last >= 1 && last <= DateTime.DaysInMonth(clockYear, month))
                        {
                            day = last;
                        }
                        else
                        {
                            year = last;
                        }

                        break;
                    case ExcelDateOrder.DayMonthYear:
                        (month, day, year) = last is >= 1 and <= 12 ? (last, first, Unset) : (first, Unset, last);
                        break;
                    case ExcelDateOrder.YearMonthDay:
                        (month, day, year) = first is >= 1 and <= 12 ? (first, last, Unset) : (last, Unset, first);
                        break;
                    default:
                        return false;
                }

                return true;
            }

            // Three numbers in the System's order; its other orders make no date.
            (month, day, year) = order switch
            {
                ExcelDateOrder.MonthDayYear => (first, second, last),
                ExcelDateOrder.DayMonthYear => (second, first, last),
                ExcelDateOrder.YearMonthDay => (second, last, first),
                _ => (Unset, Unset, Unset),
            };
            return three && month != Unset && afterFirst == DateSeparator.Date && afterSecond == DateSeparator.Date;
        }

        if (afterFirst == DateSeparator.LongDate || afterSecond == DateSeparator.LongDate)
        {
            // The long date in the System's order: month first (`Jan 31, 1984`) or day first.
            (month, day, year) = monthFirst ? (Math.Abs(first), second, last) : (Math.Abs(second), first, last);
            return three && afterSecond is not (DateSeparator.None or DateSeparator.Space) && day >= 0;
        }

        if (first < 0)
        {
            month = -first;
            if (version >= ExcelVersion.Excel103 && last <= MaxDay)
            {
                day = last;
            }
            else
            {
                year = last;
            }

            return !three;
        }

        (day, month) = (first, -second);
        if (three)
        {
            year = last;
        }

        return second < 0;
    }
}
