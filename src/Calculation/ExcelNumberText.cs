using System.Globalization;

namespace MacExcelReader;

/// <summary>
/// Text that Excel reads as a number where one is needed (VALUE, arithmetic on text): any form a number can be typed in,
/// such as <c>1,234</c>, <c>$5</c>, <c>12%</c>, <c>1E3</c> or <c>" 12 "</c>, and dates and times (docs/Calculation.md).
/// </summary>
internal static class ExcelNumberText
{
    private static readonly string[] s_months = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"];

    public static bool TryParse(string text, out double value) => TryParse(text, out value, out _);

    // The same, saying whether the text was a date or time rather than a number.
    public static bool TryParse(string text, out double value, out bool date)
    {
        var span = text.AsSpan().Trim(' ');
        value = 0;
        date = false;
        if (span.IsEmpty)
        {
            return false;
        }

        if (TryParseNumber(span, out value))
        {
            return true;
        }

        date = TryParseDateTime(span, DateTime.Today.Year, out value);
        return date;
    }

    /// <summary>
    /// A date or time as DATEVALUE and TIMEVALUE read it (Excel 1.5), the forms a typed entry takes; a date with no year
    /// is in <paramref name="year"/>.
    /// </summary>
    public static bool TryParseDateValue(string text, int year, out double serial)
    {
        var span = text.AsSpan().Trim(' ');
        serial = 0;
        return !span.IsEmpty && TryParseDateTime(span, year, out serial);
    }

    // mmm d, yyyy (or yy).
    private static bool TryParseWrittenDate(ReadOnlySpan<char> span, out double serial)
    {
        serial = 0;
        int space = span.IndexOf(' ');
        int comma = span.IndexOf(',');
        if (space <= 0 || comma <= space || !TryMonth(span[..space], out int month)
            || !TryInt(span[(space + 1)..comma], out int day) || !TryInt(span[(comma + 1)..], out int year))
        {
            return false;
        }

        return TryDate(year, month, day, out serial);
    }

    // A number: a sign, a dollar sign, then what Excel's scanner reads (11.0d): digits with commas between them, a
    // decimal point, an exponent and a percent sign, the digits past the 14th dropped and the double worked out by its
    // str2num.
    private static bool TryParseNumber(ReadOnlySpan<char> span, out double value)
    {
        value = 0;
        bool negative = false;
        if (span[0] is '+' or '-')
        {
            negative = span[0] == '-';
            span = span[1..];
        }

        if (!span.IsEmpty && span[0] == '$')
        {
            span = span[1..];
        }

        int end = span.Length;
        while (end > 0 && span[end - 1] == ' ')
        {
            end--;
        }

        span = span[..end];
        if (span.IsEmpty || !(char.IsAsciiDigit(span[0]) || span[0] == '.')
            || Internal.ExcelDecimal.Scan(span, commas: true, percent: true, out value) != span.Length)
        {
            value = 0;
            return false;
        }

        if (negative)
        {
            value = ExcelArithmetic.Negate(value);
        }

        return true;
    }

    // A date (m/d/yy, d-mmm-yy, d-mmm, mmm-yy, mmm d, yyyy), a time (h:mm, h:mm:ss, h with AM or PM), or a date and a
    // time.
    private static bool TryParseDateTime(ReadOnlySpan<char> span, int defaultYear, out double value)
    {
        value = 0;
        int space = span.IndexOf(' ');
        if (space > 0 && TryParseDate(span[..space], defaultYear, out double date))
        {
            if (!TryParseTime(span[(space + 1)..].TrimStart(' '), out double time))
            {
                return false;
            }

            value = date + time;
            return true;
        }

        return TryParseDate(span, defaultYear, out value) || TryParseTime(span, out value) || TryParseWrittenDate(span, out value);
    }

    private static bool TryParseDate(ReadOnlySpan<char> span, int defaultYear, out double serial)
    {
        serial = 0;
        Span<Range> parts = stackalloc Range[4];
        char separator = span.Contains('/') ? '/' : '-';
        int count = span.Split(parts, separator);
        if (count is < 2 or > 3)
        {
            return false;
        }

        int year = defaultYear, month, day;
        if (separator == '/')
        {
            if (!TryInt(span[parts[0]], out month) || !TryInt(span[parts[1]], out day) || (count == 3 && !TryInt(span[parts[2]], out year)))
            {
                return false;
            }
        }
        else if (TryMonth(span[parts[0]], out month))
        {
            // mmm-yy
            if (count != 2 || !TryInt(span[parts[1]], out year))
            {
                return false;
            }

            day = 1;
        }
        else if (!TryInt(span[parts[0]], out day) || !TryMonth(span[parts[1]], out month) || (count == 3 && !TryInt(span[parts[2]], out year)))
        {
            return false;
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

    private static bool TryParseTime(ReadOnlySpan<char> span, out double time)
    {
        time = 0;
        int hourOffset = 0;
        if (span.EndsWith("AM", StringComparison.OrdinalIgnoreCase) || span.EndsWith("PM", StringComparison.OrdinalIgnoreCase))
        {
            hourOffset = char.ToUpperInvariant(span[^2]) == 'P' ? 12 : 0;
            span = span[..^2].TrimEnd(' ');
            hourOffset = hourOffset == 0 ? -1 : hourOffset;
        }

        // h:mm, h:mm:ss in whole seconds, or with AM or PM an hour alone (`12 AM`); 24:00 and 13:30:59.5 are refused
        // (`Joins and Times 1.00`, `Functions 1.5 Edges`).
        Span<Range> parts = stackalloc Range[4];
        int count = span.Split(parts, ':');
        int minute = 0, second = 0;
        if (count is < 1 or > 3 || (count == 1 && hourOffset == 0) || !TryInt(span[parts[0]], out int hour)
            || (count > 1 && !TryInt(span[parts[1]], out minute)) || (count == 3 && !TryInt(span[parts[2]], out second)))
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

        time = (hour * 3600 + minute * 60 + second) / 86400.0;
        return true;
    }

    private static bool TryInt(ReadOnlySpan<char> span, out int value)
        => int.TryParse(span.Trim(' '), NumberStyles.None, CultureInfo.InvariantCulture, out value);

    private static bool TryMonth(ReadOnlySpan<char> span, out int month)
    {
        span = span.Trim(' ');
        for (month = 1; month <= 12; month++)
        {
            if (span.Length >= 3 && span.StartsWith(s_months[month - 1], StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        month = 0;
        return false;
    }
}
