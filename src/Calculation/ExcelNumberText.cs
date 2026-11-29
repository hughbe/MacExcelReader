using System.Globalization;

namespace MacExcelReader;

/// <summary>
/// Text that Excel reads as a number where one is needed (VALUE, arithmetic on text): any form a number can be typed in,
/// such as <c>1,234</c>, <c>$5</c>, <c>12%</c>, <c>1E3</c> or <c>" 12 "</c>, and dates and times (docs/Calculation.md).
/// </summary>
internal static class ExcelNumberText
{
    private static readonly string[] s_months = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"];

    public static bool TryParse(string text, out double value)
    {
        var span = text.AsSpan().Trim(' ');
        value = 0;
        if (span.IsEmpty)
        {
            return false;
        }

        return TryParseNumber(span, out value) || TryParseDateTime(span, out value);
    }

    // A number: a sign, a dollar sign, digits with commas between them, a decimal point, an exponent and a percent sign.
    private static bool TryParseNumber(ReadOnlySpan<char> span, out double value)
    {
        value = 0;
        bool percent = span[^1] == '%';
        if (percent)
        {
            span = span[..^1].TrimEnd(' ');
        }

        bool negative = false;
        if (!span.IsEmpty && span[0] is '+' or '-')
        {
            negative = span[0] == '-';
            span = span[1..];
        }

        if (!span.IsEmpty && span[0] == '$')
        {
            span = span[1..];
        }

        if (span.IsEmpty || !(char.IsAsciiDigit(span[0]) || span[0] == '.'))
        {
            return false;
        }

        Span<char> digits = stackalloc char[Math.Min(span.Length, 256)];
        int length = 0;
        foreach (char c in span)
        {
            if (c == ',')
            {
                continue;
            }

            if (length == digits.Length)
            {
                return false;
            }

            digits[length++] = c;
        }

        if (!double.TryParse(digits[..length], NumberStyles.AllowDecimalPoint | NumberStyles.AllowExponent, CultureInfo.InvariantCulture, out value)
            || double.IsInfinity(value))
        {
            return false;
        }

        if (percent)
        {
            value /= 100;
        }

        if (negative)
        {
            value = -value;
        }

        return true;
    }

    // A date (m/d/yy, d-mmm-yy, d-mmm, mmm-yy), a time (h:mm, h:mm:ss, with AM or PM), or a date and a time.
    private static bool TryParseDateTime(ReadOnlySpan<char> span, out double value)
    {
        value = 0;
        int space = span.IndexOf(' ');
        if (space > 0 && TryParseDate(span[..space], out double date))
        {
            if (!TryParseTime(span[(space + 1)..].TrimStart(' '), out double time))
            {
                return false;
            }

            value = date + time;
            return true;
        }

        return TryParseDate(span, out value) || TryParseTime(span, out value);
    }

    private static bool TryParseDate(ReadOnlySpan<char> span, out double serial)
    {
        serial = 0;
        Span<Range> parts = stackalloc Range[4];
        char separator = span.Contains('/') ? '/' : '-';
        int count = span.Split(parts, separator);
        if (count is < 2 or > 3)
        {
            return false;
        }

        int year = DateTime.Today.Year, month, day;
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

        if (year < 100)
        {
            year += 1900;
        }

        if (month is < 1 or > 12 || day < 1 || year is < 1904 or > 2040 || day > DateTime.DaysInMonth(year, month))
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

        Span<Range> parts = stackalloc Range[4];
        int count = span.Split(parts, ':');
        if (count is < 2 or > 3 || !TryInt(span[parts[0]], out int hour) || !TryInt(span[parts[1]], out int minute))
        {
            return false;
        }

        double second = 0;
        if (count == 3 && !double.TryParse(span[parts[2]], NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out second))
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

        if (minute > 59 || second >= 60)
        {
            return false;
        }

        time = (hour * 3600 + minute * 60 + second) / 86400;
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
