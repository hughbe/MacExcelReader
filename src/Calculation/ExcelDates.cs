namespace MacExcelReader;

/// <summary>
/// Excel 1.x's serial dates: days from 1 January 1904 (0), the fraction the time of day (docs/Calculation.md). Excel
/// converts between serials and dates through the Macintosh's seconds since 1904 and the ROM's Date2Secs and
/// Secs2Date, whose 16- and 32-bit arithmetic decides what a date out of range comes to.
/// </summary>
internal static class ExcelDates
{
    public const int FirstYear = 1904;
    public const int LastYear = 2040;

    // The last day of LastYear the ROM's 16-bit day count reaches: 6 February.
    private const int LastMonth = 2, LastDay = 6;

    private const int SecondsPerDay = 86400;

    // Days from 1 January 1904 to a date in range, as Date2Secs counts them.
    public static double Serial(int year, int month, int day) => ToSeconds(year, month, day) / SecondsPerDay;

    /// <summary>
    /// DATE (<c>2f.0e</c>, <c>11.20</c> in 1.00): a year below 1904 has 1900 added, months past December or before
    /// January move the year by whole years (truncating, so month 0 stays 0), and a year outside 1904–2040 is #NUM!,
    /// as from Excel 1.03 is a date in 2040 after 6 February.
    /// A day past 28 is counted on from the 1st. The ROM works out the seconds since 1904 in 16-bit days and 32 bits,
    /// so day 0 or a negative day, or month 0, gives a date far away (docs/ExcelBugs.md).
    /// </summary>
    public static bool TryDate(double year, double month, double day, ExcelVersion version, out double serial)
    {
        int y = ToInteger(year), m = ToInteger(month), d = ToInteger(day);
        if (y < FirstYear)
        {
            y += 1900;
        }

        y += (m - 1) / 12;
        m = (m - 1) % 12 + 1;

        // Excel 1.03 (0f.23 in 1.03) also refuses a date of 2040 after the last day the ROM counts, 6 February, by its
        // month and day as given (`Date Limits`): DATE(2040,2,7) is #NUM!, where 1.00 and 1.01 give a date far away,
        // though DATE(2040,1,40) still passes.
        if (y is < FirstYear or > LastYear
            || (version >= ExcelVersion.Excel103 && y == LastYear && (m > LastMonth || (m == LastMonth && d > LastDay))))
        {
            serial = 0;
            return false;
        }

        int extraDays = 0;
        if (d > 28)
        {
            extraDays = d - 1;
            d = 1;
        }

        serial = FromSeconds(ToSeconds(y, m, d), extraDays);
        return true;
    }

    /// <summary>
    /// TIME (<c>2f.0f</c>): a negative part is #NUM!, and each part is held at 32767; seconds carry into minutes and
    /// minutes into hours in 16-bit words, a carry that wraps negative being #NUM!, and the hours wrap at 24.
    /// </summary>
    public static bool TryTime(double hours, double minutes, double seconds, out double serial)
    {
        serial = 0;
        if (hours < 0 || minutes < 0 || seconds < 0)
        {
            return false;
        }

        // The carries are in 16-bit words, and one that wraps negative is #NUM!.
        short h = ToWord(hours), m = ToWord(minutes), s = ToWord(seconds);
        m = (short)(m + s / 60);
        if (m < 0)
        {
            return false;
        }

        s %= 60;
        h = (short)(h + m / 60);
        if (h < 0)
        {
            return false;
        }

        m %= 60;

        serial = FromSeconds(ToSeconds(FirstYear, 1, 1) + (uint)((h % 24 * 60 + m) * 60 + s), 0);
        return true;
    }

    // Date2Secs (Mac Plus ROM 0x170CA): the day count is a 16-bit word, the seconds 32 bits, both wrapping.
    private static uint ToSeconds(int year, int month, int day)
    {
        ushort days = (ushort)(day - 1 + (int)((((uint)(ushort)(year - FirstYear) * 1461) + 3) >> 2));
        int m = (short)(month - 1);
        if (m > 1)
        {
            m -= 2;
            days += (ushort)((year & 3) == 0 ? 60 : 59);
        }

        // The months before this one, from 3917·m + 52 >> 7 in 16 bits (31 for February).
        days += (ushort)((ushort)((ushort)((uint)(ushort)m * 3917) + 52) >> 7);
        return (uint)(days * 43200u * 2);
    }

    /// <summary>
    /// NOW (<c>2f.11</c>): the Macintosh's clock, whole seconds since 1904 in local time, converted as DATE's are.
    /// </summary>
    public static double Now(DateTime local)
    {
        double seconds = Math.Floor((local - new DateTime(FirstYear, 1, 1)).TotalSeconds);
        return FromSeconds((uint)Math.Clamp(seconds, 0, uint.MaxValue), 0);
    }

    // Excel's conversion of the seconds to days and a fraction (11.20): seconds past 2^31 are taken as 24,855 days on,
    // and the days are a 16-bit word.
    private static double FromSeconds(uint seconds, int extraDays)
    {
        int remaining = (int)seconds;
        int days = extraDays;
        if (remaining < 0)
        {
            remaining = unchecked(remaining - 0x7FFFD280);
            days += 24855;
            if (remaining < 0)
            {
                remaining -= SecondsPerDay;
                days++;
            }
        }

        int whole = remaining / SecondsPerDay;
        days += whole;
        remaining -= whole * SecondsPerDay;
        return (ushort)days + remaining / (double)SecondsPerDay;
    }

    // A date and time from a serial (09.1b in 1.00): the serial to the nearest second, then Secs2Date. A count of
    // seconds that does not fit, or is -1, is not a date. The conversion to seconds drops the sign; Excel 1.03 (07.1b)
    // drops it before adding the half second rather than after, so HOUR(-2.5) is 12 there and 11 in 1.00 and 1.01
    // (`Date Parts Negative`).
    public static bool TryParts(double serial, ExcelVersion version, out DateParts parts)
    {
        parts = default;
        double half = BitConverter.UInt64BitsToDouble(0x3ED845C8A0CE5129);
        double seconds = Math.Abs(((version >= ExcelVersion.Excel103 ? Math.Abs(serial) : serial) + half) * SecondsPerDay);
        if (!(seconds < 4294967296.0) || (uint)seconds == uint.MaxValue)
        {
            return false;
        }

        parts = FromSecondsSince1904((uint)seconds);
        return true;
    }

    // The interpreter's conversion of a number to a whole number (f2int): its magnitude, truncated and held at 65535, as a
    // signed 16-bit word, so -1 is 1 and 65535 and more are -1 (DATE(1984,1,-1) is 1 January 1984, DATE(1904,1,65535) day
    // -1, and DATE(1984,1,65536) the same as DATE(1984,1,65535), `Calc Sweep`).
    private static int ToInteger(double value) => (short)(ushort)Math.Min(Math.Truncate(Math.Abs(value)), ushort.MaxValue);

    // TIME's conversion of its arguments (13.0f): held at 32767.
    private static short ToWord(double value) => (short)Math.Min(Math.Truncate(value), short.MaxValue);

    // Secs2Date (Mac Plus ROM 0x17052).
    private static DateParts FromSecondsSince1904(uint seconds)
    {
        uint days = (seconds >> 1) / 43200;
        uint secondOfDay = ((seconds >> 1) % 43200 << 1) | (seconds & 1);
        uint fours = days * 4;
        uint yearIndex = fours / 1461;
        int dayOfYear = (int)(fours % 1461) >> 2;
        int leapEnd = (yearIndex & 3) == 0 ? 60 : 59;
        int firstMonth = 1;
        if (dayOfYear >= leapEnd)
        {
            firstMonth = 3;
            dayOfYear -= leapEnd;
        }

        int scaled = (dayOfYear << 7) + 71;
        int month = scaled / 3919 + firstMonth;
        int day = (scaled % 3919 >> 7) + 1;
        return new DateParts(
            (int)yearIndex + FirstYear, month, day,
            (int)(secondOfDay / 3600), (int)(secondOfDay % 3600 / 60), (int)(secondOfDay % 60),
            (int)((days + 5) % 7) + 1);
    }
}

internal readonly record struct DateParts(int Year, int Month, int Day, int Hour, int Minute, int Second, int Weekday);
