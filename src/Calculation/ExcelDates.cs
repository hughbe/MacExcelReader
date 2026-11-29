namespace MacExcelReader;

/// <summary>
/// Excel 1.x's serial dates: days from 1 January 1904 (0) to 31 December 2040, the fraction the time of day
/// (docs/Calculation.md).
/// </summary>
internal static class ExcelDates
{
    private static readonly DateOnly s_epoch = new(1904, 1, 1);

    public const int FirstYear = 1904;
    public const int LastYear = 2040;

    public static double Serial(int year, int month, int day) => new DateOnly(year, month, day).DayNumber - s_epoch.DayNumber;

    /// <summary>
    /// DATE's rule: a two-digit year adds 1900, and a month or day past the end rolls over into the next; a date
    /// outside 1904–2040 is #NUM!.
    /// </summary>
    public static bool TryDate(double year, double month, double day, out double serial)
    {
        serial = 0;
        int y = (int)Math.Truncate(year), m = (int)Math.Truncate(month), d = (int)Math.Truncate(day);
        if (y < 100)
        {
            y += 1900;
        }

        // Months roll into years, then days past the end of the month into the months after it.
        y += Math.DivRem(m - 1, 12, out int monthIndex);
        if (monthIndex < 0)
        {
            monthIndex += 12;
            y--;
        }

        if (y is < FirstYear or > LastYear)
        {
            return false;
        }

        serial = Serial(y, monthIndex + 1, 1) + d - 1;
        return serial >= 0 && serial <= Serial(LastYear, 12, 31);
    }

    public static DateOnly ToDate(double serial) => s_epoch.AddDays((int)Math.Floor(serial));

    // The time of day in whole seconds, rounded to the nearest second, as HOUR, MINUTE and SECOND take it.
    public static int Seconds(double serial)
    {
        double fraction = serial - Math.Floor(serial);
        return (int)Math.Round(fraction * 86400, MidpointRounding.AwayFromZero) % 86400;
    }
}
