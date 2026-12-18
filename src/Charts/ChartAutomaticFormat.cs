namespace MacExcelReader.Charts;

// The formats Excel gives a series whose area, line or marker is automatic: the patterns, colours and markers in
// turn, series by series. The renderer draws with them and the xlsx export writes them (docs/Display.md, "Excel 1.5 in
// colour").
internal static class ChartAutomaticFormat
{
    // Excel 1.5's colours, and the patterns automatic formats go through.
    public const int ExcelColours = 8;

    public const int AutomaticColours = ExcelColours - 1;

    public const int PatternCount = 15;

    // The markers automatic formats go through: the first eight in Excel 1.00 to 1.04, all nine, the dash too, in 1.5.
    public const int MarkerCount = 8;

    public const int MarkerCount15 = 9;

    // A series' format (or a point's, in a chart with one series): its own point-format record, or the chart's
    // default series format.
    public static ChartPointFormat FormatOf(Chart chart, int seriesOrPoint)
    {
        foreach (var format in chart.PointFormats)
        {
            if (format.SeriesOrPoint == seriesOrPoint)
            {
                return format;
            }
        }

        return chart.DefaultSeriesFormat;
    }

    // Automatic formats go through the patterns and markers in turn, series by series, the overlay's first: the main
    // chart's series count on from the overlay's (3c.03).
    public static int Index(ChartDocument document, Chart owner, int series)
        => owner == document.MainChart && document.OverlayChart is { } overlay ? series + document.SeriesOf(overlay).Length : series;

    // The automatic colour of the series counted index (3c.08 in 1.5): Excel's colours in turn after white, the colour
    // it avoids left out.
    public static ExcelColor Colour(int index, ExcelColor skip)
    {
        int colour = (index + 1) % AutomaticColours;
        return (ExcelColor)(colour >= (int)skip ? colour + 1 : colour);
    }

    // The automatic pattern on a colour screen (3c.09 in 1.5): each lasts for a round of colours, and white is left out.
    public static ChartPattern ColourPattern(int index)
    {
        int pattern = index / AutomaticColours % (PatternCount - 1) + 1;
        return (ChartPattern)(pattern >= (int)ChartPattern.White ? pattern + 1 : pattern);
    }

    // The colour an automatic series avoids (3c.08 in 1.5): the plot area's foreground colour when the plot area has
    // the series' automatic pattern, else the chart area's on the same test, else white.
    public static ExcelColor AvoidedColour(Chart owner, int index)
    {
        var pattern = ColourPattern(index);
        return owner.PlotArea.BackgroundPattern == pattern ? owner.PlotArea.ForegroundColor
            : owner.ChartArea.BackgroundPattern == pattern ? owner.ChartArea.ForegroundColor
            : ExcelColor.White;
    }
}
