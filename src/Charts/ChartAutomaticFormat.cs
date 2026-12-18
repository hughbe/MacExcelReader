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

    // Whether a series' points are written with formats of their own: a pie's slices each take their own, varied by
    // category or not, as do the points of a chart that varies by point.
    public static bool WritesPointFormats(ChartDocument document, Chart chart) => chart.Type == ChartType.Pie || VariesByPoint(document, chart);

    // Whether a chart has a point-format record for this series or point of its own.
    public static bool HasOwnFormat(Chart chart, int seriesOrPoint)
    {
        foreach (var format in chart.PointFormats)
        {
            if (format.SeriesOrPoint == seriesOrPoint)
            {
                return true;
            }
        }

        return false;
    }

    // In a line or scatter chart of one series, each point takes its own format for its marker and the line to it,
    // whether or not the chart varies by category (docs/Display.md, "A line chart's series").
    public static bool PointsHaveOwnFormats(ChartDocument document, Chart chart)
        => chart.Type is ChartType.Line or ChartType.Scatter && document.SeriesOf(chart).Length == 1;

    // A pie, or a column or area chart of one series, that varies by category gives each point an area of its own.
    // A line or scatter chart's markers do not vary (PointsHaveOwnFormats).
    public static bool VariesByPoint(ChartDocument document, Chart chart) => chart.Type switch
    {
        ChartType.Pie => chart.VaryByCategory,
        ChartType.Line or ChartType.Scatter => false,
        _ => chart.VaryByCategory && document.SeriesOf(chart).Length == 1,
    };

    // A series' line (3c.03 in 1.5): in a line chart of more than one series whose lines are automatic and which has
    // no markers, Excel's colours in turn, and for each round of seven the next line pattern; otherwise its own,
    // black while automatic. A scatter chart joins its points only when the line is set.
    public static (ChartPattern Pattern, ExcelColor Colour) SeriesLine(ChartDocument document, Chart chart, ChartPointFormat format, int index)
    {
        if (chart.Type == ChartType.Line && format.AutomaticLine && !format.AutomaticMarker && format.Marker == ChartMarker.None
            && document.SeriesOf(chart).Length > 1)
        {
            return ((ChartPattern)(index / AutomaticColours % PatternCount + 1), Colour(index, AvoidedColour(chart, index)));
        }

        if (chart.Type == ChartType.Scatter && format.AutomaticLine)
        {
            return (ChartPattern.None, ExcelColor.Black);
        }

        return format.AutomaticLine ? (ChartPattern.Solid, ExcelColor.Black) : (format.Line.Pattern, format.Line.Color);
    }

    // The border of a bar, area or slice: its own line, or a solid black one while automatic.
    public static (ChartPattern Pattern, ExcelColor Colour) Border(ChartPointFormat format)
        => format.AutomaticLine ? (ChartPattern.Solid, ExcelColor.Black) : (format.Line.Pattern, format.Line.Color);

    // An area's fill: its own pattern and colours, or for an automatic area the pattern and colour of its turn
    // (3c.03, 3c.08, 3c.09 in 1.5). An automatic pie slice is filled only when the pie varies by category. A
    // pattern whose two colours are the same is drawn in its foreground colour on white.
    public static (ChartPattern Pattern, ExcelColor Fore, ExcelColor Back) Fill(Chart chart, ChartPointFormat format, int index)
    {
        if (!format.AutomaticArea)
        {
            var fore = format.AreaForegroundColor;
            return (format.AreaPattern, fore, format.AreaBackgroundColor == fore ? ExcelColor.White : format.AreaBackgroundColor);
        }

        if (chart.Type == ChartType.Pie && !chart.VaryByCategory)
        {
            return (ChartPattern.None, ExcelColor.Black, ExcelColor.White);
        }

        var skip = index <= ExcelColours && chart.DropLines.Pattern != ChartPattern.None ? chart.DropLines.Color : AvoidedColour(chart, index);
        var colour = Colour(index, skip);
        return (ColourPattern(index), colour, colour == ExcelColor.White ? ExcelColor.Black : ExcelColor.White);
    }

    // A marker and its colours, of its set pixels and of its mask's, which fills a hollow marker's inside (3c.03 in
    // 1.5): an automatic marker takes the markers in turn, a round of colours each. A scatter chart's markers take
    // their series' area colours; a line chart's automatic marker Excel's colours in turn after white, on white, and
    // any other its point format's area colours.
    public static (ChartMarker Marker, ExcelColor Fore, ExcelColor Back) Marker(Chart chart, ChartPointFormat format, int index)
    {
        var marker = format.AutomaticMarker ? (ChartMarker)(index / AutomaticColours % MarkerCount15 + 1) : format.Marker;
        if (chart.Type == ChartType.Scatter)
        {
            var (_, fore, back) = Fill(chart, format, index);
            return (marker, fore, back);
        }

        if (format.AutomaticMarker)
        {
            return (marker, Colour(index, ExcelColor.White), ExcelColor.White);
        }

        var colour = format.AreaForegroundColor;
        return (marker, colour, format.AreaBackgroundColor == colour ? ExcelColor.White : format.AreaBackgroundColor);
    }

    // Whether a marker is drawn filled rather than as an outline.
    public static bool IsFilled(ChartMarker marker) => marker is ChartMarker.FilledDiamond or ChartMarker.FilledSquare or ChartMarker.FilledTriangle;
}
