namespace MacExcelReader.Charts;

/// <summary>
/// How Excel 1.5 colours a line of chart text on a colour screen (docs/Display.md, "Excel 1.5's text colour and
/// background"): the text's colour, the background colour of its port, and whether each line first erases its rectangle
/// in that background colour.
/// </summary>
/// <param name="Text">The colour the text is drawn in: black for automatic colour.</param>
/// <param name="Background">The colour a line's rectangle is erased with.</param>
/// <param name="Erases">Whether each line erases its rectangle before the text is drawn.</param>
public readonly record struct ChartTextColours(ExcelColor Text, ExcelColor Background, bool Erases)
{
    // The patterns that show more set pixels than clear ones: solid, 75% grey and the two mostly black diagonals.
    private const ushort MostlySetPatterns =
        1 << (int)ChartPattern.Solid | 1 << (int)ChartPattern.DarkGray | 1 << (int)ChartPattern.ThickDiagonalUp | 1 << (int)ChartPattern.ThickDiagonalDown;

    /// <summary>
    /// Gets the colours Excel 1.5 draws a text object in on a screen of four bits a pixel or more, where automatic
    /// background is not white out. The area behind the text is the first with a pattern of the text's own box, the
    /// plot area (for a data label or free text whose box meets it, as <paramref name="meetsPlotArea"/> says) and the
    /// chart area; with none, it is the window, white with black as its other colour.
    /// </summary>
    public static ChartTextColours OnColourScreen(ChartText text, Chart chart, bool meetsPlotArea)
    {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(chart);
        return Resolve(text.Font, text.Area, meetsPlotArea && text.Kind is ChartTextKind.DataLabel or ChartTextKind.FreeText ? chart.PlotArea : null, chart.ChartArea);
    }

    /// <summary>
    /// Gets the colours Excel 1.5 draws text with no box of its own in on a colour screen, such as an axis's tick labels
    /// in its <see cref="ChartAxis.Font"/>: the chart area is behind it.
    /// </summary>
    public static ChartTextColours OnColourScreen(ChartFontDescriptor font, Chart chart)
    {
        ArgumentNullException.ThrowIfNull(font);
        ArgumentNullException.ThrowIfNull(chart);
        return Resolve(font, null, null, chart.ChartArea);
    }

    private static ChartTextColours Resolve(ChartFontDescriptor font, ChartAreaFormat? box, ChartAreaFormat? plotArea, ChartAreaFormat chartArea)
    {
        var colour = font.AutomaticColor ? ExcelColor.Black : font.Color;
        if (font.Background == ChartTextBackground.Transparent)
        {
            return new(colour, ExcelColor.White, Erases: false);
        }

        bool whiteOut = font.Background == ChartTextBackground.WhiteOut;
        if (box is not null && Behind(box, colour, whiteOut) is { } own)
        {
            return own;
        }

        if (plotArea is not null && Behind(plotArea, colour, whiteOut) is { } plot)
        {
            return plot;
        }

        if (Behind(chartArea, colour, whiteOut) is { } area)
        {
            return area;
        }

        // The window: text its background colour, white, erases with its other colour, black.
        return colour == ExcelColor.White ? new(colour, ExcelColor.Black, Erases: true) : new(colour, ExcelColor.White, whiteOut);
    }

    // Of an area's two colours, the one its pattern shows most of is the text's background, or the other where that is
    // the text's colour. The text erases when it is white out or the most-shown colour, or the other colour over a
    // pattern other than solid and white. An area with no pattern is not behind the text.
    private static ChartTextColours? Behind(ChartAreaFormat area, ExcelColor colour, bool whiteOut)
    {
        var pattern = area.BackgroundPattern;
        if (pattern == ChartPattern.None)
        {
            return null;
        }

        var (most, other) = Colours(area);
        bool erases = whiteOut || colour == most || (pattern is not (ChartPattern.Solid or ChartPattern.White) && colour == other);
        return new(colour, colour == most ? other : most, erases);
    }

    // An area's two colours: the one its pattern shows most of, then the other.
    internal static (ExcelColor Most, ExcelColor Other) Colours(ChartAreaFormat area)
        => (MostlySetPatterns & (1 << (int)area.BackgroundPattern)) != 0
            ? (area.ForegroundColor, area.BackgroundColor)
            : (area.BackgroundColor, area.ForegroundColor);
}
