namespace MacExcelReader.Charts;

/// <summary>
/// The device Excel draws a chart on (docs/Display.md, "Printing a chart"): how the device's dots map onto the drawing's
/// twips (<c>32.01</c>, <c>32.02</c>: a length times the one rectangle's side over the other's, truncated), the scale a
/// legend key's ascent takes (<c>33.1d</c>), and the size each font is drawn at (<c>33.22</c>). On screen a pixel is 20
/// twips each way and fonts keep their sizes.
/// </summary>
internal sealed class ChartDevice
{
    private readonly Func<int, int, int>? _fontSize;

    public ChartDevice(int twipsWide, int twipsHigh, int dotsWide, int dotsHigh, int keyNumerator = 1, int keyDenominator = 1, Func<int, int, int>? fontSize = null,
        (int Across, int Down)? seriesClip = null)
    {
        (SeriesClipAcross, SeriesClipDown) = seriesClip ?? (3 * dotsWide * 20 / Math.Max(1, twipsWide), 3 * dotsHigh * 20 / Math.Max(1, twipsHigh));
        TwipsWide = Math.Max(1, twipsWide);
        TwipsHigh = Math.Max(1, twipsHigh);
        DotsWide = Math.Max(1, dotsWide);
        DotsHigh = Math.Max(1, dotsHigh);
        KeyNumerator = keyNumerator;
        KeyDenominator = Math.Max(1, keyDenominator);
        _fontSize = fontSize;
    }

    /// <summary>The screen: 20 twips a pixel each way.</summary>
    public static ChartDevice Screen { get; } = new(20, 20, 1, 1);

    public int TwipsWide { get; }

    public int TwipsHigh { get; }

    public int DotsWide { get; }

    public int DotsHigh { get; }

    /// <summary>The device's vertical resolution over its horizontal one, both divided by their greatest common divisor
    /// (g240c+4, +6): 9 and 10 for the ImageWriter's 72 by 80 dots, 1 and 1 on screen.</summary>
    public int KeyNumerator { get; }

    public int KeyDenominator { get; }

    /// <summary>
    /// How far the series' clip reaches past the plot area's right side (a scatter chart's) and foot (a line, area or
    /// scatter chart's), in dots (31.03): three of the device's pixels, 20 twips each, at the device's own resolution.
    /// On screen that is 3 pixels; on the ImageWriter 3 dots down and 3 across (60 twips at 72 and 80 dots an inch).
    /// </summary>
    public int SeriesClipAcross { get; }

    public int SeriesClipDown { get; }

    /// <summary>A horizontal length in dots as twips (32.01).</summary>
    public int TwipsAcross(int dots) => (int)((long)dots * TwipsWide / DotsWide);

    /// <summary>A vertical length in dots as twips (32.01).</summary>
    public int TwipsDown(int dots) => (int)((long)dots * TwipsHigh / DotsHigh);

    /// <summary>A horizontal length in twips as dots (32.02).</summary>
    public int DotsAcross(int twips) => (int)((long)twips * DotsWide / TwipsWide);

    /// <summary>A vertical length in twips as dots (32.02).</summary>
    public int DotsDown(int twips) => (int)((long)twips * DotsHigh / TwipsHigh);

    /// <summary>The size a font is drawn at on the device: its own on screen.</summary>
    public int FontSize(int family, int size) => _fontSize is null ? size : _fontSize(family, size);
}
