using System.Buffers.Binary;
using MacExcelReader.Rendering;

namespace MacExcelReader.Charts;

/// <summary>The printer a chart is drawn for, as the print record's <c>wDev</c> names it (its high byte).</summary>
public enum ChartPrinterKind
{
    /// <summary>A printer whose fonts Excel leaves at their sizes.</summary>
    Other = 0,

    /// <summary>The ImageWriter: Excel draws each font at the size that fits the dots its screen size covers.</summary>
    ImageWriter = 1,

    /// <summary>The LaserWriter: Excel scales each font by the page's width over the window's.</summary>
    LaserWriter = 3,
}

/// <summary>
/// How Excel 1.00 draws a chart for the printer (<c>30.22</c>, <c>30.0f</c>, <c>30.26</c>; docs/Display.md, "Printing a
/// chart"): the rectangle of the page it fills, in the printer's dots, and the size it draws each font at. The drawing
/// keeps the screen's twips (the chart's <see cref="ChartDocument.ChartWidth"/> by <see cref="ChartDocument.ChartHeight"/>)
/// and the window's proportions: with Fit to Page it is as large as the printable rectangle allows, with Screen Size as
/// large as the window's pixels taken as dots allow, centred either way.
/// </summary>
public sealed class ChartPrinting
{
    private readonly MacFontSet _fonts;
    private readonly Dictionary<(int Family, int Size), int> _sizes = [];
    private readonly int _screenWidth;

    private ChartPrinting(ChartDocument document, MacFontSet fonts)
    {
        _fonts = fonts;
        var setup = document.PageSetup;
        ReadOnlySpan<byte> record = setup is null || setup.PrintRecord.IndexOfAnyExcept((byte)0) < 0 ? ExcelPrintPreview.DefaultPrintRecord : setup.PrintRecord;
        VerticalResolution = Math.Max(1, (int)BinaryPrimitives.ReadInt16BigEndian(record[4..]));
        HorizontalResolution = Math.Max(1, (int)BinaryPrimitives.ReadInt16BigEndian(record[6..]));
        Printer = (ChartPrinterKind)record[24] is ChartPrinterKind.ImageWriter or ChartPrinterKind.LaserWriter ? (ChartPrinterKind)record[24] : ChartPrinterKind.Other;
        PrintRecord = record.ToArray();

        // Page Setup's defaults give a chart the header and footer they give a sheet (51.16).
        var defaults = setup is null ? ExcelPrintSetup.CreateDefault() : null;
        Header = setup?.Header ?? defaults!.Header ?? string.Empty;
        Footer = setup?.Footer ?? defaults!.Footer ?? string.Empty;

        // A chart with no page setup is given Page Setup's defaults, Fit to Page among them (51.16).
        FitToPage = setup?.FitToPage ?? true;
        // A chart's page setup holds a print width and height in the place of the right and bottom margins: the chart
        // prints in that much room from the left and top margins (51.3d). Page Setup gives a new one the paper less the
        // default margins (51.17), 7 by 9 inches on US Letter.
        var printable = setup is null
            ? ExcelPrintLayout.PrintableRect(record, 0.75, 0.75, 1, 1)
            : ExcelPrintLayout.ChartPrintableRect(record, setup.LeftMargin, setup.PrintWidth, setup.TopMargin, setup.PrintHeight);

        // The dots the drawing may fill (30.22): the printable rectangle, or the window's pixels.
        int dotsWide = FitToPage ? printable.Width : document.WindowWidth, dotsHigh = FitToPage ? printable.Height : document.WindowHeight;
        int twipsWide = dotsWide * Twips / HorizontalResolution, twipsHigh = dotsHigh * Twips / VerticalResolution;
        int screenWide = Math.Max(1, (int)document.ChartWidth), screenHigh = Math.Max(1, (int)document.ChartHeight);
        var (top, left, bottom, right) = Fit(dotsWide, dotsHigh, twipsWide, twipsHigh, screenWide, screenHigh);
        Rectangle = (top + printable.Top, left + printable.Left, bottom + printable.Top, right + printable.Left);
        _screenWidth = Math.Max(1, document.WindowWidth - 16);
        PageWidth = dotsWide;

        int gcd = Gcd(HorizontalResolution, VerticalResolution);
        // 30.22, 31.03: the series' clip reaches three of the printer's pixels further, each the larger of a dot's twips
        // across and down, measured against the space at the printer's resolution.
        int pixel = Math.Max(Twips / HorizontalResolution, Twips / VerticalResolution);
        var seriesClip = (MulDiv(3 * pixel, dotsWide, twipsWide), MulDiv(3 * pixel, dotsHigh, twipsHigh));
        Device = new ChartDevice(screenWide, screenHigh, right - left, bottom - top, VerticalResolution / gcd, HorizontalResolution / gcd,
            FitToPage && Printer != ChartPrinterKind.Other ? FontSize : null, seriesClip);
        DeviceAfterCopy = new ChartDevice(screenWide, screenHigh, right - left, bottom - top);
    }

    private const int Twips = 1440;

    // 30.0f: as large as fits in the dots with the window's proportions, centred.
    private static (int Top, int Left, int Bottom, int Right) Fit(int dotsWide, int dotsHigh, int twipsWide, int twipsHigh, int screenWide, int screenHigh)
    {
        if (MulDiv(twipsWide, screenHigh, screenWide) < twipsHigh)
        {
            int height = MulDiv(MulDiv(dotsHigh, screenHigh, twipsHigh), twipsWide, screenWide);
            return ((dotsHigh - height) / 2, 0, (dotsHigh + height) / 2, dotsWide);
        }

        int width = MulDiv(MulDiv(dotsWide, screenWide, twipsWide), twipsHigh, screenHigh);
        return (0, (dotsWide - width) / 2, dotsHigh, (dotsWide + width) / 2);
    }

    /// <summary>
    /// Gets the inches of paper left on each side of a chart printed at its window's size (Screen Size), never below 0, or
    /// null for a chart printed with Fit to Page, one with no paper in its print record or one with no window.
    /// </summary>
    internal static (double Left, double Right, double Top, double Bottom)? ScreenSizeMargins(ChartDocument document)
    {
        if (document.PageSetup is not { FitToPage: false, PaperWidth: > 0, PaperHeight: > 0 } setup
            || document.WindowWidth <= 0 || document.WindowHeight <= 0 || document.ChartWidth <= 0 || document.ChartHeight <= 0)
        {
            return null;
        }

        var record = setup.PrintRecord;
        int down = BinaryPrimitives.ReadInt16BigEndian(record[4..]), across = BinaryPrimitives.ReadInt16BigEndian(record[6..]);
        int paperTop = BinaryPrimitives.ReadInt16BigEndian(record[16..]), paperLeft = BinaryPrimitives.ReadInt16BigEndian(record[18..]);
        var printable = ExcelPrintLayout.ChartPrintableRect(record, setup.LeftMargin, setup.PrintWidth, setup.TopMargin, setup.PrintHeight);
        var (top, left, bottom, right) = Fit(document.WindowWidth, document.WindowHeight, document.WindowWidth * Twips / across,
            document.WindowHeight * Twips / down, (int)document.ChartWidth, (int)document.ChartHeight);
        return (Inches(left + printable.Left - paperLeft, across), Math.Max(0, setup.PaperWidth - Inches(right + printable.Left - paperLeft, across)),
            Inches(top + printable.Top - paperTop, down), Math.Max(0, setup.PaperHeight - Inches(bottom + printable.Top - paperTop, down)));

        static double Inches(int dots, int resolution) => Math.Max(0, (double)dots / resolution);
    }

    /// <summary>Gets the printer's resolution across, in dots per inch: 80 for the ImageWriter.</summary>
    public int HorizontalResolution { get; }

    /// <summary>Gets the printer's resolution down, in dots per inch: 72 for the ImageWriter.</summary>
    public int VerticalResolution { get; }

    /// <summary>Gets the header printed above the chart, in the codes a sheet's takes (<c>&amp;f</c> by default).</summary>
    public string Header { get; }

    /// <summary>Gets the footer printed below the chart (<c>Page &amp;p</c> by default).</summary>
    public string Footer { get; }

    // The print record the page is printed with: the chart's, or Page Setup's default.
    internal byte[] PrintRecord { get; }

    /// <summary>Gets the printer, which decides the sizes fonts are drawn at.</summary>
    public ChartPrinterKind Printer { get; }

    /// <summary>Gets whether the chart fills the page (Page Setup's Fit to Page) rather than its window's size in dots
    /// (Screen Size).</summary>
    public bool FitToPage { get; }

    /// <summary>Gets the rectangle the chart's drawing fills on the page, in the printer's dots: top, left, bottom, right.</summary>
    public (int Top, int Left, int Bottom, int Right) Rectangle { get; }

    // The dots across the drawing may fill (g25ee): the printable rectangle's width, or the window's.
    private int PageWidth { get; }

    /// <summary>The device the chart is drawn on for the printer.</summary>
    internal ChartDevice Device { get; }

    /// <summary>
    /// The device Excel lays the chart out on once COPY.CHART has drawn it as printed (5a.0c): the printer's dots are
    /// left mapped onto the twips, but the fonts keep their sizes and the legend keys their screen scale, so the chart is
    /// saved with that layout.
    /// </summary>
    internal ChartDevice DeviceAfterCopy { get; }

    /// <summary>
    /// Gets how Excel 1.00 draws a chart for the printer its page setup names, or with Page Setup's defaults (the
    /// ImageWriter, US Letter, margins of 0.75, 0.75, 1 and 1 inch, Fit to Page) when it has none.
    /// </summary>
    /// <param name="document">The chart.</param>
    /// <param name="fonts">The System's fonts, which decide the sizes the ImageWriter draws them at.</param>
    public static ChartPrinting Create(ChartDocument document, MacFontSet fonts)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(fonts);
        return new ChartPrinting(document, fonts);
    }

    /// <summary>
    /// Gets the size Excel draws a font at for the printer (<c>33.22</c>). With Screen Size, or a printer other than the
    /// ImageWriter and LaserWriter, every font keeps its size. The LaserWriter scales it by the page's width over the
    /// window's. For the ImageWriter Excel takes the largest size whose line height and widest character, bold and
    /// italic, fit in the dots the screen size's cover, less one down (<c>30.26</c>), then the largest real size no larger
    /// when that is at least four-fifths of it, or the smallest real size when there is none no larger.
    /// </summary>
    /// <param name="family">The Macintosh font number; 1, the application font, is Geneva.</param>
    /// <param name="size">The size on screen.</param>
    public int FontSize(int family, int size)
    {
        if (!FitToPage || Printer == ChartPrinterKind.Other)
        {
            return size;
        }

        if (Printer == ChartPrinterKind.LaserWriter)
        {
            return MulDiv(size, PageWidth, _screenWidth);
        }

        if (family == 1)
        {
            family = 3;
        }

        lock (_sizes)
        {
            if (!_sizes.TryGetValue((family, size), out int printed))
            {
                printed = ImageWriterSize(family, size);
                _sizes[(family, size)] = printed;
            }

            return printed;
        }
    }

    // 30.26 and 30.27: the screen size's line height and widest character, bold and italic, in twips at 20 a pixel and
    // then as the device's dots; the largest size within both (the height less one); then the real sizes.
    private int ImageWriterSize(int family, int size)
    {
        if (_fonts.GetFont(family, size) is not { } screen)
        {
            return size;
        }

        int highest = MulDiv(LineHeight(screen) * 20, Device.DotsHigh, Device.TwipsHigh) - 1;
        int widest = MulDiv(WidMax(screen) * 20, Device.DotsWide, Device.TwipsWide);
        int fitted = 2;
        int width = 0, height = 0;
        for (; fitted < 128; fitted++)
        {
            var font = _fonts.GetFont(family, fitted);
            (width, height) = font is null ? (0, 0) : (WidMax(font), LineHeight(font));
            if (width >= widest || height >= highest)
            {
                break;
            }
        }

        if (width > widest || height > highest || fitted == 128)
        {
            fitted--;
        }

        // The family's real sizes, smallest first (2a.07: a FONT resource of that size).
        Span<int> real = stackalloc int[128];
        int count = 0;
        foreach (var font in _fonts.Fonts)
        {
            if (font.Family == family && font.IsReal && count < real.Length)
            {
                real[count++] = font.Size;
            }
        }

        if (count == 0)
        {
            return fitted;
        }

        real = real[..count];
        real.Sort();
        for (int i = count - 1; i >= 0; i--)
        {
            if (real[i] <= fitted)
            {
                return fitted * 4 / 5 > real[i] ? fitted : real[i];
            }
        }

        return real[0];

        // GetFontInfo in bold and italic: bold widens the widest character by a pixel.
        static int WidMax(MacBitmapFont font) => font.WidMax + 1;

        static int LineHeight(MacBitmapFont font) => font.Ascent + font.Descent + font.Leading;
    }

    // The Toolbox's muldiv: the product over the divisor, truncated.
    private static int MulDiv(int a, int b, int c) => c == 0 ? 0 : (int)((long)a * b / c);

    private static int Gcd(int a, int b)
    {
        while (b != 0)
        {
            (a, b) = (b, a % b);
        }

        return Math.Max(1, a);
    }
}
