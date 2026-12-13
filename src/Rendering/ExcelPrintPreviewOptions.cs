namespace MacExcelReader.Rendering;

/// <summary>
/// Options for <see cref="ExcelPrintPreview"/>: what a page's header and footer print, and which window's settings
/// the page takes.
/// </summary>
public sealed record ExcelPrintPreviewOptions
{
    /// <summary>
    /// Gets the window's title, which the header and footer code <c>&amp;f</c> prints. Excel 1.00 puts the volume in
    /// front of the name of a file on another disk (<c>Data:Sales</c>). Defaults to <c>Worksheet1</c>, or
    /// <c>Macro1</c> for a macro sheet.
    /// </summary>
    public string? Title { get; init; }

    /// <summary>
    /// Gets the time the page is printed at, which the codes <c>&amp;d</c> and <c>&amp;t</c> print. Defaults to now.
    /// </summary>
    public DateTime? Time { get; init; }

    /// <summary>
    /// Gets which of the document's windows to print from: its row-heading width and whether it shows formulas
    /// change the page. Defaults to the first, the front window.
    /// </summary>
    public int Window { get; init; }

    /// <summary>
    /// Gets a point in the Preview window's contents, from its top left corner below the title bar, where the page was
    /// clicked: on the paper, Excel shows the page full size with the spot clicked under the pointer and no buttons.
    /// Null, the default, or a point off the paper shows the page shrunk.
    /// </summary>
    public (int X, int Y)? FullSizeAt { get; init; }

    /// <summary>
    /// Gets the release whose Print Preview to draw: Excel 1.5's window has four buttons (Next, Previous, Cancel and
    /// Print) where 1.00 and 1.03 have two, and 1.03 fits text in a font size with no bitmap as its windows do
    /// (docs/Display.md). Defaults to Excel 1.00.
    /// </summary>
    public ExcelVersion Version { get; init; } = ExcelVersion.Excel100;

    /// <summary>
    /// Gets the language cells show logical values, errors and built-in formats in, and the header and footer codes are
    /// read in; null, the default, for the release's own (<see cref="ExcelLanguage.For"/>).
    /// </summary>
    public ExcelLanguage? Language { get; init; }

    /// <summary>
    /// Gets the width of the Mac's screen in pixels, which the window fills and the paper is shrunk to fit:
    /// <see cref="MacPlusScreenWidth"/>, the default, or 640 for the Mac II's screen.
    /// </summary>
    public int ScreenWidth { get; init; } = MacPlusScreenWidth;

    /// <summary>
    /// Gets the height of the Mac's screen in pixels, its menu bar included: <see cref="MacPlusScreenHeight"/>, the
    /// default, or 480 for the Mac II's screen.
    /// </summary>
    public int ScreenHeight { get; init; } = MacPlusScreenHeight;

    /// <summary>The width of the Mac Plus's screen in pixels.</summary>
    public const int MacPlusScreenWidth = 512;

    /// <summary>The height of the Mac Plus's screen in pixels.</summary>
    public const int MacPlusScreenHeight = 342;
}
