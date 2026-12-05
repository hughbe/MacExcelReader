using MacExcelReader.Rendering;

namespace MacExcelReader;

/// <summary>
/// What a macro's PRINT prints, as the runner hands it to <see cref="ExcelMacroRunner.Print"/>: the active worksheet or
/// macro sheet, the pages its range picks, how many copies, and each page as the QuickDraw picture Excel draws into the
/// printer's port (docs/Calculation.md, "PRINT"). The host prints the pages in order, all of them once for each copy,
/// as Excel does, or shows them for a preview.
/// </summary>
public sealed class ExcelPrintJob
{
    private readonly ExcelPrintLayout _layout;

    internal ExcelPrintJob(ExcelDocument document, ExcelPrintLayout layout, IReadOnlyList<ExcelPrintPage> pages, string title, DateTime time,
        int copies, bool manualFeed, bool preview)
    {
        Document = document;
        _layout = layout;
        Pages = pages;
        Title = title;
        Time = time;
        Copies = copies;
        ManualFeed = manualFeed;
        Preview = preview;
    }

    /// <summary>Gets the worksheet or macro sheet printed: the active document.</summary>
    public ExcelDocument Document { get; }

    /// <summary>
    /// Gets the pages printed, in Excel's order: those of the document's pages (<see cref="ExcelPrintPreview.GetPages"/>)
    /// from PRINT's first page to its last. Empty when the range is past the last page, which prints nothing.
    /// </summary>
    public IReadOnlyList<ExcelPrintPage> Pages { get; }

    /// <summary>Gets the window title the header and footer print for <c>&amp;f</c>.</summary>
    public string Title { get; }

    /// <summary>Gets the time the header and footer print for <c>&amp;d</c> and <c>&amp;t</c>: the runner's clock.</summary>
    public DateTime Time { get; }

    /// <summary>Gets how many copies to print, each one every page in turn.</summary>
    public int Copies { get; }

    /// <summary>
    /// Gets whether the paper is fed by hand (PRINT's feed 2, cut sheets): Excel asks for each sheet before printing its
    /// page, and stops when the request is cancelled.
    /// </summary>
    public bool ManualFeed { get; }

    /// <summary>
    /// Gets whether Excel 1.5's PRINT asked for a preview: Excel shows the pages in its Print Preview window rather than
    /// printing them.
    /// </summary>
    public bool Preview { get; }

    /// <summary>
    /// Gets a page as the QuickDraw picture (version 1, <c>PICT</c>) Excel draws it as, in the printer's dots, framed by
    /// the print record's page rectangle: what <see cref="ExcelPrintPreview.GetPagePicture"/> gives with this job's title
    /// and time.
    /// </summary>
    /// <param name="page">One of <see cref="Pages"/>.</param>
    public byte[] GetPicture(ExcelPrintPage page) => _layout.Record(page, Title, Time);
}
