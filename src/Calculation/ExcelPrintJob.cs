using MacExcelReader.Charts;
using MacExcelReader.Rendering;

namespace MacExcelReader;

/// <summary>
/// What a macro's PRINT prints, as the runner hands it to <see cref="ExcelMacroRunner.Print"/>: the active worksheet,
/// macro sheet or chart, the pages its range picks, how many copies, and each page as the QuickDraw picture Excel draws
/// into the printer's port (docs/Calculation.md, "PRINT"). The host prints the pages in order, all of them once for
/// each copy, as Excel does, or shows them for a preview.
/// </summary>
public sealed class ExcelPrintJob
{
    private readonly ExcelPrintLayout? _layout;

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

    internal ExcelPrintJob(ChartDocument chart, string title, DateTime time, int copies, bool manualFeed)
    {
        Chart = chart;
        Pages = [new ExcelPrintPage(1, 0, 0, 0, 0)];
        Title = title;
        Time = time;
        Copies = copies;
        ManualFeed = manualFeed;
    }

    /// <summary>Gets the worksheet or macro sheet printed, or null when the job prints a chart.</summary>
    public ExcelDocument? Document { get; }

    /// <summary>
    /// Gets the chart printed, or null when the job prints a sheet. Excel prints a chart on one page whatever PRINT's
    /// range (<c>51.34</c>): get it with <see cref="GetChartPicture"/>.
    /// </summary>
    public ChartDocument? Chart { get; }

    /// <summary>
    /// Gets the pages printed, in Excel's order: those of the document's pages (<see cref="ExcelPrintPreview.GetPages"/>)
    /// from PRINT's first page to its last. Empty when the range is past the last page, which prints nothing. A chart
    /// has the one page, numbered 1.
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
    /// Gets a sheet's page as the QuickDraw picture (version 1, <c>PICT</c>) Excel draws it as, in the printer's dots,
    /// framed by the print record's page rectangle: what <see cref="ExcelPrintPreview.GetPagePicture"/> gives with this
    /// job's title and time.
    /// </summary>
    /// <param name="page">One of <see cref="Pages"/>.</param>
    /// <exception cref="InvalidOperationException">The job prints a chart, which <see cref="GetChartPicture"/> draws.</exception>
    public byte[] GetPicture(ExcelPrintPage page)
        => _layout is { } layout ? layout.Record(page, Title, Time) : throw new InvalidOperationException("A chart's page needs the System's fonts: use GetChartPicture.");

    /// <summary>
    /// Gets a chart's page as the QuickDraw picture Excel 1.00 prints, in the printer's dots, framed by the print
    /// record's page rectangle: what <see cref="ChartRenderer.GetPrintedPage"/> gives with this job's title and time.
    /// </summary>
    /// <param name="fonts">The System's fonts, which the chart is laid out and drawn in.</param>
    /// <param name="version">The release that draws it.</param>
    /// <exception cref="InvalidOperationException">The job prints a sheet, which <see cref="GetPicture"/> draws.</exception>
    public byte[] GetChartPicture(MacFontSet fonts, ExcelVersion version = ExcelVersion.Excel100)
    {
        ArgumentNullException.ThrowIfNull(fonts);
        if (Chart is not { } chart)
        {
            throw new InvalidOperationException("The job prints a sheet: use GetPicture.");
        }

        return ChartRenderer.GetPrintedPage(chart, fonts, ChartPrinting.Create(chart, fonts), Title, Time, version);
    }
}
