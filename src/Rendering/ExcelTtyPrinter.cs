namespace MacExcelReader.Rendering;

/// <summary>
/// Prints a worksheet or macro sheet as Excel 1.00 does to a TTY printer, a printer on a serial port that Excel sends
/// plain text (docs/Display.md, "TTY printing"): the print record's TTY margins, width and length in characters and
/// lines, or Excel's own when the document has none, its header, footer, headings and printer message.
/// </summary>
public static class ExcelTtyPrinter
{
    /// <summary>
    /// Gets the pages a sheet prints on to a TTY printer, in the order Excel prints them: none for a sheet with nothing
    /// in it.
    /// </summary>
    /// <param name="document">The worksheet or macro sheet.</param>
    /// <param name="window">The window whose settings the pages take (whether it shows formulas).</param>
    /// <exception cref="InvalidOperationException">The document has no such window.</exception>
    public static IReadOnlyList<ExcelPrintPage> GetPages(ExcelDocument document, int window = 0)
    {
        ArgumentNullException.ThrowIfNull(document);
        return new ExcelPrintLayout(document, window, tty: true).Paginate();
    }

    /// <summary>
    /// Gets what Excel sends a TTY printer to print a sheet, in Mac Roman: the printer message, then every page, all of
    /// them once for each copy. Lines end with a line feed and a carriage return, and pages with a form feed and a
    /// carriage return, unless the printer message chose others.
    /// </summary>
    /// <param name="document">The worksheet or macro sheet.</param>
    /// <param name="options">The title and time the header and footer print, the window to print from, and the release.</param>
    /// <param name="copies">How many copies.</param>
    /// <exception cref="InvalidOperationException">The document has no such window.</exception>
    public static byte[] Print(ExcelDocument document, ExcelPrintPreviewOptions? options = null, int copies = 1)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentOutOfRangeException.ThrowIfNegative(copies);
        options ??= new ExcelPrintPreviewOptions();
        var layout = new ExcelPrintLayout(document, options.Window, options.Version, tty: true, options.Language);
        string title = options.Title ?? (document.Kind == ExcelDocumentKind.MacroSheet ? "Macro1" : "Worksheet1");
        return layout.PrintTty(layout.Paginate(), copies, title, options.Time ?? DateTime.Now);
    }
}
