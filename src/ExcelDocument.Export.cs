using MacExcelReader.Export;

namespace MacExcelReader;

public sealed partial class ExcelDocument
{
    /// <summary>
    /// Writes the document as an Office Open XML workbook of one sheet, which Excel 2007 and later, LibreOffice and
    /// Numbers open: an <c>.xlsx</c> file for a worksheet, or an <c>.xlsm</c> file for a macro sheet, which only a
    /// macro-enabled workbook can hold. The workbook keeps the cells and their current values, formulas, number
    /// formats, fonts, alignment, borders and protection, column widths, names, links to other documents, the first
    /// window, Page Setup and the calculation settings, and counts dates from 1904 as Excel 1.x does.
    /// </summary>
    /// <returns>
    /// True if everything was carried over; false if a formula was written as its value or a name was left out or
    /// renamed (see <see cref="ExportXlsx(Stream, out IReadOnlyList{ExcelExportIssue}, ExcelExportOptions?)"/>).
    /// </returns>
    public bool ExportXlsx(Stream stream, ExcelExportOptions? options = null) => ExportXlsx(stream, out var issues, options) && issues.Count == 0;

    /// <summary>
    /// Writes the document as an Office Open XML workbook (see <see cref="ExportXlsx(Stream, ExcelExportOptions?)"/>),
    /// giving what could not be carried over as it is.
    /// </summary>
    /// <returns>True if <paramref name="issues"/> is empty.</returns>
    public bool ExportXlsx(Stream stream, out IReadOnlyList<ExcelExportIssue> issues, ExcelExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(stream);
        var writer = new XlsxWriter(this, options);
        writer.Write(stream);
        issues = writer.Issues;
        return issues.Count == 0;
    }

    /// <summary>Writes the document as an Office Open XML workbook to a file (see <see cref="ExportXlsx(Stream, ExcelExportOptions?)"/>).</summary>
    public bool ExportXlsx(string path, ExcelExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        using var stream = File.Create(path);
        return ExportXlsx(stream, options);
    }

    /// <summary>
    /// Writes the document as an Excel 97–2003 workbook (<c>.xls</c>, BIFF8) of one sheet, which every version of
    /// Excel since 97 and most other spreadsheets open. It keeps what <see cref="ExportXlsx(Stream, ExcelExportOptions?)"/>
    /// keeps; a macro sheet stays a macro sheet.
    /// </summary>
    /// <returns>True if everything was carried over (see <see cref="ExportXls(Stream, out IReadOnlyList{ExcelExportIssue}, ExcelExportOptions?)"/>).</returns>
    public bool ExportXls(Stream stream, ExcelExportOptions? options = null) => ExportXls(stream, out var issues, options) && issues.Count == 0;

    /// <summary>
    /// Writes the document as an Excel 97–2003 workbook (see <see cref="ExportXls(Stream, ExcelExportOptions?)"/>),
    /// giving what could not be carried over as it is.
    /// </summary>
    /// <returns>True if <paramref name="issues"/> is empty.</returns>
    public bool ExportXls(Stream stream, out IReadOnlyList<ExcelExportIssue> issues, ExcelExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(stream);
        var writer = new Biff8Writer(this, options);
        writer.Write(stream);
        issues = writer.Issues;
        return issues.Count == 0;
    }

    /// <summary>Writes the document as an Excel 97–2003 workbook to a file (see <see cref="ExportXls(Stream, ExcelExportOptions?)"/>).</summary>
    public bool ExportXls(string path, ExcelExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        using var stream = File.Create(path);
        return ExportXls(stream, options);
    }
}
