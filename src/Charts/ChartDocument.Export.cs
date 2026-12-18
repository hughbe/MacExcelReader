using MacExcelReader.Export;

namespace MacExcelReader.Charts;

public sealed partial class ChartDocument
{
    /// <summary>
    /// Writes the chart as an Office Open XML workbook of one chart sheet, which Excel 2007 and later and LibreOffice
    /// open. The chart keeps its type, overlay, series, axes, scales, legend, titles, data labels, free text, arrows,
    /// patterns and colours, the colours as Excel 1.5 shows them on a colour screen. Each series refers to the cells
    /// it plots in the workbook its source document was exported to (<see cref="ExcelExportOptions.LinkTarget"/>, by
    /// default the document's name with <c>.xlsx</c>), and holds the values the chart file holds, so the chart draws
    /// without that workbook. <see cref="ExcelExportOptions.SheetName"/> names the chart sheet.
    /// </summary>
    /// <returns>
    /// True if everything was carried over; false if an overlay or a free text was left out (see
    /// <see cref="ExportXlsx(Stream, out IReadOnlyList{ExcelExportIssue}, ExcelExportOptions?)"/>).
    /// </returns>
    public bool ExportXlsx(Stream stream, ExcelExportOptions? options = null) => ExportXlsx(stream, out var issues, options) && issues.Count == 0;

    /// <summary>
    /// Writes the chart as an Office Open XML workbook (see <see cref="ExportXlsx(Stream, ExcelExportOptions?)"/>),
    /// giving what could not be carried over as it is.
    /// </summary>
    /// <returns>True if <paramref name="issues"/> is empty.</returns>
    public bool ExportXlsx(Stream stream, out IReadOnlyList<ExcelExportIssue> issues, ExcelExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(stream);
        if (Charts.Count == 0)
        {
            throw new InvalidOperationException("The chart document holds no chart.");
        }

        var writer = new XlsxChartWorkbookWriter(this, options);
        writer.Write(stream);
        issues = writer.Issues;
        return issues.Count == 0;
    }

    /// <summary>Writes the chart as an Office Open XML workbook to a file (see <see cref="ExportXlsx(Stream, ExcelExportOptions?)"/>).</summary>
    public bool ExportXlsx(string path, ExcelExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        using var stream = File.Create(path);
        return ExportXlsx(stream, options);
    }
}
