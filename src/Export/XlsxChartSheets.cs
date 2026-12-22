using System.Globalization;
using System.Xml;

using MacExcelReader.Charts;

namespace MacExcelReader.Export;

// A workbook's chart sheets (ECMA-376 Part 1, §18.3.1.1): for each chart a chart sheet, the drawing that holds the
// chart, the chart part, and a drawing of the chart's free text and arrows when it has any.
internal sealed class XlsxChartSheets
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string RelationshipBase = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string SpreadsheetDrawing = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    private readonly List<(string Name, XlsxChartWriter Writer, ChartDocument Chart)> _charts = [];
    private readonly ExcelLanguage _language;

    // sheetFor gives, for a series' source document, the sheet text its references start with, or null for none;
    // language is the one headers' and footers' codes are in.
    public XlsxChartSheets(IEnumerable<ExcelExportChart> charts, Func<string, string?> sheetFor, List<ExcelExportIssue> issues, ISet<string> usedNames, ExcelLanguage language)
    {
        _language = language;
        foreach (var (chart, name) in charts)
        {
            ArgumentNullException.ThrowIfNull(chart);
            if (chart.Charts.Count == 0)
            {
                continue;
            }

            _charts.Add((SheetModel.UniqueSheetName(name, usedNames), new XlsxChartWriter(chart, sheetFor, issues), chart));
        }
    }

    public int Count => _charts.Count;

    public string NameAt(int index) => _charts[index].Name;

    // Writes every part, chart sheet by chart sheet, numbered from 1.
    public void WriteParts(Action<string, Action<XmlWriter>> writePart)
    {
        for (int i = 0; i < _charts.Count; i++)
        {
            int n = i + 1;
            var (_, writer, chart) = _charts[i];
            writePart($"xl/chartsheets/sheet{n}.xml", w => WriteChartSheet(w, chart));
            writePart($"xl/chartsheets/_rels/sheet{n}.xml.rels", w => WriteRelationships(w, ("rId1", "drawing", $"../drawings/drawing{n}.xml")));
            writePart($"xl/drawings/drawing{n}.xml", w => WriteDrawing(w, writer, n));
            writePart($"xl/drawings/_rels/drawing{n}.xml.rels", w => WriteRelationships(w, ("rId1", "chart", $"../charts/chart{n}.xml")));
            writePart($"xl/charts/chart{n}.xml", w => writer.WriteChart(w, writer.HasShapes ? "rId1" : null));
            if (writer.HasShapes)
            {
                writePart($"xl/charts/_rels/chart{n}.xml.rels", w => WriteRelationships(w, ("rId1", "chartUserShapes", $"../drawings/shapes{n}.xml")));
                writePart($"xl/drawings/shapes{n}.xml", writer.WriteUserShapes);
            }
        }
    }

    public void WriteContentTypes(Action<string, string> overridePart)
    {
        for (int n = 1; n <= _charts.Count; n++)
        {
            overridePart($"/xl/chartsheets/sheet{n}.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml");
            overridePart($"/xl/drawings/drawing{n}.xml", "application/vnd.openxmlformats-officedocument.drawing+xml");
            overridePart($"/xl/charts/chart{n}.xml", "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
            if (_charts[n - 1].Writer.HasShapes)
            {
                overridePart($"/xl/drawings/shapes{n}.xml", "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml");
            }
        }
    }

    // The workbook's relationship to chart sheet index (from 0).
    public static string RelationshipType => RelationshipBase + "chartsheet";

    public static string Target(int index) => $"chartsheets/sheet{index + 1}.xml";

    // A chart sheet: zoomed to fit its window, as Excel 1.x draws a chart in its window, with its page setup, and holding
    // the drawing.
    private void WriteChartSheet(XmlWriter w, ChartDocument chart)
    {
        var setup = chart.PageSetup ?? ChartPageSetup.CreateDefault();
        w.WriteStartElement("chartsheet", Main);
        w.WriteAttributeString("xmlns", "r", null, Relationships);
        w.WriteStartElement("sheetViews", Main);
        w.WriteStartElement("sheetView", Main);
        w.WriteAttributeString("zoomToFit", "1");
        w.WriteAttributeString("workbookViewId", "0");
        w.WriteEndElement();
        w.WriteEndElement();

        // A chart sheet's chart fills the page inside its margins, and xlsx has no setting for printing it at its size on
        // screen, so one with Screen Size gets margins that leave it the room it takes in Excel 1.x.
        var (left, right, top, bottom) = ChartPrinting.ScreenSizeMargins(chart) ?? (setup.LeftMargin, setup.RightMargin, setup.TopMargin, setup.BottomMargin);
        XlsxWriter.WritePageMargins(w, left, right, top, bottom);
        if (setup.PaperWidth > 0 && setup.PaperHeight > 0)
        {
            // The shape of the paper it was set up for says which way round the chart prints.
            w.WriteStartElement("pageSetup", Main);
            bool landscape = setup.PaperWidth > setup.PaperHeight;
            w.WriteAttributeString("orientation", landscape ? "landscape" : "portrait");
            if (!landscape)
            {
                // The attribute's default, which LibreOffice 26.8 takes as false, giving the chart sheet a landscape page.
                w.WriteAttributeString("usePrinterDefaults", "1");
            }

            w.WriteEndElement();
        }

        XlsxWriter.WriteHeaderFooter(w, setup.Header, setup.Footer, _language);
        w.WriteStartElement("drawing", Main);
        w.WriteAttributeString("id", Relationships, "rId1");
        w.WriteEndElement();
        w.WriteEndElement();
    }

    // The drawing a chart sheet holds: the chart in one frame, at the size Excel last drew it.
    private static void WriteDrawing(XmlWriter w, XlsxChartWriter writer, int number)
    {
        var (width, height) = writer.Size;
        string cx = width.ToString(CultureInfo.InvariantCulture), cy = height.ToString(CultureInfo.InvariantCulture);
        w.WriteStartElement("xdr", "wsDr", SpreadsheetDrawing);
        w.WriteAttributeString("xmlns", "a", null, XlsxChartWriter.DrawingNamespace);
        w.WriteStartElement("xdr", "absoluteAnchor", SpreadsheetDrawing);
        w.WriteStartElement("xdr", "pos", SpreadsheetDrawing);
        w.WriteAttributeString("x", "0");
        w.WriteAttributeString("y", "0");
        w.WriteEndElement();
        w.WriteStartElement("xdr", "ext", SpreadsheetDrawing);
        w.WriteAttributeString("cx", cx);
        w.WriteAttributeString("cy", cy);
        w.WriteEndElement();

        w.WriteStartElement("xdr", "graphicFrame", SpreadsheetDrawing);
        w.WriteAttributeString("macro", string.Empty);
        w.WriteStartElement("xdr", "nvGraphicFramePr", SpreadsheetDrawing);
        w.WriteStartElement("xdr", "cNvPr", SpreadsheetDrawing);
        w.WriteAttributeString("id", "2");
        w.WriteAttributeString("name", $"Chart {number}");
        w.WriteEndElement();
        w.WriteStartElement("xdr", "cNvGraphicFramePr", SpreadsheetDrawing);
        w.WriteStartElement("a", "graphicFrameLocks", XlsxChartWriter.DrawingNamespace);
        w.WriteAttributeString("noGrp", "1");
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteStartElement("xdr", "xfrm", SpreadsheetDrawing);
        w.WriteStartElement("a", "off", XlsxChartWriter.DrawingNamespace);
        w.WriteAttributeString("x", "0");
        w.WriteAttributeString("y", "0");
        w.WriteEndElement();
        w.WriteStartElement("a", "ext", XlsxChartWriter.DrawingNamespace);
        w.WriteAttributeString("cx", cx);
        w.WriteAttributeString("cy", cy);
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteStartElement("a", "graphic", XlsxChartWriter.DrawingNamespace);
        w.WriteStartElement("a", "graphicData", XlsxChartWriter.DrawingNamespace);
        w.WriteAttributeString("uri", XlsxChartWriter.ChartNamespace);
        w.WriteStartElement("c", "chart", XlsxChartWriter.ChartNamespace);
        w.WriteAttributeString("xmlns", "r", null, Relationships);
        w.WriteAttributeString("id", Relationships, "rId1");
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteEndElement();

        w.WriteElementString("xdr", "clientData", SpreadsheetDrawing, null);
        w.WriteEndElement();
        w.WriteEndElement();
    }

    private static void WriteRelationships(XmlWriter w, (string Id, string Type, string Target) relationship)
    {
        w.WriteStartElement("Relationships", PackageRelationships);
        w.WriteStartElement("Relationship", PackageRelationships);
        w.WriteAttributeString("Id", relationship.Id);
        w.WriteAttributeString("Type", RelationshipBase + relationship.Type);
        w.WriteAttributeString("Target", relationship.Target);
        w.WriteEndElement();
        w.WriteEndElement();
    }
}
