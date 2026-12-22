using System.IO.Compression;
using System.Xml;

using MacExcelReader.Charts;

namespace MacExcelReader.Export;

// Writes a chart document on its own as an Office Open XML workbook of one chart sheet, whose series refer to the
// workbooks their source documents were exported to.
internal sealed class XlsxChartWorkbookWriter
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string RelationshipBase = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    // A linked workbook's default extension: the source documents are worksheets, exported as .xlsx.
    private const string LinkExtension = ".xlsx";

    private readonly XlsxChartSheets _sheets;
    private readonly Func<string, ExcelExportLink> _linkTarget;
    private readonly bool _linkSeries;
    private readonly List<(string Document, ExcelExportLink Target)> _links = [];
    private readonly List<ExcelExportIssue> _issues = [];

    public XlsxChartWorkbookWriter(ChartDocument chart, ExcelExportOptions? options)
    {
        _linkTarget = XlsxWriter.LinkTargetOf(options, LinkExtension);
        _linkSeries = options?.LinkChartSeries ?? true;
        string name = string.IsNullOrEmpty(options?.SheetName) ? DefaultChartSheetName : options.SheetName;
        _sheets = new XlsxChartSheets([new ExcelExportChart(chart, name)], SheetFor, _issues, new HashSet<string>(StringComparer.OrdinalIgnoreCase),
            options?.Language ?? ExcelLanguage.English);
    }

    // The name of a chart's sheet when the options give none.
    public const string DefaultChartSheetName = "Chart1";

    public IReadOnlyList<ExcelExportIssue> Issues => _issues;

    public void Write(Stream stream)
    {
        using var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true);

        // The chart goes first: it links the documents its series come from.
        _sheets.WriteParts((path, write) => XlsxWriter.WritePart(zip, path, write));
        XlsxWriter.WritePart(zip, "[Content_Types].xml", WriteContentTypes);
        XlsxWriter.WritePart(zip, "_rels/.rels", w =>
        {
            w.WriteStartElement("Relationships", PackageRelationships);
            XlsxWriter.Relationship(w, "rId1", RelationshipBase + "officeDocument", "xl/workbook.xml");
            w.WriteEndElement();
        });
        XlsxWriter.WritePart(zip, "xl/workbook.xml", WriteWorkbook);
        XlsxWriter.WritePart(zip, "xl/_rels/workbook.xml.rels", WriteWorkbookRelationships);
        XlsxWriter.WritePart(zip, "xl/styles.xml", WriteStyles);
        for (int i = 0; i < _links.Count; i++)
        {
            var target = _links[i].Target;
            XlsxWriter.WritePart(zip, $"xl/externalLinks/externalLink{i + 1}.xml", w => WriteExternalLink(w, target.Sheet));
            XlsxWriter.WritePart(zip, $"xl/externalLinks/_rels/externalLink{i + 1}.xml.rels", w =>
            {
                w.WriteStartElement("Relationships", PackageRelationships);
                XlsxWriter.Relationship(w, "rId1", RelationshipBase + "externalLinkPath", target.Workbook, external: true);
                w.WriteEndElement();
            });
        }
    }

    // A series' source document becomes a link to the workbook it was exported to, one link a document, unless
    // series are not linked.
    private string? SheetFor(string document)
    {
        if (!_linkSeries)
        {
            return null;
        }

        for (int i = 0; i < _links.Count; i++)
        {
            if (string.Equals(_links[i].Document, document, StringComparison.OrdinalIgnoreCase))
            {
                return XlsxFormulaWriter.SheetPrefix(_links[i].Target.Sheet, i + 1);
            }
        }

        var target = _linkTarget(document);
        _links.Add((document, target));
        return XlsxFormulaWriter.SheetPrefix(target.Sheet, _links.Count);
    }

    private void WriteContentTypes(XmlWriter w)
    {
        w.WriteStartElement("Types", ContentTypes);
        Default("rels", "application/vnd.openxmlformats-package.relationships+xml");
        Default("xml", "application/xml");
        Override("/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
        Override("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
        _sheets.WriteContentTypes(Override);
        for (int i = 1; i <= _links.Count; i++)
        {
            Override($"/xl/externalLinks/externalLink{i}.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml");
        }

        w.WriteEndElement();

        void Default(string extension, string type)
        {
            w.WriteStartElement("Default", ContentTypes);
            w.WriteAttributeString("Extension", extension);
            w.WriteAttributeString("ContentType", type);
            w.WriteEndElement();
        }

        void Override(string part, string type)
        {
            w.WriteStartElement("Override", ContentTypes);
            w.WriteAttributeString("PartName", part);
            w.WriteAttributeString("ContentType", type);
            w.WriteEndElement();
        }
    }

    // rId1 the chart sheet, rId2 the styles, then the links.
    private void WriteWorkbookRelationships(XmlWriter w)
    {
        w.WriteStartElement("Relationships", PackageRelationships);
        XlsxWriter.Relationship(w, "rId1", XlsxChartSheets.RelationshipType, XlsxChartSheets.Target(0));
        XlsxWriter.Relationship(w, "rId2", RelationshipBase + "styles", "styles.xml");
        for (int i = 1; i <= _links.Count; i++)
        {
            XlsxWriter.Relationship(w, $"rId{2 + i}", RelationshipBase + "externalLink", $"externalLinks/externalLink{i}.xml");
        }

        w.WriteEndElement();
    }

    private void WriteWorkbook(XmlWriter w)
    {
        w.WriteStartElement("workbook", Main);
        w.WriteAttributeString("xmlns", "r", null, Relationships);

        // Chart files count dates from 1904, as Excel 1.x's sheets do.
        w.WriteStartElement("workbookPr", Main);
        w.WriteAttributeString("date1904", "1");
        w.WriteEndElement();
        w.WriteStartElement("bookViews", Main);
        w.WriteElementString("workbookView", Main, null);
        w.WriteEndElement();
        w.WriteStartElement("sheets", Main);
        w.WriteStartElement("sheet", Main);
        w.WriteAttributeString("name", _sheets.NameAt(0));
        w.WriteAttributeString("sheetId", "1");
        w.WriteAttributeString("id", Relationships, "rId1");
        w.WriteEndElement();
        w.WriteEndElement();
        if (_links.Count > 0)
        {
            w.WriteStartElement("externalReferences", Main);
            for (int i = 1; i <= _links.Count; i++)
            {
                w.WriteStartElement("externalReference", Main);
                w.WriteAttributeString("id", Relationships, $"rId{2 + i}");
                w.WriteEndElement();
            }

            w.WriteEndElement();
        }

        w.WriteEndElement();
    }

    // The styles a workbook must have: one font, the two fills every workbook starts with, one border and one cell
    // format.
    private static void WriteStyles(XmlWriter w)
    {
        w.WriteStartElement("styleSheet", Main);
        w.WriteStartElement("fonts", Main);
        w.WriteAttributeString("count", "1");
        w.WriteStartElement("font", Main);
        Value("sz", "10");
        Value("name", "Geneva");
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteStartElement("fills", Main);
        w.WriteAttributeString("count", "2");
        Fill("none");
        Fill("gray125");
        w.WriteEndElement();
        w.WriteStartElement("borders", Main);
        w.WriteAttributeString("count", "1");
        w.WriteStartElement("border", Main);
        foreach (string side in (ReadOnlySpan<string>)["left", "right", "top", "bottom", "diagonal"])
        {
            w.WriteElementString(side, Main, null);
        }

        w.WriteEndElement();
        w.WriteEndElement();
        foreach (string list in (ReadOnlySpan<string>)["cellStyleXfs", "cellXfs"])
        {
            w.WriteStartElement(list, Main);
            w.WriteAttributeString("count", "1");
            w.WriteStartElement("xf", Main);
            w.WriteAttributeString("numFmtId", "0");
            w.WriteAttributeString("fontId", "0");
            w.WriteAttributeString("fillId", "0");
            w.WriteAttributeString("borderId", "0");
            w.WriteEndElement();
            w.WriteEndElement();
        }

        w.WriteEndElement();

        void Value(string element, string value)
        {
            w.WriteStartElement(element, Main);
            w.WriteAttributeString("val", value);
            w.WriteEndElement();
        }

        void Fill(string pattern)
        {
            w.WriteStartElement("fill", Main);
            w.WriteStartElement("patternFill", Main);
            w.WriteAttributeString("patternType", pattern);
            w.WriteEndElement();
            w.WriteEndElement();
        }
    }

    private static void WriteExternalLink(XmlWriter w, string sheet)
    {
        w.WriteStartElement("externalLink", Main);
        w.WriteAttributeString("xmlns", "r", null, Relationships);
        w.WriteStartElement("externalBook", Main);
        w.WriteAttributeString("id", Relationships, "rId1");
        w.WriteStartElement("sheetNames", Main);
        w.WriteStartElement("sheetName", Main);
        w.WriteAttributeString("val", XlsxWriter.Escape(sheet));
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteEndElement();
    }
}
