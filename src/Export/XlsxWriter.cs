using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;

using MacExcelReader.Internal;

namespace MacExcelReader.Export;

// Writes a document as an Office Open XML workbook of one sheet (ECMA-376): an .xlsx file, or an .xlsm file for a
// macro sheet, which only a macro-enabled workbook can hold.
internal sealed class XlsxWriter
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string ExcelMain = "http://schemas.microsoft.com/office/excel/2006/main";
    private const string RelationshipBase = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    // The first number a workbook may give its own number formats.
    private const int FirstCustomFormat = 164;

    // Excel's palette places the Mac's eight colours from 8: black, white, red, green, blue, yellow, magenta, cyan.
    private const int FirstPaletteColour = 8;

    // A column's width in the format's units adds the cell padding, five pixels of a seven-pixel digit.
    private const double ColumnPadding = 182.0 / 256;

    private static readonly XmlWriterSettings s_settings = new()
    {
        Encoding = new UTF8Encoding(false),
        NewLineHandling = NewLineHandling.Entitize,
        CheckCharacters = true,
    };

    private readonly SheetModel _model;
    private readonly XlsxFormulaWriter _formulas;
    private readonly Dictionary<int, string> _names = [];
    private readonly Dictionary<int, int> _linkNumbers = [];
    private readonly List<ExportLink> _writtenLinks = [];
    private readonly Dictionary<string, int> _formatIds = new(StringComparer.Ordinal);
    private readonly List<string> _strings = [];
    private readonly Dictionary<string, int> _stringIndex = new(StringComparer.Ordinal);
    private readonly XlsxChartSheets? _chartSheets;
    private readonly string? _documentName;
    private readonly bool _linkChartSeries;
    private readonly Func<string, ExcelExportLink> _linkTarget;

    public XlsxWriter(ExcelDocument document, ExcelExportOptions? options)
    {
        string extension = document.Kind == ExcelDocumentKind.MacroSheet ? ".xlsm" : ".xlsx";
        _model = new SheetModel(document, options, extension);
        _documentName = options?.DocumentName;
        _linkChartSeries = options?.LinkChartSeries ?? true;
        _linkTarget = LinkTargetOf(options, extension);
        foreach (var link in _model.Links)
        {
            if (!link.IsSelf && !link.IsActiveSheet)
            {
                _writtenLinks.Add(link);
                _linkNumbers[link.Index] = _writtenLinks.Count;
            }
        }

        NameNames();
        _formulas = new XlsxFormulaWriter(_model, _names, _linkNumbers);
        if (options?.Charts is { Count: > 0 } charts)
        {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { _model.SheetName };
            _chartSheets = new XlsxChartSheets(charts, ChartSheetFor, _model.Issues, used);
        }
    }

    // Where a link to another document goes: LinkTarget's workbook and sheet, by default the document's name with the
    // format's extension, and its sheet cleaned as a sheet name must be.
    internal static Func<string, ExcelExportLink> LinkTargetOf(ExcelExportOptions? options, string extension)
    {
        var target = options?.LinkTarget ?? (name => new ExcelExportLink(SheetModel.LastPathPart(name) + extension, ExcelExportOptions.DefaultSheetName));
        return name =>
        {
            var link = target(name);
            return link with { Sheet = SheetModel.CleanSheetName(link.Sheet) };
        };
    }

    // The sheet a chart's series refers to: the workbook's own for the exported document, else the sheet of a linked
    // workbook, linked here if the document's formulas do not already link it, or none when series are not linked.
    private string? ChartSheetFor(string document)
    {
        if (_documentName is not null && string.Equals(SheetModel.LastPathPart(document), SheetModel.LastPathPart(_documentName), StringComparison.OrdinalIgnoreCase))
        {
            return XlsxFormulaWriter.SheetPrefix(_model.SheetName, 0);
        }

        if (!_linkChartSeries)
        {
            return null;
        }

        for (int i = 0; i < _writtenLinks.Count; i++)
        {
            if (string.Equals(_writtenLinks[i].DocumentName, document, StringComparison.OrdinalIgnoreCase))
            {
                return XlsxFormulaWriter.SheetPrefix(_writtenLinks[i].Target.Sheet, i + 1);
            }
        }

        var target = _linkTarget(document);
        _writtenLinks.Add(new ExportLink(0, document, target));
        return XlsxFormulaWriter.SheetPrefix(target.Sheet, _writtenLinks.Count);
    }

    public IReadOnlyList<ExcelExportIssue> Issues => _model.Issues;

    public void Write(Stream stream)
    {
        using var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true);
        // The sheet goes first: it fills the shared strings.
        string sheetPath = _model.IsMacroSheet ? "xl/macrosheets/sheet1.xml" : "xl/worksheets/sheet1.xml";
        WritePart(zip, sheetPath, WriteSheet);

        // The charts go next: they add links to the documents their series come from.
        _chartSheets?.WriteParts((path, write) => WritePart(zip, path, write));
        WritePart(zip, "[Content_Types].xml", WriteContentTypes);
        WritePart(zip, "_rels/.rels", w =>
        {
            w.WriteStartElement("Relationships", PackageRelationships);
            Relationship(w, "rId1", RelationshipBase + "officeDocument", "xl/workbook.xml");
            w.WriteEndElement();
        });
        WritePart(zip, "xl/workbook.xml", WriteWorkbook);
        WritePart(zip, "xl/_rels/workbook.xml.rels", WriteWorkbookRelationships);
        WritePart(zip, "xl/styles.xml", WriteStyles);
        WritePart(zip, "xl/sharedStrings.xml", WriteSharedStrings);
        for (int i = 0; i < _writtenLinks.Count; i++)
        {
            var link = _writtenLinks[i];
            WritePart(zip, $"xl/externalLinks/externalLink{i + 1}.xml", w => WriteExternalLink(w, link));
            WritePart(zip, $"xl/externalLinks/_rels/externalLink{i + 1}.xml.rels", w =>
            {
                w.WriteStartElement("Relationships", PackageRelationships);
                Relationship(w, "rId1", RelationshipBase + "externalLinkPath", link.Target.Workbook, external: true);
                w.WriteEndElement();
            });
        }
    }

    internal static void WritePart(ZipArchive zip, string path, Action<XmlWriter> write)
    {
        var entry = zip.CreateEntry(path, CompressionLevel.Optimal);
        using var stream = entry.Open();
        using var writer = XmlWriter.Create(stream, s_settings);
        writer.WriteStartDocument(standalone: true);
        write(writer);
        writer.WriteEndDocument();
    }

    internal static void Relationship(XmlWriter w, string id, string type, string target, bool external = false)
    {
        w.WriteStartElement("Relationship", PackageRelationships);
        w.WriteAttributeString("Id", id);
        w.WriteAttributeString("Type", type);
        w.WriteAttributeString("Target", external ? EscapeTarget(target) : target);
        if (external)
        {
            w.WriteAttributeString("TargetMode", "External");
        }

        w.WriteEndElement();
    }

    // Whether a window's cell is on Excel 1.x's sheet. A damaged file's window can name one past it, which is left out.
    private static bool OnSheet(int row, int column)
        => row is >= 0 and < ExcelCellGrid.MaxRows && column is >= 0 and < ExcelCellGrid.MaxColumns;

    // An external workbook's path with the characters a URI and XML cannot hold, the control characters a damaged
    // file can put in a document name, written as %XX.
    private static string EscapeTarget(string target)
    {
        if (!target.AsSpan().ContainsAnyInRange('\0', '\x1F') && !target.Contains('\x7F'))
        {
            return target;
        }

        var result = new StringBuilder(target.Length + 8);
        foreach (char c in target)
        {
            if (c < 0x20 || c == 0x7F)
            {
                result.Append('%').Append(((int)c).ToString("X2", CultureInfo.InvariantCulture));
            }
            else
            {
                result.Append(c);
            }
        }

        return result.ToString();
    }

    // Gives each name the text formulas use for it: a built-in name its _xlnm. form, and a name the larger grid would
    // read as a cell (TAX1) an underscore before it, as Excel does when it opens an older workbook.
    private void NameNames()
    {
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var name in _model.Names)
        {
            if (name.BuiltIn != BuiltInName.None)
            {
                _names[name.Index] = "_xlnm." + name.Name;
                continue;
            }

            string text = name.Name;
            if (text.AsSpan().ContainsAnyInRange('\0', '\x1F'))
            {
                // A control character, which only a damaged file puts in a name, cannot be written in XML.
                text = string.Create(text.Length, text, static (span, name) =>
                {
                    for (int i = 0; i < span.Length; i++)
                    {
                        span[i] = name[i] < 0x20 ? '_' : name[i];
                    }
                });
                while (used.Contains(text))
                {
                    text = "_" + text;
                }

                _model.Issues.Add(new ExcelExportIssue(ExcelExportIssueKind.NameRenamed, null, name.Name));
            }
            else if (XlsxFormulaWriter.IsCellLike(text))
            {
                text = "_" + text;
                while (used.Contains(text))
                {
                    text = "_" + text;
                }

                _model.Issues.Add(new ExcelExportIssue(ExcelExportIssueKind.NameRenamed, null, name.Name));
            }

            used.Add(text);
            _names[name.Index] = text;
        }
    }

    private void WriteContentTypes(XmlWriter w)
    {
        w.WriteStartElement("Types", ContentTypes);
        Default(w, "rels", "application/vnd.openxmlformats-package.relationships+xml");
        Default(w, "xml", "application/xml");
        Override(w, "/xl/workbook.xml", _model.IsMacroSheet
            ? "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
            : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
        Override(w, _model.IsMacroSheet ? "/xl/macrosheets/sheet1.xml" : "/xl/worksheets/sheet1.xml", _model.IsMacroSheet
            ? "application/vnd.ms-excel.macrosheet+xml"
            : "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
        Override(w, "/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
        Override(w, "/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
        for (int i = 1; i <= _writtenLinks.Count; i++)
        {
            Override(w, $"/xl/externalLinks/externalLink{i}.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml");
        }

        _chartSheets?.WriteContentTypes((part, type) => Override(w, part, type));
        w.WriteEndElement();

        static void Default(XmlWriter w, string extension, string type)
        {
            w.WriteStartElement("Default", ContentTypes);
            w.WriteAttributeString("Extension", extension);
            w.WriteAttributeString("ContentType", type);
            w.WriteEndElement();
        }

        static void Override(XmlWriter w, string part, string type)
        {
            w.WriteStartElement("Override", ContentTypes);
            w.WriteAttributeString("PartName", part);
            w.WriteAttributeString("ContentType", type);
            w.WriteEndElement();
        }
    }

    private void WriteWorkbookRelationships(XmlWriter w)
    {
        w.WriteStartElement("Relationships", PackageRelationships);
        Relationship(w, "rId1", _model.IsMacroSheet ? "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet" : RelationshipBase + "worksheet",
            _model.IsMacroSheet ? "macrosheets/sheet1.xml" : "worksheets/sheet1.xml");
        Relationship(w, "rId2", RelationshipBase + "styles", "styles.xml");
        Relationship(w, "rId3", RelationshipBase + "sharedStrings", "sharedStrings.xml");
        for (int i = 1; i <= _writtenLinks.Count; i++)
        {
            Relationship(w, $"rId{3 + i}", RelationshipBase + "externalLink", $"externalLinks/externalLink{i}.xml");
        }

        for (int i = 0; i < (_chartSheets?.Count ?? 0); i++)
        {
            Relationship(w, $"rId{4 + _writtenLinks.Count + i}", XlsxChartSheets.RelationshipType, XlsxChartSheets.Target(i));
        }

        w.WriteEndElement();
    }

    private void WriteWorkbook(XmlWriter w)
    {
        var state = _model.Document.State;
        w.WriteStartElement("workbook", Main);
        w.WriteAttributeString("xmlns", "r", null, Relationships);

        // Excel 1.x counts dates from 1904 (spec §9).
        w.WriteStartElement("workbookPr", Main);
        w.WriteAttributeString("date1904", "1");
        w.WriteEndElement();

        w.WriteStartElement("bookViews", Main);
        w.WriteStartElement("workbookView", Main);
        w.WriteEndElement();
        w.WriteEndElement();

        w.WriteStartElement("sheets", Main);
        w.WriteStartElement("sheet", Main);
        w.WriteAttributeString("name", _model.SheetName);
        w.WriteAttributeString("sheetId", "1");
        w.WriteAttributeString("id", Relationships, "rId1");
        w.WriteEndElement();
        for (int i = 0; i < (_chartSheets?.Count ?? 0); i++)
        {
            w.WriteStartElement("sheet", Main);
            w.WriteAttributeString("name", _chartSheets!.NameAt(i));
            w.WriteAttributeString("sheetId", (2 + i).ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("id", Relationships, $"rId{4 + _writtenLinks.Count + i}");
            w.WriteEndElement();
        }

        w.WriteEndElement();

        if (_writtenLinks.Count > 0)
        {
            w.WriteStartElement("externalReferences", Main);
            for (int i = 1; i <= _writtenLinks.Count; i++)
            {
                w.WriteStartElement("externalReference", Main);
                w.WriteAttributeString("id", Relationships, $"rId{3 + i}");
                w.WriteEndElement();
            }

            w.WriteEndElement();
        }

        WriteDefinedNames(w);

        w.WriteStartElement("calcPr", Main);
        w.WriteAttributeString("calcId", "0");
        string? mode = state.CalculationMode switch
        {
            ExcelCalculationMode.Manual => "manual",
            ExcelCalculationMode.AutomaticExceptTables => "autoNoTable",
            _ => null,
        };
        if (mode is not null)
        {
            w.WriteAttributeString("calcMode", mode);
        }

        if (state.ReferenceStyle == ExcelReferenceStyle.R1C1)
        {
            w.WriteAttributeString("refMode", "R1C1");
        }

        if (state.Iteration)
        {
            w.WriteAttributeString("iterate", "1");
        }

        w.WriteAttributeString("iterateCount", state.MaxIterations.ToString(CultureInfo.InvariantCulture));
        w.WriteAttributeString("iterateDelta", state.MaxChange.ToString("R", CultureInfo.InvariantCulture));
        if (!state.FullPrecision)
        {
            w.WriteAttributeString("fullPrecision", "0");
        }

        w.WriteEndElement();
        w.WriteEndElement();
    }

    private void WriteDefinedNames(XmlWriter w)
    {
        bool started = false;
        foreach (var name in _model.Names)
        {
            // A name with no definition is one a formula used before it was defined; the format has no way to keep it.
            if (name.Definition is null)
            {
                continue;
            }

            if (!_formulas.TryWriteDefinition(name.Definition, out string text))
            {
                _model.Issues.Add(new ExcelExportIssue(ExcelExportIssueKind.NameLeftOut, null, name.Source.Name));
                continue;
            }

            if (!started)
            {
                w.WriteStartElement("definedNames", Main);
                started = true;
            }

            w.WriteStartElement("definedName", Main);
            w.WriteAttributeString("name", _names[name.Index]);
            if (name.BuiltIn != BuiltInName.None)
            {
                w.WriteAttributeString("localSheetId", "0");
            }

            var source = name.Source;
            if ((source.Flags & ExcelNameFlags.Macro) != 0)
            {
                if (source.MacroKind == ExcelMacroKind.Function)
                {
                    w.WriteAttributeString("function", "1");
                }

                w.WriteAttributeString("xlm", "1");
                // Later Excels take a letter, with Ctrl in place of Option-Command.
                if (source.ShortcutKey is { } key && char.IsAsciiLetter(key))
                {
                    w.WriteAttributeString("shortcutKey", key.ToString());
                }
            }

            w.WriteString(Escape(text));
            w.WriteEndElement();
        }

        if (started)
        {
            w.WriteEndElement();
        }
    }

    private void WriteSheet(XmlWriter w)
    {
        var document = _model.Document;
        if (_model.IsMacroSheet)
        {
            w.WriteStartElement("xm", "macrosheet", ExcelMain);
            w.WriteAttributeString("xmlns", Main);
        }
        else
        {
            w.WriteStartElement("worksheet", Main);
        }

        w.WriteAttributeString("xmlns", "r", null, Relationships);

        if (_model.Cells.Count > 0)
        {
            int lastRow = 0, lastColumn = 0;
            foreach (var cell in _model.Cells)
            {
                lastRow = Math.Max(lastRow, cell.Row);
                lastColumn = Math.Max(lastColumn, cell.Column);
            }

            w.WriteStartElement("dimension", Main);
            w.WriteAttributeString("ref", "A1:" + CellName(lastRow, lastColumn));
            w.WriteEndElement();
        }

        WriteSheetView(w);

        w.WriteStartElement("sheetFormatPr", Main);
        w.WriteAttributeString("defaultColWidth", Width(_model.ColumnCharacters(ExcelCellGrid.MaxColumns - 1)));
        w.WriteAttributeString("defaultRowHeight", (document.State.CachedRowHeight is > 0 and var height ? height : 16).ToString(CultureInfo.InvariantCulture));
        w.WriteEndElement();

        WriteColumns(w);
        WriteCells(w);

        if (document.State.IsProtected)
        {
            w.WriteStartElement("sheetProtection", Main);
            // Excel 1.x hashes a password as Excel's later formats do (spec §6.2).
            if (document.State.PasswordHash != 0)
            {
                w.WriteAttributeString("password", document.State.PasswordHash.ToString("X4", CultureInfo.InvariantCulture));
            }

            w.WriteAttributeString("sheet", "1");
            w.WriteAttributeString("objects", "1");
            w.WriteAttributeString("scenarios", "1");
            w.WriteEndElement();
        }

        WritePrintSetup(w);
        w.WriteEndElement();
    }

    private void WriteSheetView(XmlWriter w)
    {
        w.WriteStartElement("sheetViews", Main);
        w.WriteStartElement("sheetView", Main);
        if (_model.Document.Windows is [var window, ..])
        {
            if (window.DisplayFormulas)
            {
                w.WriteAttributeString("showFormulas", "1");
            }

            if (!window.DisplayGridlines)
            {
                w.WriteAttributeString("showGridLines", "0");
            }

            if (!window.DisplayHeadings)
            {
                w.WriteAttributeString("showRowColHeaders", "0");
            }

            w.WriteAttributeString("tabSelected", "1");
            if ((window.TopRow != 0 || window.LeftColumn != 0) && OnSheet(window.TopRow, window.LeftColumn))
            {
                w.WriteAttributeString("topLeftCell", CellName(window.TopRow, window.LeftColumn));
            }

            if (window.GridlineColor is { } colour)
            {
                w.WriteAttributeString("defaultGridColor", "0");
                w.WriteAttributeString("colorId", (FirstPaletteColour + (int)colour).ToString(CultureInfo.InvariantCulture));
            }

            w.WriteAttributeString("workbookViewId", "0");
            string? pane = null;
            if (window.PanesFrozen && window.FrozenRow is { } frozenRow && window.FrozenColumn is { } frozenColumn
                && OnSheet(frozenRow, frozenColumn))
            {
                int rows = Math.Max(0, frozenRow - window.TopRow), columns = Math.Max(0, frozenColumn - window.LeftColumn);
                if (rows > 0 || columns > 0)
                {
                    pane = rows > 0 && columns > 0 ? "bottomRight" : rows > 0 ? "bottomLeft" : "topRight";
                    w.WriteStartElement("pane", Main);
                    if (columns > 0)
                    {
                        w.WriteAttributeString("xSplit", columns.ToString(CultureInfo.InvariantCulture));
                    }

                    if (rows > 0)
                    {
                        w.WriteAttributeString("ySplit", rows.ToString(CultureInfo.InvariantCulture));
                    }

                    w.WriteAttributeString("topLeftCell", CellName(frozenRow, frozenColumn));
                    w.WriteAttributeString("activePane", pane);
                    w.WriteAttributeString("state", "frozen");
                    w.WriteEndElement();
                }
            }

            w.WriteStartElement("selection", Main);
            if (pane is not null)
            {
                w.WriteAttributeString("pane", pane);
            }

            if (OnSheet(window.ActiveRow, window.ActiveColumn))
            {
                w.WriteAttributeString("activeCell", CellName(window.ActiveRow, window.ActiveColumn));
            }

            if (window.Selection.Count > 0 && window.Selection.All(range => OnSheet(range.LastRow, range.LastColumn)))
            {
                var sqref = new StringBuilder();
                foreach (var range in window.Selection)
                {
                    if (sqref.Length > 0)
                    {
                        sqref.Append(' ');
                    }

                    sqref.Append(RangeName(range));
                }

                w.WriteAttributeString("sqref", sqref.ToString());
            }

            w.WriteEndElement();
        }
        else
        {
            w.WriteAttributeString("tabSelected", "1");
            w.WriteAttributeString("workbookViewId", "0");
        }

        w.WriteEndElement();
        w.WriteEndElement();
    }

    // Runs of columns with the same width, from the first to the last column the sheet's table holds.
    private void WriteColumns(XmlWriter w)
    {
        int count = Math.Min(Math.Max(_model.Document.Cells.ColumnCount, _model.Document.State.TableColumnCount), ExcelCellGrid.MaxColumns);
        if (count == 0)
        {
            return;
        }

        var state = _model.Document.State;
        ushort standard = state.GetColumnWidth(ExcelCellGrid.MaxColumns - 1);
        w.WriteStartElement("cols", Main);
        int start = 0;
        while (start < count)
        {
            ushort pixels = state.GetColumnWidth(start);
            int end = start;
            while (end + 1 < count && state.GetColumnWidth(end + 1) == pixels)
            {
                end++;
            }

            if (pixels != standard)
            {
                w.WriteStartElement("col", Main);
                w.WriteAttributeString("min", (start + 1).ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("max", (end + 1).ToString(CultureInfo.InvariantCulture));
                if (pixels == 0)
                {
                    w.WriteAttributeString("width", "0");
                    w.WriteAttributeString("hidden", "1");
                }
                else
                {
                    w.WriteAttributeString("width", Width(_model.ColumnCharacters(start)));
                }

                w.WriteAttributeString("customWidth", "1");
                w.WriteEndElement();
            }

            start = end + 1;
        }

        w.WriteEndElement();
    }

    private static string Width(double characters) => Math.Round(characters + ColumnPadding, 4).ToString("R", CultureInfo.InvariantCulture);

    private void WriteCells(XmlWriter w)
    {
        w.WriteStartElement("sheetData", Main);
        int row = -1;
        foreach (var cell in _model.Cells)
        {
            if (cell.Row != row)
            {
                if (row >= 0)
                {
                    w.WriteEndElement();
                }

                row = cell.Row;
                w.WriteStartElement("row", Main);
                w.WriteAttributeString("r", (row + 1).ToString(CultureInfo.InvariantCulture));
            }

            WriteCell(w, cell);
        }

        if (row >= 0)
        {
            w.WriteEndElement();
        }

        w.WriteEndElement();
    }

    private void WriteCell(XmlWriter w, ExportCell cell)
    {
        w.WriteStartElement("c", Main);
        w.WriteAttributeString("r", CellName(cell.Row, cell.Column));
        if (cell.Style != 0)
        {
            w.WriteAttributeString("s", cell.Style.ToString(CultureInfo.InvariantCulture));
        }

        if (cell.Kind == ExportCellKind.Blank)
        {
            w.WriteEndElement();
            return;
        }

        string? formula = null;
        string? arrayRange = null;
        ExportCell? table = null;
        if (cell.Kind == ExportCellKind.Formula)
        {
            if (cell.TableRange is not null)
            {
                if (cell.RowInput is null && cell.ColumnInput is null)
                {
                    _model.Issues.Add(new ExcelExportIssue(ExcelExportIssueKind.TableWrittenAsValues, new ExcelCellAddress(cell.Row, cell.Column), null));
                }
                else
                {
                    table = cell;
                }
            }
            else if (cell.Formula is not null && _formulas.TryWrite(cell.Formula, out string text))
            {
                formula = text;
                arrayRange = cell.ArrayRange is { } range ? RangeName(range) : null;
            }
            else
            {
                _model.Issues.Add(new ExcelExportIssue(ExcelExportIssueKind.FormulaWrittenAsValue, new ExcelCellAddress(cell.Row, cell.Column), null));
            }
        }

        bool isFormula = formula is not null || table is not null;
        var value = cell.Value;
        switch (value.Kind)
        {
            case ExcelValueKind.Text:
                if (isFormula)
                {
                    w.WriteAttributeString("t", "str");
                }
                else
                {
                    w.WriteAttributeString("t", "s");
                }

                break;
            case ExcelValueKind.Boolean:
                w.WriteAttributeString("t", "b");
                break;
            case ExcelValueKind.Error:
                w.WriteAttributeString("t", "e");
                break;
        }

        if (formula is not null)
        {
            w.WriteStartElement("f", Main);
            if (arrayRange is not null)
            {
                w.WriteAttributeString("t", "array");
                w.WriteAttributeString("ref", arrayRange);
            }

            w.WriteString(Escape(formula));
            w.WriteEndElement();
        }
        else if (table is not null)
        {
            WriteTableFormula(w, table);
        }

        switch (value.Kind)
        {
            case ExcelValueKind.Number:
                w.WriteElementString("v", Main, value.Number.ToString("R", CultureInfo.InvariantCulture));
                break;
            case ExcelValueKind.Text:
                w.WriteElementString("v", Main, isFormula ? Escape(value.Text) : SharedString(value.Text).ToString(CultureInfo.InvariantCulture));
                break;
            case ExcelValueKind.Boolean:
                w.WriteElementString("v", Main, value.Boolean ? "1" : "0");
                break;
            case ExcelValueKind.Error:
                w.WriteElementString("v", Main, XlsxFormulaWriter.ErrorText(value.Error));
                break;
        }

        w.WriteEndElement();
    }

    // A table's formula: its results' range, and its input cells. With two inputs the first is the row input; with
    // one, dtr says whether it is a row input. A deleted input is flagged with del1 or del2 and has no cell.
    private static void WriteTableFormula(XmlWriter w, ExportCell table)
    {
        w.WriteStartElement("f", Main);
        w.WriteAttributeString("t", "dataTable");
        w.WriteAttributeString("ref", RangeName(table.TableRange!.Value));
        if (table.RowInput is { } rowInput && table.ColumnInput is { } columnInput)
        {
            w.WriteAttributeString("dt2D", "1");
            w.WriteAttributeString("dtr", "1");
            WriteInput(w, "r1", "del1", rowInput, table.RowInputDeleted);
            WriteInput(w, "r2", "del2", columnInput, table.ColumnInputDeleted);
        }
        else
        {
            bool row = table.RowInput is not null;
            w.WriteAttributeString("dtr", row ? "1" : "0");
            WriteInput(w, "r1", "del1", (table.RowInput ?? table.ColumnInput)!.Value, row ? table.RowInputDeleted : table.ColumnInputDeleted);
        }

        w.WriteEndElement();

        static void WriteInput(XmlWriter w, string cell, string deletedFlag, ExcelCellAddress input, bool deleted)
        {
            if (deleted)
            {
                w.WriteAttributeString(deletedFlag, "1");
            }
            else
            {
                w.WriteAttributeString(cell, CellName(input.Row, input.Column));
            }
        }
    }

    private int SharedString(string text)
    {
        if (!_stringIndex.TryGetValue(text, out int index))
        {
            index = _strings.Count;
            _strings.Add(text);
            _stringIndex[text] = index;
        }

        return index;
    }

    private void WriteSharedStrings(XmlWriter w)
    {
        w.WriteStartElement("sst", Main);
        w.WriteAttributeString("count", _strings.Count.ToString(CultureInfo.InvariantCulture));
        w.WriteAttributeString("uniqueCount", _strings.Count.ToString(CultureInfo.InvariantCulture));
        foreach (string text in _strings)
        {
            w.WriteStartElement("si", Main);
            w.WriteStartElement("t", Main);
            if (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1])))
            {
                w.WriteAttributeString("xml", "space", null, "preserve");
            }

            w.WriteString(Escape(text));
            w.WriteEndElement();
            w.WriteEndElement();
        }

        w.WriteEndElement();
    }

    private void WriteStyles(XmlWriter w)
    {
        w.WriteStartElement("styleSheet", Main);

        // Number formats: General is built in; every other one the document uses is written as its text.
        var formatIds = new int[_model.Styles.Count];
        var formats = new List<(int Id, string Code)>();
        for (int i = 0; i < _model.Styles.Count; i++)
        {
            int index = _model.Styles[i].NumberFormat;
            if (index == 0)
            {
                continue;
            }

            string code = _model.NumberFormatText(index);
            if (!_formatIds.TryGetValue(code, out int id))
            {
                id = FirstCustomFormat + formats.Count;
                formats.Add((id, code));
                _formatIds[code] = id;
            }

            formatIds[i] = id;
        }

        if (formats.Count > 0)
        {
            w.WriteStartElement("numFmts", Main);
            w.WriteAttributeString("count", formats.Count.ToString(CultureInfo.InvariantCulture));
            foreach (var (id, code) in formats)
            {
                w.WriteStartElement("numFmt", Main);
                w.WriteAttributeString("numFmtId", id.ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("formatCode", Escape(code));
                w.WriteEndElement();
            }

            w.WriteEndElement();
        }

        // The sheet's one font, plain, bold, italic and bold italic, as a cell's bold and italic bits pick it.
        w.WriteStartElement("fonts", Main);
        w.WriteAttributeString("count", "4");
        for (int font = 0; font < 4; font++)
        {
            w.WriteStartElement("font", Main);
            if ((font & 1) != 0)
            {
                w.WriteStartElement("b", Main);
                w.WriteEndElement();
            }

            if ((font & 2) != 0)
            {
                w.WriteStartElement("i", Main);
                w.WriteEndElement();
            }

            w.WriteStartElement("sz", Main);
            w.WriteAttributeString("val", _model.FontSize.ToString(CultureInfo.InvariantCulture));
            w.WriteEndElement();
            w.WriteStartElement("name", Main);
            w.WriteAttributeString("val", _model.FontName);
            w.WriteEndElement();
            w.WriteEndElement();
        }

        w.WriteEndElement();

        w.WriteStartElement("fills", Main);
        w.WriteAttributeString("count", "2");
        foreach (string pattern in (ReadOnlySpan<string>)["none", "gray125"])
        {
            w.WriteStartElement("fill", Main);
            w.WriteStartElement("patternFill", Main);
            w.WriteAttributeString("patternType", pattern);
            w.WriteEndElement();
            w.WriteEndElement();
        }

        w.WriteEndElement();

        // Borders: one for each combination of the four thin lines, numbered by the cell's border bits.
        w.WriteStartElement("borders", Main);
        w.WriteAttributeString("count", "16");
        for (int border = 0; border < 16; border++)
        {
            w.WriteStartElement("border", Main);
            foreach (var (side, bit) in (ReadOnlySpan<(string, int)>)[("left", 1), ("right", 2), ("top", 4), ("bottom", 8)])
            {
                w.WriteStartElement(side, Main);
                if ((border & bit) != 0)
                {
                    w.WriteAttributeString("style", "thin");
                }

                w.WriteEndElement();
            }

            w.WriteStartElement("diagonal", Main);
            w.WriteEndElement();
            w.WriteEndElement();
        }

        w.WriteEndElement();

        w.WriteStartElement("cellStyleXfs", Main);
        w.WriteAttributeString("count", "1");
        w.WriteStartElement("xf", Main);
        w.WriteAttributeString("numFmtId", "0");
        w.WriteAttributeString("fontId", "0");
        w.WriteAttributeString("fillId", "0");
        w.WriteAttributeString("borderId", "0");
        w.WriteEndElement();
        w.WriteEndElement();

        w.WriteStartElement("cellXfs", Main);
        w.WriteAttributeString("count", _model.Styles.Count.ToString(CultureInfo.InvariantCulture));
        for (int i = 0; i < _model.Styles.Count; i++)
        {
            var style = _model.Styles[i];
            w.WriteStartElement("xf", Main);
            w.WriteAttributeString("numFmtId", formatIds[i].ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("fontId", style.Font.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("fillId", "0");
            w.WriteAttributeString("borderId", BorderIndex(style).ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("xfId", "0");
            if (formatIds[i] != 0)
            {
                w.WriteAttributeString("applyNumberFormat", "1");
            }

            if (style.Font != 0)
            {
                w.WriteAttributeString("applyFont", "1");
            }

            if (style.HasBorder)
            {
                w.WriteAttributeString("applyBorder", "1");
            }

            if (style.Alignment != ExcelAlignment.General)
            {
                w.WriteAttributeString("applyAlignment", "1");
            }

            if (!style.Locked || style.Hidden)
            {
                w.WriteAttributeString("applyProtection", "1");
            }

            if (style.Alignment != ExcelAlignment.General)
            {
                w.WriteStartElement("alignment", Main);
                w.WriteAttributeString("horizontal", style.Alignment switch
                {
                    ExcelAlignment.Left => "left",
                    ExcelAlignment.Center => "center",
                    ExcelAlignment.Right => "right",
                    ExcelAlignment.Fill => "fill",
                    _ => "general",
                });
                w.WriteEndElement();
            }

            if (!style.Locked || style.Hidden)
            {
                w.WriteStartElement("protection", Main);
                if (!style.Locked)
                {
                    w.WriteAttributeString("locked", "0");
                }

                if (style.Hidden)
                {
                    w.WriteAttributeString("hidden", "1");
                }

                w.WriteEndElement();
            }

            w.WriteEndElement();
        }

        w.WriteEndElement();

        w.WriteStartElement("cellStyles", Main);
        w.WriteAttributeString("count", "1");
        w.WriteStartElement("cellStyle", Main);
        w.WriteAttributeString("name", "Normal");
        w.WriteAttributeString("xfId", "0");
        w.WriteAttributeString("builtinId", "0");
        w.WriteEndElement();
        w.WriteEndElement();

        w.WriteEndElement();
    }

    internal static int BorderIndex(CellStyle style) =>
        (style.LeftBorder ? 1 : 0) | (style.RightBorder ? 2 : 0) | (style.TopBorder ? 4 : 0) | (style.BottomBorder ? 8 : 0);

    private void WritePrintSetup(XmlWriter w)
    {
        var document = _model.Document;
        var setup = document.PrintSetup ?? ExcelPrintSetup.CreateDefault();
        if (setup.PrintHeadings || setup.PrintGridlines)
        {
            w.WriteStartElement("printOptions", Main);
            if (setup.PrintHeadings)
            {
                w.WriteAttributeString("headings", "1");
            }

            if (setup.PrintGridlines)
            {
                w.WriteAttributeString("gridLines", "1");
            }

            w.WriteEndElement();
        }

        w.WriteStartElement("pageMargins", Main);
        w.WriteAttributeString("left", setup.LeftMargin.ToString("R", CultureInfo.InvariantCulture));
        w.WriteAttributeString("right", setup.RightMargin.ToString("R", CultureInfo.InvariantCulture));
        w.WriteAttributeString("top", setup.TopMargin.ToString("R", CultureInfo.InvariantCulture));
        w.WriteAttributeString("bottom", setup.BottomMargin.ToString("R", CultureInfo.InvariantCulture));
        w.WriteAttributeString("header", "0.5");
        w.WriteAttributeString("footer", "0.5");
        w.WriteEndElement();

        string header = HeaderFooter.Convert(setup.Header), footer = HeaderFooter.Convert(setup.Footer);
        if (header.Length > 0 || footer.Length > 0)
        {
            w.WriteStartElement("headerFooter", Main);
            if (header.Length > 0)
            {
                w.WriteElementString("oddHeader", Main, Escape(header));
            }

            if (footer.Length > 0)
            {
                w.WriteElementString("oddFooter", Main, Escape(footer));
            }

            w.WriteEndElement();
        }

        // Excel 1.x stores the row or column before each break; these formats the one after it.
        WriteBreaks(w, "rowBreaks", document.RowPageBreaks.Select(b => (int)b), XlsxFormulaWriter.Columns - 1);
        WriteBreaks(w, "colBreaks", document.ColumnPageBreaks.Select(b => (int)b), XlsxFormulaWriter.Rows - 1);
    }

    private static void WriteBreaks(XmlWriter w, string element, IEnumerable<int> breaks, int max)
    {
        var list = breaks.ToList();
        if (list.Count == 0)
        {
            return;
        }

        w.WriteStartElement(element, Main);
        w.WriteAttributeString("count", list.Count.ToString(CultureInfo.InvariantCulture));
        w.WriteAttributeString("manualBreakCount", list.Count.ToString(CultureInfo.InvariantCulture));
        foreach (int before in list)
        {
            w.WriteStartElement("brk", Main);
            w.WriteAttributeString("id", (before + 1).ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("max", max.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("man", "1");
            w.WriteEndElement();
        }

        w.WriteEndElement();
    }

    private void WriteExternalLink(XmlWriter w, ExportLink link)
    {
        w.WriteStartElement("externalLink", Main);
        w.WriteAttributeString("xmlns", "r", null, Relationships);
        w.WriteStartElement("externalBook", Main);
        w.WriteAttributeString("id", Relationships, "rId1");
        w.WriteStartElement("sheetNames", Main);
        w.WriteStartElement("sheetName", Main);
        w.WriteAttributeString("val", Escape(link.Target.Sheet));
        w.WriteEndElement();
        w.WriteEndElement();
        var names = link.Index >= 1 ? _model.Document.ExternalDocuments[link.Index - 1].Names : [];
        if (names.Count > 0)
        {
            w.WriteStartElement("definedNames", Main);
            foreach (string name in names)
            {
                w.WriteStartElement("definedName", Main);
                w.WriteAttributeString("name", Escape(name));
                w.WriteEndElement();
            }

            w.WriteEndElement();
        }

        w.WriteEndElement();
        w.WriteEndElement();
    }

    private static string CellName(int row, int column)
    {
        var text = new StringBuilder(8);
        XlsxFormulaWriter.AppendColumnName(text, column);
        text.Append(row + 1);
        return text.ToString();
    }

    private static string RangeName(ExcelRange range) =>
        range.FirstRow == range.LastRow && range.FirstColumn == range.LastColumn
            ? CellName(range.FirstRow, range.FirstColumn)
            : CellName(range.FirstRow, range.FirstColumn) + ":" + CellName(range.LastRow, range.LastColumn);

    // Text the format's XML cannot hold as it is: control characters other than tab, line feed and carriage return
    // become _xHHHH_, and so does the underscore of text that already looks like such an escape.
    internal static string Escape(string text)
    {
        int i = 0;
        while (i < text.Length && !NeedsEscape(text, i))
        {
            i++;
        }

        if (i == text.Length)
        {
            return text;
        }

        var result = new StringBuilder(text.Length + 16);
        result.Append(text, 0, i);
        for (; i < text.Length; i++)
        {
            if (NeedsEscape(text, i))
            {
                result.Append("_x").Append(((int)text[i]).ToString("X4", CultureInfo.InvariantCulture)).Append('_');
            }
            else
            {
                result.Append(text[i]);
            }
        }

        return result.ToString();
    }

    private static bool NeedsEscape(string text, int i)
    {
        char c = text[i];
        if (c < 0x20)
        {
            return c is not ('\t' or '\n' or '\r');
        }

        if (c is '￾' or '￿' || char.IsSurrogate(c) && !char.IsSurrogatePair(text, i > 0 && char.IsLowSurrogate(c) ? i - 1 : i))
        {
            return true;
        }

        // _x0041_ would read back as A.
        return c == '_' && i + 6 < text.Length && text[i + 1] == 'x' && text[i + 6] == '_'
            && char.IsAsciiHexDigit(text[i + 2]) && char.IsAsciiHexDigit(text[i + 3]) && char.IsAsciiHexDigit(text[i + 4]) && char.IsAsciiHexDigit(text[i + 5]);
    }
}

// Excel 1.x's header and footer codes (&L, &C, &R, &P, &D, &T, &F, &B, &I and &&) are the ones Excel kept, but
// Excel 1.x reads them in either case and centres text before any section code, where the later formats need the
// code. So a converted header is centred and has its codes in capitals.
internal static class HeaderFooter
{
    public static string Convert(string? text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return "";
        }

        var result = new StringBuilder(text.Length + 2);
        if (!(text.Length >= 2 && text[0] == '&' && char.ToUpperInvariant(text[1]) is 'L' or 'C' or 'R'))
        {
            result.Append("&C");
        }

        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            result.Append(c);
            if (c == '&' && i + 1 < text.Length)
            {
                char code = text[++i];
                result.Append(char.ToUpperInvariant(code) is 'L' or 'C' or 'R' or 'P' or 'D' or 'T' or 'F' or 'B' or 'I' ? char.ToUpperInvariant(code) : code);
            }
        }

        return result.ToString();
    }
}
