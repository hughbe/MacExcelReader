using System.Buffers.Binary;

using MacExcelReader.Charts;
using MacExcelReader.Internal;

using static MacExcelReader.Export.Biff8Bytes;

namespace MacExcelReader.Export;

// Writes a document as an Excel 97–2003 workbook of one sheet and any chart sheets: a BIFF8 "Workbook" stream
// ([MS-XLS]) in a compound file. The workbook globals hold the fonts, formats, styles, the sheets' places, the links
// and the names; the sheet substream holds the settings, column widths, cells, window and Page Setup, and each chart
// sheet substream a chart (Biff8ChartWriter).
internal sealed class Biff8Writer : IBiff8ChartWorkbook
{
    // Record numbers ([MS-XLS] 2.3).
    private const ushort Bof = 0x0809, Eof = 0x000A, InterfaceHdr = 0x00E1, Mms = 0x00C1, InterfaceEnd = 0x00E2,
        CodePage = 0x0042, Dsf = 0x0161, WindowProtect = 0x0019, Protect = 0x0012, Password = 0x0013,
        Window1 = 0x003D, Backup = 0x0040, HideObj = 0x008D, Date1904 = 0x0022, Precision = 0x000E,
        BookBool = 0x00DA, Font = 0x0031, Format = 0x041E, Xf = 0x00E0, Style = 0x0293, BoundSheet = 0x0085,
        Country = 0x008C, SupBook = 0x01AE, ExternName = 0x0023, ExternSheet = 0x0017, Name = 0x0018,
        Sst = 0x00FC, ExtSst = 0x00FF, Continue = 0x003C,
        CalcMode = 0x000D, CalcCount = 0x000C, RefMode = 0x000F, Iteration = 0x0011, Delta = 0x0010,
        SaveRecalc = 0x005F, PrintHeaders = 0x002A, PrintGridlines = 0x002B, GridSet = 0x0082, Guts = 0x0080,
        DefaultRowHeight = 0x0225, WsBool = 0x0081, HorizontalPageBreaks = 0x001B, VerticalPageBreaks = 0x001A,
        Header = 0x0014, Footer = 0x0015, HCenter = 0x0083, VCenter = 0x0084, LeftMargin = 0x0026,
        RightMargin = 0x0027, TopMargin = 0x0028, BottomMargin = 0x0029, DefColWidth = 0x0055, ColInfo = 0x007D,
        Dimensions = 0x0200, Row = 0x0208, Blank = 0x0201, Number = 0x0203, LabelSst = 0x00FD, BoolErr = 0x0205,
        Formula = 0x0006, StringRecord = 0x0207, ArrayRecord = 0x0221, Table = 0x0236, Window2 = 0x023E,
        Pane = 0x0041, Selection = 0x001D;

    private const ushort Biff8 = 0x0600;

    // BOF's build, year and file history flags, as Excel 97 writes them.
    private const ushort Build = 0x0DBB, BuildYear = 0x07CC;
    private const uint FileHistory = 0x06;

    // FONT's italic flag; STYLE's built-in flag, for the Normal style ([MS-XLS] 2.4.122, 2.4.269).
    private const ushort ItalicFlag = 0x0002, BuiltInStyle = 0x8000;
    private const byte NormalStyle = 0x00, NoOutlineLevel = 0xFF;

    // XF fields ([MS-XLS] 2.4.353): a style XF's type and protection word, the shrink and parent bits of a cell XF's
    // alignment byte (vertical bottom), and the attribute bits that say which of its parts a cell XF sets.
    private const ushort StyleXfFlags = 0xFFF5;
    private const byte BottomAlignment = 0x20, CellXfUsedAttributes = 0xF8;
    internal const ushort StyleXfUsedNone = 0x0000, StyleXfUsedAll = 0xF400;

    // WINDOW1's window position and size in twips, and its tab bar width ([MS-XLS] 2.4.345).
    private const ushort WindowLeft = 0x0168, WindowTop = 0x001E, WindowWidth = 0x3A5C, WindowHeight = 0x2328,
        WindowFlags = 0x0038, TabBarWidth = 0x0258;

    // The self-referencing SUPBOOK: one sheet, and the marker 0x0401 in place of a path ([MS-XLS] 2.4.271).
    private const ushort SelfReference = 0x0401;

    // WSBOOL: automatic page breaks, outline symbols shown and summary rows below and right.
    private const ushort SheetOptions = 0x04C1;

    // ROW: the height is set apart from the font, and the row has an XF ([MS-XLS] 2.4.221).
    private const ushort RowHeightSet = 0x8000, RowHasXf = 0x0100;

    // CALCMODE's value for automatic except tables.
    private const ushort AutomaticExceptTablesMode = 0xFFFF;

    // A FORMULA's result that is not a number: the type byte, and 0xFFFF in the last word.
    private const byte NotNumberMarker = 0xFF, StringResult = 0, BooleanResult = 1, ErrorResult = 2, EmptyResult = 3;

    // WINDOW2's flags ([MS-XLS] 2.4.346).
    private const ushort ShowFormulas = 0x0001, ShowGridlines = 0x0002, ShowHeadings = 0x0004, Frozen = 0x0008,
        ShowZeros = 0x0010, AutomaticGridColour = 0x0020, ShowOutline = 0x0080, FrozenNoSplit = 0x0100, Selected = 0x0200,
        Shown = 0x0400;
    private const ushort GlobalsType = 0x0005, WorksheetType = 0x0010, MacroSheetType = 0x0040;

    // BOUNDSHEET's sheet types ([MS-XLS] 2.4.28).
    private const byte WorksheetSheet = 0, MacroSheetSheet = 1, ChartSheet = 2;
    private const ushort Utf16CodePage = 1200;

    // The default cell XF follows the 15 style XFs every workbook starts with.
    internal const int FirstCellXf = 15;
    private const int FirstCustomFormat = 164;

    // The sheet index of a reference with no sheet: the active sheet, through a same-sheet supporting link.
    private const int NoSheet = -2;

    // tErr, the token of an error constant.
    private const byte ErrorToken = 0x1C;
    private const ushort AutomaticColour = 0x7FFF;
    private const ushort WindowTextColour = 0x40, WindowBackgroundColour = 0x41;
    private const int FirstPaletteColour = 8;

    // The one-character names of BIFF's built-in names (OOo §5.67).
    private const byte BuiltInFlag = 0x20, FunctionFlag = 0x02, ProcedureFlag = 0x08;

    private readonly SheetModel _model;
    private readonly Biff8Links _links = new();
    private readonly Biff8FormulaWriter _formulas;
    private readonly List<string> _strings = [];
    private readonly Dictionary<string, int> _stringIndex = new(StringComparer.Ordinal);
    private int _stringReferences;

    // The number formats the workbook defines, by code, with their identifiers.
    private readonly Dictionary<string, int> _formatCodes = new(StringComparer.Ordinal);

    // The chart sheets, the fonts their text uses after the sheet's four, and the documents their series link to
    // that the sheet's formulas do not.
    private readonly List<(string Name, Biff8ChartWriter Writer)> _charts = [];
    private readonly List<(ChartFont Font, ExcelColor? Colour)> _chartFonts = [];
    private readonly Biff8DrawingGroup _drawings = new();
    private readonly List<(string Document, ExcelExportLink Target)> _chartLinks = [];
    private readonly string? _documentName;
    private readonly bool _linkChartSeries;
    private readonly Func<string, ExcelExportLink> _linkTarget;

    // The EXTERNSHEET entries the sheet's formulas use after the sheet's own.
    private int _formulaLinkEntries;

    public Biff8Writer(ExcelDocument document, ExcelExportOptions? options)
    {
        _model = new SheetModel(document, options, ".xls", Biff8FormulaWriter.Rows, Biff8FormulaWriter.Columns);
        _formulas = new Biff8FormulaWriter(_model, _links);
        _documentName = options?.DocumentName;
        _linkChartSeries = options?.LinkChartSeries ?? true;
        _linkTarget = XlsxWriter.LinkTargetOf(options, ".xls");
        if (options?.Charts is { Count: > 0 } charts)
        {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { _model.SheetName };
            foreach (var (chart, name) in charts)
            {
                ArgumentNullException.ThrowIfNull(chart);
                if (chart.Charts.Count > 0)
                {
                    _charts.Add((SheetModel.UniqueSheetName(name, used), new Biff8ChartWriter(chart, this, _model.Issues, _model.Language)));
                }
            }
        }
    }

    // The first font record's number after the sheet's four: FontX counts fonts from 1, and a record number of 5 or
    // more is the same index whether or not the reader skips index 4 as XF records do ([MS-XLS] 2.4.123, 2.5.129).
    private const int FirstChartFont = 5;

    ushort IBiff8ChartWorkbook.Font(ChartFont font, ExcelColor? colour)
    {
        int index = _chartFonts.IndexOf((font, colour));
        if (index < 0)
        {
            index = _chartFonts.Count;
            _chartFonts.Add((font, colour));
        }

        return (ushort)(FirstChartFont + index);
    }

    Biff8DrawingGroup IBiff8ChartWorkbook.Drawings => _drawings;

    ushort IBiff8ChartWorkbook.NumberFormat(string code) => (ushort)FormatId(code);

    ushort IBiff8ChartWorkbook.CellXf => FirstCellXf;

    // A chart series' source document: the sheet itself when it is the document exported, else the linked workbook
    // it was exported to, linked here if the sheet's formulas do not already link it, or none when series are not
    // linked.
    int? IBiff8ChartWorkbook.SheetFor(string document)
    {
        if (_documentName is not null && string.Equals(SheetModel.LastPathPart(document), SheetModel.LastPathPart(_documentName), StringComparison.OrdinalIgnoreCase))
        {
            return _links.SelfSheet;
        }

        if (!_linkChartSeries)
        {
            return null;
        }

        foreach (var link in _model.Links)
        {
            if (!link.IsSelf && !link.IsActiveSheet && string.Equals(link.DocumentName, document, StringComparison.OrdinalIgnoreCase))
            {
                return _links.LinkSheet(link.Index);
            }
        }

        for (int i = 0; i < _chartLinks.Count; i++)
        {
            if (string.Equals(_chartLinks[i].Document, document, StringComparison.OrdinalIgnoreCase))
            {
                return 1 + _formulaLinkEntries + i;
            }
        }

        _chartLinks.Add((document, _linkTarget(document)));
        return _formulaLinkEntries + _chartLinks.Count;
    }

    // A number format's identifier: General's, or one the workbook defines, numbered from the first custom format.
    private int FormatId(string code)
    {
        if (code == "General")
        {
            return 0;
        }

        if (!_formatCodes.TryGetValue(code, out int id))
        {
            id = FirstCustomFormat + _formatCodes.Count;
            _formatCodes[code] = id;
        }

        return id;
    }

    public IReadOnlyList<ExcelExportIssue> Issues => _model.Issues;

    public void Write(Stream stream)
    {
        // The sheet first, which fills the shared strings and says which names and links are needed; then the
        // globals, whose length places the sheet.
        PlanLinksAndNames();
        var sheet = new Biff8RecordBuffer();
        WriteSheet(sheet);
        var charts = new Biff8RecordBuffer[_charts.Count];
        for (int i = 0; i < charts.Length; i++)
        {
            charts[i] = new Biff8RecordBuffer();
            _charts[i].Writer.Write(charts[i], selected: false);
        }

        var globals = new Biff8RecordBuffer();
        var boundSheets = WriteGlobals(globals);
        int position = globals.Length;
        BinaryPrimitives.WriteInt32LittleEndian(globals.Span(boundSheets[0], 4), position);
        position += sheet.Length;
        for (int i = 0; i < charts.Length; i++)
        {
            BinaryPrimitives.WriteInt32LittleEndian(globals.Span(boundSheets[i + 1], 4), position);
            position += charts[i].Length;
        }

        var workbook = new byte[position];
        globals.CopyTo(workbook);
        position = globals.Length;
        sheet.CopyTo(workbook.AsSpan(position));
        position += sheet.Length;
        foreach (var chart in charts)
        {
            chart.CopyTo(workbook.AsSpan(position));
            position += chart.Length;
        }

        CompoundFile.Write(stream, "Workbook", workbook);
    }

    // The EXTERNSHEET entries: the sheet itself first, for names' references, then the first sheet of each linked
    // workbook, or the active sheet for a macro sheet's =!A1. NAME records are numbered in the order they are
    // written, from 1.
    private void PlanLinksAndNames()
    {
        _links.SelfSheet = 0;
        int sheet = 1;
        int supBook = 1;
        foreach (var link in _model.Links)
        {
            if (!link.IsSelf && (!link.IsActiveSheet || _model.IsMacroSheet))
            {
                _links.SetLinkSheet(link.Index, sheet++);
                var names = _model.Document.ExternalDocuments[link.Index - 1].Names;
                for (int i = 0; i < names.Count; i++)
                {
                    _links.SetExternalName(link.Index, i + 1, i + 1);
                }

                supBook++;
            }
        }

        for (int i = 0; i < _model.Names.Count; i++)
        {
            _links.SetName(_model.Names[i].Index, i + 1);
        }

        _formulaLinkEntries = sheet - 1;
    }

    // Writes the workbook globals; returns where each BOUNDSHEET's stream position goes, the sheet's first.
    private int[] WriteGlobals(Biff8RecordBuffer r)
    {
        var state = _model.Document.State;
        r.Record(Bof, [.. Le16(Biff8), .. Le16(GlobalsType), .. Le16(Build), .. Le16(BuildYear), .. Le32(0), .. Le32(FileHistory)]);
        r.Record(InterfaceHdr, Le16(Utf16CodePage));
        r.Record(Mms, [0, 0]);
        r.Record(InterfaceEnd, []);
        r.Record(CodePage, Le16(Utf16CodePage));
        r.Record(Dsf, Le16(0));
        r.Record(WindowProtect, Le16(0));
        r.Record(Protect, Le16(0));
        r.Record(Password, Le16(0));
        r.Record(Window1, [.. Le16(WindowLeft), .. Le16(WindowTop), .. Le16(WindowWidth), .. Le16(WindowHeight), .. Le16(WindowFlags), .. Le16(0), .. Le16(0), .. Le16(1), .. Le16(TabBarWidth)]);
        r.Record(Backup, Le16(0));
        r.Record(HideObj, Le16(0));
        // Excel 1.x counts dates from 1904 (spec §9).
        r.Record(Date1904, Le16(1));
        r.Record(Precision, Le16(state.FullPrecision ? (ushort)1 : (ushort)0));
        r.Record(BookBool, Le16(0));

        // The sheet's font, plain, bold, italic and bold italic, then the chart sheets' fonts.
        for (int font = 0; font < 4; font++)
        {
            r.Record(Font, FontRecord(_model.FontName, _model.FontSize, bold: (font & 1) != 0, italic: (font & 2) != 0));
        }

        foreach (var (font, colour) in _chartFonts)
        {
            r.Record(Font, FontRecord(XlsxChartWriter.FontName(font.Family), font.Size, font.Bold, font.Italic, colour));
        }

        // Number formats: every one the styles and charts use but General, by its text.
        var formatIds = new int[_model.Styles.Count];
        for (int i = 0; i < _model.Styles.Count; i++)
        {
            int index = _model.Styles[i].NumberFormat;
            formatIds[i] = index == 0 ? 0 : FormatId(_model.NumberFormatText(index));
        }

        foreach (var (code, id) in _formatCodes)
        {
            var record = new List<byte>();
            record.AddRange(Le16((ushort)id));
            LongString(record, code);
            r.Record(Format, [.. record]);
        }

        // The style XFs: Normal, then fourteen more as Excel writes them; then a cell XF for each style.
        r.Record(Xf, StyleXf(0, StyleXfUsedNone));
        for (int i = 1; i < FirstCellXf; i++)
        {
            r.Record(Xf, StyleXf(0, StyleXfUsedAll));
        }

        for (int i = 0; i < _model.Styles.Count; i++)
        {
            r.Record(Xf, CellXf(_model.Styles[i], formatIds[i]));
        }

        r.Record(Style, [.. Le16(BuiltInStyle), NormalStyle, NoOutlineLevel]);

        var boundSheets = new int[1 + _charts.Count];
        boundSheets[0] = WriteBoundSheet(r, _model.SheetName, _model.IsMacroSheet ? MacroSheetSheet : WorksheetSheet);
        for (int i = 0; i < _charts.Count; i++)
        {
            boundSheets[i + 1] = WriteBoundSheet(r, _charts[i].Name, ChartSheet);
        }

        r.Record(Country, [.. Le16(1), .. Le16(1)]);

        WriteLinks(r);
        WriteNames(r);
        _drawings.Write(r);
        WriteSharedStrings(r);
        r.Record(Eof, []);
        return boundSheets;
    }

    // A FONT record: the height in twips, italic, automatic colour, the weight, and the name ([MS-XLS] 2.4.122).
    internal static byte[] FontRecord(string name, int size, bool bold, bool italic, ExcelColor? colour = null)
    {
        var record = new List<byte>();
        record.AddRange(Le16((ushort)(Math.Clamp(size, 1, 409) * 20)));
        record.AddRange(Le16(italic ? ItalicFlag : (ushort)0));
        record.AddRange(Le16(colour is { } c ? (ushort)(FirstPaletteColour + (int)c) : AutomaticColour));
        record.AddRange(Le16((ushort)(bold ? 700 : 400)));
        record.AddRange(Le16(0));      // superscript
        record.Add(0);                  // underline
        record.Add(0);                  // family
        record.Add(0);                  // character set
        record.Add(0);
        record.Add((byte)name.Length);
        Biff8FormulaWriter.ShortString(record, name);
        return [.. record];
    }

    // A BOUNDSHEET record, visible; returns where its stream position goes.
    private static int WriteBoundSheet(Biff8RecordBuffer r, string name, byte type)
    {
        int position = r.Length + 4;
        var record = new List<byte>();
        record.AddRange(Le32(0));
        record.Add(0);
        record.Add(type);
        record.Add((byte)name.Length);
        Biff8FormulaWriter.ShortString(record, name);
        r.Record(BoundSheet, [.. record]);
        return position;
    }

    internal static byte[] StyleXf(ushort font, ushort usedFlags) =>
    [
        .. Le16(font), .. Le16(0), .. Le16(StyleXfFlags), BottomAlignment, 0x00, 0x00, (byte)(usedFlags >> 8),
        .. Le32(0), .. Le32(0), .. Le16((ushort)(WindowTextColour | WindowBackgroundColour << 7)),
    ];

    // A linked workbook's path as SUPBOOK holds it: an encoded path, with 0x03 between folders ([MS-XLS] 2.5.277).
    internal static string EncodePath(string workbook) => "\u0001" + workbook.Replace('/', '\u0003').Replace('\\', '\u0003');

    // A cell XF of the Normal style with nothing set: General, unlocked cells' defaults, no borders.
    internal static byte[] DefaultCellXf() =>
    [
        .. Le16(0), .. Le16(0), .. Le16(1), BottomAlignment, 0x00, 0x00, 0x00,
        .. Le32((uint)WindowTextColour << 16 | (uint)WindowTextColour << 23), .. Le32(WindowTextColour | (uint)WindowTextColour << 7),
        .. Le16((ushort)(WindowTextColour | WindowBackgroundColour << 7)),
    ];

    private static byte[] CellXf(CellStyle style, int format)
    {
        ushort protection = (ushort)((style.Locked ? 1 : 0) | (style.Hidden ? 2 : 0));
        byte alignment = (byte)((int)style.Alignment | BottomAlignment);
        const uint thin = 1;
        uint lines = (style.LeftBorder ? thin : 0) | (style.RightBorder ? thin << 4 : 0) | (style.TopBorder ? thin << 8 : 0)
            | (style.BottomBorder ? thin << 12 : 0) | (uint)WindowTextColour << 16 | (uint)WindowTextColour << 23;
        uint colours = WindowTextColour | (uint)WindowTextColour << 7;
        return
        [
            .. Le16((ushort)style.Font), .. Le16((ushort)format), .. Le16(protection), alignment, 0x00, 0x00, CellXfUsedAttributes,
            .. Le32(lines), .. Le32(colours), .. Le16((ushort)(WindowTextColour | WindowBackgroundColour << 7)),
        ];
    }

    // The SUPBOOK records: the workbook itself, then each linked workbook with its sheet and the EXTERNNAME records
    // of its names; then EXTERNSHEET, which the formulas' 3-D tokens index.
    private void WriteLinks(Biff8RecordBuffer r)
    {
        r.Record(SupBook, [.. Le16(1 + _charts.Count), .. Le16(SelfReference)]);
        var entries = new List<(int SupBook, int Sheet)> { (0, 0) };
        int supBook = 1;
        foreach (var link in _model.Links)
        {
            if (link.IsSelf || link.IsActiveSheet && !_model.IsMacroSheet)
            {
                continue;
            }

            var record = new List<byte>();
            if (link.IsActiveSheet)
            {
                // A same-sheet supporting link, which a macro sheet's formulas use for the active sheet: no sheets,
                // and a path of one NUL character. Its references use sheet -2 ([MS-XLS] 2.4.271, 2.5.344).
                r.Record(SupBook, [.. Le16(0), .. Le16(1), 0x00, 0x00]);
                WriteExternalNames(r, link);
                entries.Add((supBook++, NoSheet));
                continue;
            }

            record.AddRange(Le16(1));
            // An encoded file name: 0x01, then the path, its folders separated by 0x03 where it has them.
            LongString(record, EncodePath(link.Target.Workbook));
            LongString(record, link.Target.Sheet);
            r.Record(SupBook, [.. record]);
            WriteExternalNames(r, link);
            entries.Add((supBook++, 0));
        }

        // The workbooks chart series refer to that the formulas do not.
        foreach (var (_, target) in _chartLinks)
        {
            var record = new List<byte>();
            record.AddRange(Le16(1));
            LongString(record, EncodePath(target.Workbook));
            LongString(record, target.Sheet);
            r.Record(SupBook, [.. record]);
            entries.Add((supBook++, 0));
        }

        var sheets = new List<byte>();
        sheets.AddRange(Le16((ushort)entries.Count));
        foreach (var (book, sheet) in entries)
        {
            sheets.AddRange(Le16((ushort)book));
            sheets.AddRange(Le16((ushort)sheet));
            sheets.AddRange(Le16((ushort)sheet));
        }

        r.Record(ExternSheet, [.. sheets]);
    }

    // An EXTERNNAME record for each name a formula uses in a linked document.
    private void WriteExternalNames(Biff8RecordBuffer r, ExportLink link)
    {
        foreach (string name in _model.Document.ExternalDocuments[link.Index - 1].Names)
        {
            var external = new List<byte>();
            external.AddRange(Le16(0));
            external.AddRange(Le16(0));
            external.AddRange(Le16(0));
            external.Add((byte)name.Length);
            Biff8FormulaWriter.ShortString(external, name);
            // The definition, #REF! until the workbook is opened.
            external.AddRange(Le16(2));
            external.Add(ErrorToken);
            external.Add((byte)ExcelError.Reference);
            r.Record(ExternName, [.. external]);
        }
    }

    private void WriteNames(Biff8RecordBuffer r)
    {
        foreach (var name in _model.Names)
        {
            byte[] tokens = [], extra = [];
            if (name.Definition is not null)
            {
                if (_formulas.TryWriteDefinition(name.Definition))
                {
                    tokens = _formulas.Tokens.ToArray();
                    extra = _formulas.Extra.ToArray();
                }
                else
                {
                    _model.Issues.Add(new ExcelExportIssue(ExcelExportIssueKind.NameLeftOut, null, name.Source.Name));
                }
            }

            var source = name.Source;
            ushort flags = 0;
            byte key = 0;
            if (name.BuiltIn != BuiltInName.None)
            {
                flags |= BuiltInFlag;
            }

            if ((source.Flags & ExcelNameFlags.Macro) != 0)
            {
                flags |= ProcedureFlag;
                if (source.MacroKind == ExcelMacroKind.Function)
                {
                    flags |= FunctionFlag;
                }

                if (source.ShortcutKey is { } shortcut && char.IsAsciiLetter(shortcut))
                {
                    key = (byte)shortcut;
                }
            }

            var record = new List<byte>();
            record.AddRange(Le16(flags));
            record.Add(key);
            string text = name.BuiltIn != BuiltInName.None ? ((char)(int)name.BuiltIn).ToString() : name.Name;
            record.Add((byte)text.Length);
            record.AddRange(Le16((ushort)tokens.Length));
            record.AddRange(Le16(0));
            // A built-in name belongs to its sheet.
            record.AddRange(Le16(name.BuiltIn != BuiltInName.None ? (ushort)1 : (ushort)0));
            record.AddRange([0, 0, 0, 0]);
            Biff8FormulaWriter.ShortString(record, text);
            record.AddRange(tokens);
            record.AddRange(extra);
            r.Record(Name, [.. record]);
        }
    }

    // The shared strings, split into CONTINUE records where a record fills; a string split between two records
    // repeats its flags byte at the start of the next. EXTSST then places every eighth string for readers' lookups.
    private void WriteSharedStrings(Biff8RecordBuffer r)
    {
        const int bucketSize = 8;
        var positions = new List<(int Stream, int Offset)>();
        var record = new List<byte>();
        record.AddRange(Le32((uint)_stringReferences));
        record.AddRange(Le32((uint)_strings.Count));
        int recordStart = r.Length;
        bool first = true;

        void Flush()
        {
            r.Record(first ? Sst : Continue, [.. record]);
            first = false;
            record.Clear();
            recordStart = r.Length;
        }

        for (int i = 0; i < _strings.Count; i++)
        {
            string text = _strings[i];
            bool wide = !Biff8FormulaWriter.IsLatin1(text);
            int charSize = wide ? 2 : 1;
            // The length and flags must not be split from the first character.
            if (record.Count + 3 + charSize > Biff8RecordBuffer.MaxRecord)
            {
                Flush();
            }

            if (i % bucketSize == 0)
            {
                positions.Add((recordStart + 4 + record.Count, 4 + record.Count));
            }

            record.AddRange(Le16((ushort)text.Length));
            record.Add(wide ? (byte)1 : (byte)0);
            int c = 0;
            while (c < text.Length)
            {
                if (record.Count + charSize > Biff8RecordBuffer.MaxRecord)
                {
                    Flush();
                    record.Add(wide ? (byte)1 : (byte)0);
                }

                record.Add((byte)text[c]);
                if (wide)
                {
                    record.Add((byte)(text[c] >> 8));
                }

                c++;
            }
        }

        Flush();

        var ext = new List<byte>();
        ext.AddRange(Le16(bucketSize));
        foreach (var (stream, offset) in positions)
        {
            ext.AddRange(Le32((uint)stream));
            ext.AddRange(Le16((ushort)offset));
            ext.AddRange(Le16(0));
        }

        r.Record(ExtSst, [.. ext]);
    }

    private void WriteSheet(Biff8RecordBuffer r)
    {
        var document = _model.Document;
        var state = document.State;
        r.Record(Bof, [.. Le16(Biff8), .. Le16(_model.IsMacroSheet ? MacroSheetType : WorksheetType), .. Le16(Build), .. Le16(BuildYear), .. Le32(0), .. Le32(FileHistory)]);
        r.Record(CalcMode, Le16(state.CalculationMode switch
        {
            ExcelCalculationMode.Manual => 0,
            ExcelCalculationMode.AutomaticExceptTables => AutomaticExceptTablesMode,
            _ => 1,
        }));
        r.Record(CalcCount, Le16(state.MaxIterations));
        r.Record(RefMode, Le16(state.ReferenceStyle == ExcelReferenceStyle.R1C1 ? (ushort)0 : (ushort)1));
        r.Record(Iteration, Le16(state.Iteration ? (ushort)1 : (ushort)0));
        r.Record(Delta, Le64(state.MaxChange));
        r.Record(SaveRecalc, Le16(1));

        var setup = document.PrintSetup ?? ExcelPrintSetup.CreateDefault();
        r.Record(PrintHeaders, Le16(setup.PrintHeadings ? (ushort)1 : (ushort)0));
        r.Record(PrintGridlines, Le16(setup.PrintGridlines ? (ushort)1 : (ushort)0));
        r.Record(GridSet, Le16(1));
        r.Record(Guts, new byte[8]);
        ushort rowHeight = state.CachedRowHeight is > 0 and var height ? height : (ushort)16;
        r.Record(DefaultRowHeight, [.. Le16(0), .. Le16((ushort)(rowHeight * 20))]);
        r.Record(WsBool, Le16(SheetOptions));

        // Excel 1.x stores the row or column before each break; BIFF the one after it.
        if (document.RowPageBreaks.Count > 0)
        {
            var breaks = new List<byte>();
            breaks.AddRange(Le16((ushort)document.RowPageBreaks.Count));
            foreach (ushort before in document.RowPageBreaks)
            {
                breaks.AddRange(Le16((ushort)(before + 1)));
                breaks.AddRange(Le16(0));
                breaks.AddRange(Le16(Biff8FormulaWriter.Columns - 1));
            }

            r.Record(HorizontalPageBreaks, [.. breaks]);
        }

        if (document.ColumnPageBreaks.Count > 0)
        {
            var breaks = new List<byte>();
            breaks.AddRange(Le16((ushort)document.ColumnPageBreaks.Count));
            foreach (byte before in document.ColumnPageBreaks)
            {
                breaks.AddRange(Le16((ushort)(before + 1)));
                breaks.AddRange(Le16(0));
                breaks.AddRange(Le16(Biff8FormulaWriter.Rows - 1));
            }

            r.Record(VerticalPageBreaks, [.. breaks]);
        }

        r.Record(Header, HeaderFooterRecord(HeaderFooter.Convert(setup.Header, _model.Language)));
        r.Record(Footer, HeaderFooterRecord(HeaderFooter.Convert(setup.Footer, _model.Language)));
        r.Record(HCenter, Le16(0));
        r.Record(VCenter, Le16(0));
        r.Record(LeftMargin, Le64(setup.LeftMargin));
        r.Record(RightMargin, Le64(setup.RightMargin));
        r.Record(TopMargin, Le64(setup.TopMargin));
        r.Record(BottomMargin, Le64(setup.BottomMargin));

        if (state.IsProtected)
        {
            r.Record(Protect, Le16(1));
            // Excel 1.x hashes a password as BIFF does (spec §6.2).
            r.Record(Password, Le16(state.PasswordHash));
        }

        WriteColumns(r);
        WriteCells(r);
        WriteWindow(r);
        r.Record(Eof, []);
    }

    private static byte[] HeaderFooterRecord(string text)
    {
        if (text.Length == 0)
        {
            return [];
        }

        var record = new List<byte>();
        LongString(record, text);
        return [.. record];
    }

    private void WriteColumns(Biff8RecordBuffer r)
    {
        var state = _model.Document.State;
        r.Record(DefColWidth, Le16((ushort)Math.Max(1, Math.Round(_model.ColumnCharacters(ExcelCellGrid.MaxColumns - 1)))));
        int count = Math.Min(Math.Max(_model.Document.Cells.ColumnCount, state.TableColumnCount), ExcelCellGrid.MaxColumns);
        ushort standard = state.GetColumnWidth(ExcelCellGrid.MaxColumns - 1);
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
                // The width in 1/256 of a character, with the padding of a cell, as Excel writes it.
                ushort width = pixels == 0 ? (ushort)0 : (ushort)Math.Min(ushort.MaxValue, Math.Round((_model.ColumnCharacters(start) + 182.0 / 256) * 256));
                r.Record(ColInfo, [.. Le16((ushort)start), .. Le16((ushort)end), .. Le16(width), .. Le16(FirstCellXf), .. Le16(pixels == 0 ? (ushort)1 : (ushort)0), .. Le16(0)]);
            }

            start = end + 1;
        }
    }

    private void WriteCells(Biff8RecordBuffer r)
    {
        var cells = _model.Cells;
        int lastRow = -1, lastColumn = -1;
        foreach (var cell in cells)
        {
            lastRow = Math.Max(lastRow, cell.Row);
            lastColumn = Math.Max(lastColumn, cell.Column);
        }

        r.Record(Dimensions, [.. Le32(0), .. Le32((uint)(lastRow + 1)), .. Le16(0), .. Le16((ushort)(lastColumn + 1)), .. Le16(0)]);

        // A ROW record for each row in use, then the row's cells.
        int i = 0;
        while (i < cells.Count)
        {
            int row = cells[i].Row;
            int end = i;
            while (end < cells.Count && cells[end].Row == row)
            {
                end++;
            }

            ushort height = _model.Document.State.CachedRowHeight is > 0 and var h ? h : (ushort)16;
            r.Record(Row, [.. Le16((ushort)row), .. Le16((ushort)cells[i].Column), .. Le16((ushort)(cells[end - 1].Column + 1)),
                .. Le16((ushort)(height * 20 | RowHeightSet)), .. Le16(0), .. Le16(0), .. Le16(RowHasXf), .. Le16(FirstCellXf)]);
            for (int c = i; c < end; c++)
            {
                WriteCell(r, cells[c]);
            }

            i = end;
        }
    }

    private void WriteCell(Biff8RecordBuffer r, ExportCell cell)
    {
        ushort xf = (ushort)(FirstCellXf + cell.Style);
        byte[] position = [.. Le16((ushort)cell.Row), .. Le16((ushort)cell.Column), .. Le16(xf)];
        var address = new ExcelCellAddress(cell.Row, cell.Column);
        switch (cell.Kind)
        {
            case ExportCellKind.Blank:
                r.Record(Blank, position);
                return;
            case ExportCellKind.ArrayMember:
            case ExportCellKind.TableMember:
                if (cell.Anchor is { } anchor)
                {
                    _formulas.WriteShared(cell.Kind == ExportCellKind.TableMember, anchor.Row, anchor.Column);
                    WriteFormula(r, position, cell, alwaysCalculate: false);
                    WriteStringResult(r, cell.Value);
                }
                else
                {
                    WriteValue(r, position, cell.Value);
                }

                return;
            case ExportCellKind.Formula:
                break;
            default:
                WriteValue(r, position, cell.Value);
                return;
        }

        if (cell.TableRange is { } tableRange)
        {
            if (cell.RowInput is null && cell.ColumnInput is null)
            {
                _model.Issues.Add(new ExcelExportIssue(ExcelExportIssueKind.TableWrittenAsValues, address, null));
                WriteValue(r, position, cell.Value);
                return;
            }

            _formulas.WriteShared(table: true, cell.Row, cell.Column);
            WriteFormula(r, position, cell, alwaysCalculate: false);
            WriteTable(r, tableRange, cell);
            WriteStringResult(r, cell.Value);
            return;
        }

        if (cell.Formula is null || !_formulas.TryWrite(cell.Formula, cell.Volatile))
        {
            _model.Issues.Add(new ExcelExportIssue(ExcelExportIssueKind.FormulaWrittenAsValue, address, null));
            WriteValue(r, position, cell.Value);
            return;
        }

        if (cell.ArrayRange is { } arrayRange)
        {
            byte[] tokens = _formulas.Tokens.ToArray(), extra = _formulas.Extra.ToArray();
            _formulas.WriteShared(table: false, cell.Row, cell.Column);
            WriteFormula(r, position, cell, alwaysCalculate: false);
            r.Record(ArrayRecord, [.. Le16((ushort)arrayRange.FirstRow), .. Le16((ushort)arrayRange.LastRow), (byte)arrayRange.FirstColumn,
                (byte)arrayRange.LastColumn, .. Le16(cell.Volatile ? (ushort)1 : (ushort)0), .. Le32(0), .. Le16((ushort)tokens.Length), .. tokens, .. extra]);
            WriteStringResult(r, cell.Value);
            return;
        }

        WriteFormula(r, position, cell, alwaysCalculate: cell.Volatile);
        WriteStringResult(r, cell.Value);
    }

    // A table: its results' range, its flags and its input cells. With two inputs the first is the row input. A
    // deleted input is flagged and written as row 65535, column -1 ([MS-XLS] 2.4.319).
    private static void WriteTable(Biff8RecordBuffer r, ExcelRange range, ExportCell cell)
    {
        const ushort rowInputFlag = 0x04, twoInputsFlag = 0x08, firstDeletedFlag = 0x10, secondDeletedFlag = 0x20;
        const ushort deletedInput = 0xFFFF;
        ushort flags = 0;
        ExcelCellAddress first, second = default;
        bool firstDeleted, secondDeleted = false;
        if (cell.RowInput is { } rowInput && cell.ColumnInput is { } columnInput)
        {
            flags = twoInputsFlag;
            (first, second) = (rowInput, columnInput);
            (firstDeleted, secondDeleted) = (cell.RowInputDeleted, cell.ColumnInputDeleted);
        }
        else if (cell.RowInput is { } onlyRow)
        {
            flags = rowInputFlag;
            first = onlyRow;
            firstDeleted = cell.RowInputDeleted;
        }
        else
        {
            first = cell.ColumnInput!.Value;
            firstDeleted = cell.ColumnInputDeleted;
        }

        if (firstDeleted)
        {
            flags |= firstDeletedFlag;
        }

        if (secondDeleted)
        {
            flags |= secondDeletedFlag;
        }

        r.Record(Table, [.. Le16((ushort)range.FirstRow), .. Le16((ushort)range.LastRow), (byte)range.FirstColumn, (byte)range.LastColumn,
            .. Le16(flags),
            .. Le16(firstDeleted ? deletedInput : (ushort)first.Row), .. Le16(firstDeleted ? deletedInput : (ushort)first.Column),
            .. Le16(secondDeleted ? deletedInput : (ushort)second.Row), .. Le16(secondDeleted ? deletedInput : (ushort)second.Column)]);
    }

    // A FORMULA record: the cell, its current value (a non-number marked by 0xFFFF in its last word), flags and the
    // tokens. A text result follows in a STRING record.
    private void WriteFormula(Biff8RecordBuffer r, byte[] position, ExportCell cell, bool alwaysCalculate)
    {
        Span<byte> result = stackalloc byte[8];
        var value = cell.Value;
        switch (value.Kind)
        {
            case ExcelValueKind.Number:
                BinaryPrimitives.WriteDoubleLittleEndian(result, value.Number);
                break;
            case ExcelValueKind.Text:
                result[0] = value.Text.Length == 0 ? EmptyResult : StringResult;
                result[6] = result[7] = NotNumberMarker;
                break;
            case ExcelValueKind.Boolean:
                result[0] = BooleanResult;
                result[2] = value.Boolean ? (byte)1 : (byte)0;
                result[6] = result[7] = NotNumberMarker;
                break;
            case ExcelValueKind.Error:
                result[0] = ErrorResult;
                result[2] = (byte)value.Error;
                result[6] = result[7] = NotNumberMarker;
                break;
            default:
                result[0] = EmptyResult;
                result[6] = result[7] = NotNumberMarker;
                break;
        }

        var tokens = _formulas.Tokens;
        var extra = _formulas.Extra;
        var record = new byte[position.Length + 8 + 2 + 4 + 2 + tokens.Length + extra.Length];
        position.CopyTo(record, 0);
        result.CopyTo(record.AsSpan(6));
        BinaryPrimitives.WriteUInt16LittleEndian(record.AsSpan(14), alwaysCalculate ? (ushort)1 : (ushort)0);
        BinaryPrimitives.WriteUInt16LittleEndian(record.AsSpan(20), (ushort)tokens.Length);
        tokens.CopyTo(record.AsSpan(22));
        extra.CopyTo(record.AsSpan(22 + tokens.Length));
        r.Record(Formula, record);
    }

    private static void WriteStringResult(Biff8RecordBuffer r, ExcelValue value)
    {
        if (value.Kind == ExcelValueKind.Text && value.Text.Length > 0)
        {
            var record = new List<byte>();
            LongString(record, value.Text);
            r.Record(StringRecord, [.. record]);
        }
    }

    private void WriteValue(Biff8RecordBuffer r, byte[] position, ExcelValue value)
    {
        switch (value.Kind)
        {
            case ExcelValueKind.Number:
                r.Record(Number, [.. position, .. Le64(value.Number)]);
                break;
            case ExcelValueKind.Text:
                r.Record(LabelSst, [.. position, .. Le32((uint)SharedString(value.Text))]);
                break;
            case ExcelValueKind.Boolean:
                r.Record(BoolErr, [.. position, value.Boolean ? (byte)1 : (byte)0, 0]);
                break;
            case ExcelValueKind.Error:
                r.Record(BoolErr, [.. position, (byte)value.Error, 1]);
                break;
            default:
                r.Record(Blank, position);
                break;
        }
    }

    private int SharedString(string text)
    {
        _stringReferences++;
        if (!_stringIndex.TryGetValue(text, out int index))
        {
            index = _strings.Count;
            _strings.Add(text);
            _stringIndex[text] = index;
        }

        return index;
    }

    private void WriteWindow(Biff8RecordBuffer r)
    {
        var window = _model.Document.Windows is [var first, ..] ? first : null;
        ushort flags = Selected | Shown;
        ushort topRow = 0, leftColumn = 0;
        ushort gridColour = WindowTextColour;
        int frozenRows = 0, frozenColumns = 0;
        if (window is not null)
        {
            flags |= (ushort)((window.DisplayFormulas ? ShowFormulas : 0) | (window.DisplayGridlines ? ShowGridlines : 0) | (window.DisplayHeadings ? ShowHeadings : 0) | ShowZeros | ShowOutline);
            topRow = window.TopRow;
            leftColumn = window.LeftColumn;
            if (window.GridlineColor is { } colour)
            {
                gridColour = (ushort)(FirstPaletteColour + (int)colour);
            }
            else
            {
                flags |= AutomaticGridColour;
            }

            if (window.PanesFrozen && window.FrozenRow is { } frozenRow && window.FrozenColumn is { } frozenColumn)
            {
                frozenRows = Math.Max(0, frozenRow - window.TopRow);
                frozenColumns = Math.Max(0, frozenColumn - window.LeftColumn);
                if (frozenRows > 0 || frozenColumns > 0)
                {
                    flags |= Frozen | FrozenNoSplit;
                }
            }
        }
        else
        {
            flags |= ShowGridlines | ShowHeadings | ShowZeros | AutomaticGridColour | ShowOutline;
        }

        r.Record(Window2, [.. Le16(flags), .. Le16(topRow), .. Le16(leftColumn), .. Le32(gridColour), .. Le16(0), .. Le16(0), .. Le32(0)]);

        byte pane = 3;
        if (frozenRows > 0 || frozenColumns > 0)
        {
            pane = frozenRows > 0 && frozenColumns > 0 ? (byte)0 : frozenRows > 0 ? (byte)2 : (byte)1;
            r.Record(Pane, [.. Le16((ushort)frozenColumns), .. Le16((ushort)frozenRows), .. Le16((ushort)(topRow + frozenRows)),
                .. Le16((ushort)(leftColumn + frozenColumns)), pane, 0]);
        }

        if (window is not null)
        {
            var selection = new List<byte> { pane };
            selection.AddRange(Le16(window.ActiveRow));
            selection.AddRange(Le16(window.ActiveColumn));
            selection.AddRange(Le16(window.ActiveArea < window.Selection.Count ? window.ActiveArea : (ushort)0));
            var areas = window.Selection.Count > 0 ? window.Selection : [new ExcelRange(window.ActiveRow, window.ActiveColumn, window.ActiveRow, window.ActiveColumn)];
            selection.AddRange(Le16((ushort)areas.Count));
            foreach (var area in areas)
            {
                selection.AddRange(Le16((ushort)area.FirstRow));
                selection.AddRange(Le16((ushort)area.LastRow));
                selection.Add((byte)area.FirstColumn);
                selection.Add((byte)area.LastColumn);
            }

            r.Record(Selection, [.. selection]);
        }
    }
}
