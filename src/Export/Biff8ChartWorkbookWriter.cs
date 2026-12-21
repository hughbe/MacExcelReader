using System.Buffers.Binary;

using MacExcelReader.Charts;
using MacExcelReader.Internal;

using static MacExcelReader.Export.Biff8Bytes;

namespace MacExcelReader.Export;

// Writes a chart document on its own as an Excel 97–2003 workbook of one chart sheet, whose series refer to the
// workbooks their source documents were exported to.
internal sealed class Biff8ChartWorkbookWriter : IBiff8ChartWorkbook
{
    // Record numbers ([MS-XLS] 2.3).
    private const ushort Bof = 0x0809, Eof = 0x000A, CodePage = 0x0042, Window1 = 0x003D, Date1904 = 0x0022,
        Font = 0x0031, Format = 0x041E, Xf = 0x00E0, Style = 0x0293, BoundSheet = 0x0085, Country = 0x008C,
        SupBook = 0x01AE, ExternSheet = 0x0017;

    private const ushort Biff8 = 0x0600, GlobalsType = 0x0005, Utf16CodePage = 1200;

    // BOF's build, year and file history flags, as Excel 97 writes them.
    private const ushort Build = 0x0DBB, BuildYear = 0x07CC;
    private const uint FileHistory = 0x06;

    // WINDOW1's window position and size in twips, flags and tab bar width ([MS-XLS] 2.4.345).
    private const ushort WindowLeft = 0x0168, WindowTop = 0x001E, WindowWidth = 0x3A5C, WindowHeight = 0x2328,
        WindowFlags = 0x0038, TabBarWidth = 0x0258;

    // STYLE's built-in flag, for the Normal style ([MS-XLS] 2.4.269).
    private const ushort BuiltInStyle = 0x8000;
    private const byte NormalStyle = 0x00, NoOutlineLevel = 0xFF;

    // BOUNDSHEET's type for a chart sheet ([MS-XLS] 2.4.28).
    private const byte ChartSheet = 2;

    // The self-referencing SUPBOOK's marker ([MS-XLS] 2.4.271), and the first number of a format the workbook defines.
    private const ushort SelfReference = 0x0401;
    private const int FirstCustomFormat = 164;

    // The workbook's default font, which its four first FONT records hold: the chart's own fonts follow.
    private const string DefaultFont = "Geneva";
    private const int DefaultFontSize = 10, FirstChartFont = 5;

    // A linked workbook's default extension: the source documents are worksheets, exported as .xls.
    private const string LinkExtension = ".xls";

    private readonly Func<string, ExcelExportLink> _linkTarget;
    private readonly bool _linkSeries;
    private readonly string _sheetName;
    private readonly Biff8ChartWriter _chart;
    private readonly List<(string Document, ExcelExportLink Target)> _links = [];
    private readonly List<(ChartFont Font, ExcelColor? Colour)> _fonts = [];
    private readonly Biff8DrawingGroup _drawings = new();
    private readonly Dictionary<string, int> _formats = new(StringComparer.Ordinal);
    private readonly List<ExcelExportIssue> _issues = [];

    public Biff8ChartWorkbookWriter(ChartDocument chart, ExcelExportOptions? options)
    {
        _linkTarget = XlsxWriter.LinkTargetOf(options, LinkExtension);
        _linkSeries = options?.LinkChartSeries ?? true;
        _sheetName = SheetModel.CleanSheetName(string.IsNullOrEmpty(options?.SheetName) ? XlsxChartWorkbookWriter.DefaultChartSheetName : options.SheetName);
        _chart = new Biff8ChartWriter(chart, this, _issues, options?.Language ?? ExcelLanguage.English);
    }

    public IReadOnlyList<ExcelExportIssue> Issues => _issues;

    ushort IBiff8ChartWorkbook.CellXf => Biff8Writer.FirstCellXf;

    ushort IBiff8ChartWorkbook.Font(ChartFont font, ExcelColor? colour)
    {
        int index = _fonts.IndexOf((font, colour));
        if (index < 0)
        {
            index = _fonts.Count;
            _fonts.Add((font, colour));
        }

        return (ushort)(FirstChartFont + index);
    }

    Biff8DrawingGroup IBiff8ChartWorkbook.Drawings => _drawings;

    ushort IBiff8ChartWorkbook.NumberFormat(string code)
    {
        if (code == "General")
        {
            return 0;
        }

        if (!_formats.TryGetValue(code, out int id))
        {
            id = FirstCustomFormat + _formats.Count;
            _formats[code] = id;
        }

        return (ushort)id;
    }

    // A series' source document becomes a link to the workbook it was exported to, one link a document, unless
    // series are not linked. EXTERNSHEET's first entry is the workbook's own.
    int? IBiff8ChartWorkbook.SheetFor(string document)
    {
        if (!_linkSeries)
        {
            return null;
        }

        for (int i = 0; i < _links.Count; i++)
        {
            if (string.Equals(_links[i].Document, document, StringComparison.OrdinalIgnoreCase))
            {
                return i + 1;
            }
        }

        _links.Add((document, _linkTarget(document)));
        return _links.Count;
    }

    public void Write(Stream stream)
    {
        // The chart goes first: it collects the fonts, formats and links the globals hold.
        var chart = new Biff8RecordBuffer();
        _chart.Write(chart, selected: true);

        var r = new Biff8RecordBuffer();
        r.Record(Bof, [.. Le16(Biff8), .. Le16(GlobalsType), .. Le16(Build), .. Le16(BuildYear), .. Le32(0), .. Le32(FileHistory)]);
        r.Record(CodePage, Le16(Utf16CodePage));
        r.Record(Window1, [.. Le16(WindowLeft), .. Le16(WindowTop), .. Le16(WindowWidth), .. Le16(WindowHeight), .. Le16(WindowFlags),
            .. Le16(0), .. Le16(0), .. Le16(1), .. Le16(TabBarWidth)]);
        // Excel 1.x counts dates from 1904 (spec §9).
        r.Record(Date1904, Le16(1));
        for (int font = 0; font < 4; font++)
        {
            r.Record(Font, Biff8Writer.FontRecord(DefaultFont, DefaultFontSize, bold: (font & 1) != 0, italic: (font & 2) != 0));
        }

        foreach (var (font, colour) in _fonts)
        {
            r.Record(Font, Biff8Writer.FontRecord(XlsxChartWriter.FontName(font.Family), font.Size, font.Bold, font.Italic, colour));
        }

        foreach (var (code, id) in _formats)
        {
            var record = new List<byte>();
            record.AddRange(Le16(id));
            LongString(record, code);
            r.Record(Format, [.. record]);
        }

        // The style XFs, then the one cell XF the chart's values take.
        r.Record(Xf, Biff8Writer.StyleXf(0, Biff8Writer.StyleXfUsedNone));
        for (int i = 1; i < Biff8Writer.FirstCellXf; i++)
        {
            r.Record(Xf, Biff8Writer.StyleXf(0, Biff8Writer.StyleXfUsedAll));
        }

        r.Record(Xf, Biff8Writer.DefaultCellXf());

        r.Record(Style, [.. Le16(BuiltInStyle), NormalStyle, NoOutlineLevel]);
        int boundSheet = r.Length + 4;
        var sheet = new List<byte>();
        sheet.AddRange(Le32(0));
        sheet.Add(0);
        sheet.Add(ChartSheet);
        sheet.Add((byte)_sheetName.Length);
        Biff8FormulaWriter.ShortString(sheet, _sheetName);
        r.Record(BoundSheet, [.. sheet]);
        r.Record(Country, [.. Le16(1), .. Le16(1)]);
        if (_links.Count > 0)
        {
            r.Record(SupBook, [.. Le16(1), .. Le16(SelfReference)]);
            var entries = new List<byte>();
            entries.AddRange(Le16(1 + _links.Count));
            entries.AddRange([.. Le16(0), .. Le16(0), .. Le16(0)]);
            for (int i = 0; i < _links.Count; i++)
            {
                var target = _links[i].Target;
                var record = new List<byte>();
                record.AddRange(Le16(1));
                LongString(record, Biff8Writer.EncodePath(target.Workbook));
                LongString(record, target.Sheet);
                r.Record(SupBook, [.. record]);
                entries.AddRange([.. Le16(i + 1), .. Le16(0), .. Le16(0)]);
            }

            r.Record(ExternSheet, [.. entries]);
        }

        _drawings.Write(r);
        r.Record(Eof, []);
        BinaryPrimitives.WriteInt32LittleEndian(r.Span(boundSheet, 4), r.Length);

        var workbook = new byte[r.Length + chart.Length];
        r.CopyTo(workbook);
        chart.CopyTo(workbook.AsSpan(r.Length));
        CompoundFile.Write(stream, "Workbook", workbook);
    }
}
