using MacExcelReader.Charts;

using static MacExcelReader.Export.Biff8Bytes;

namespace MacExcelReader.Export;

// What a chart sheet needs from the workbook it is in: the fonts and number formats of the workbook globals, the
// EXTERNSHEET entry of a series' source document, and the XF its cached values take.
internal interface IBiff8ChartWorkbook
{
    // The FontX index of a font, added to the workbook's fonts if it is not there.
    ushort Font(ChartFont font);

    // The IFmt of a number format code, added to the workbook's formats if it is not built in or there.
    ushort NumberFormat(string code);

    // The EXTERNSHEET index a reference to a cell of the document takes, or null when series do not refer to it.
    int? SheetFor(string document);

    // The cell XF of the values a chart sheet keeps.
    ushort CellXf { get; }
}

// Writes a chart document as a BIFF8 chart sheet substream ([MS-XLS] 2.1.7.20.1): the chart and its overlay as chart
// groups, their series with references to the cells they plot and the values the chart file holds, axes, scales,
// legend, titles, data labels and formats. Free text and arrows have no chart record in BIFF8 and are left out.
internal sealed class Biff8ChartWriter
{
    // Record numbers ([MS-XLS] 2.3).
    private const ushort Bof = 0x0809, Eof = 0x000A, Header = 0x0014, Footer = 0x0015, HCenter = 0x0083, VCenter = 0x0084,
        LeftMargin = 0x0026, RightMargin = 0x0027, TopMargin = 0x0028, BottomMargin = 0x0029, Setup = 0x00A1,
        PrintSize = 0x0033, Units = 0x1001, ChartRecord = 0x1002, Begin = 0x1033, End = 0x1034, Scl = 0x00A0,
        PlotGrowth = 0x1064, Frame = 0x1032, LineFormat = 0x1007, AreaFormat = 0x100A, Series = 0x1003, Brai = 0x1051,
        SeriesText = 0x100D, DataFormat = 0x1006, PieFormat = 0x100B, MarkerFormat = 0x1009, AttachedLabel = 0x100C,
        SerToCrt = 0x1045, ShtProps = 0x1044, DefaultText = 0x1024, Text = 0x1025, Pos = 0x104F, FontX = 0x1026,
        ObjectLink = 0x1027, AxesUsed = 0x1046, AxisParent = 0x1041, Axis = 0x101D, CatSerRange = 0x1020,
        AxcExt = 0x1062, ValueRange = 0x101F, IFmtRecord = 0x104E, Tick = 0x101E, AxisLine = 0x1021,
        PlotArea = 0x1035, ChartFormat = 0x1014, Bar = 0x1017, Line = 0x1018, Pie = 0x1019, Area = 0x101A,
        Scatter = 0x101B, CrtLink = 0x1022, SeriesList = 0x1016, Legend = 0x1015, CrtLine = 0x101C,
        Dimensions = 0x0200, SIIndex = 0x1065, Number = 0x0203, Label = 0x0204, Window2 = 0x023E;

    private const ushort Biff8 = 0x0600, ChartSubstream = 0x0020;

    // BOF's build, year and file history flags, as Excel 97 writes them.
    private const ushort Build = 0x0DBB, BuildYear = 0x07CC;
    private const uint FileHistory = 0x06;

    // Positions are in SPRC, 4000ths of the chart's width or height ([MS-XLS] 2.2.3.13).
    private const int Sprc = 4000;

    // The size a chart takes when Excel never drew it: six inches by four, in twips.
    private const int DefaultWidth = 6 * 1440, DefaultHeight = 4 * 1440;

    // FixedPoint ([MS-OSHARED] 2.2.1.6): points times 65,536.
    private const int FixedPointOne = 65536;

    // Twips in a point.
    private const int TwipsPerPoint = 20;

    // The default palette's first colour: Excel 1.5's eight colours are the palette's first eight, in the same order
    // ([MS-XLS] 2.5.161, spec §16.4).
    private const int FirstPaletteColour = 8;

    // IcvChart's automatic line colour, and Icv's automatic text colour ([MS-XLS] 2.5.161, 2.5.162).
    private const ushort AutomaticLineColour = 0x004D, AutomaticTextColour = 0x004D;

    // BRAI's parts of a series (id) and kinds of data (rt) ([MS-XLS] 2.4.29).
    private const byte NamePart = 0, ValuesPart = 1, CategoriesPart = 2, BubblesPart = 3;
    private const byte AutomaticData = 0, LiteralData = 1, ReferenceData = 2;
    private const ushort UnlinkedFormat = 0x0001;

    // Series' data types ([MS-XLS] 2.4.252).
    private const ushort NumericData = 1, TextData = 3;

    // SIIndex's kinds of cached data ([MS-XLS] 2.4.253).
    private const ushort ValuesData = 1, CategoriesData = 2, BubbleData = 3;

    // DataFormat's point index for a whole series.
    private const ushort WholeSeries = 0xFFFF;

    // ObjectLink's objects ([MS-XLS] 2.4.182).
    private const ushort ChartTitleObject = 1, ValueAxisObject = 2, CategoryAxisObject = 3, DataObject = 4;

    // DefaultText's text kinds at the chart's level ([MS-XLS] 2.4.75).
    private const ushort UnscaledText = 2, ScaledText = 3;

    // Pos's position modes ([MS-XLS] 2.5.200).
    private const ushort ParentMode = 2, AbsoluteMode = 1, ChartMode = 5;

    // Text's flags ([MS-XLS] 2.4.324).
    private const ushort AutoColour = 0x0001, ShowValueText = 0x0004, AutoText = 0x0010, GeneratedText = 0x0020,
        AutoMode = 0x0080, ShowPercentText = 0x1000, ShowLabelText = 0x4000;

    // Text's alignments, background modes and stacked rotation.
    private const byte AlignNear = 1, AlignCentre = 2, AlignFar = 3;
    private const ushort Transparent = 1;
    private const ushort Stacked = 255;

    // Text's data label positions ([MS-XLS] 2.4.324): the default, outside the end, centred, and right.
    private const ushort AutomaticLabel = 0x0, OutsideEndLabel = 0x1, CentreLabel = 0x3, RightLabel = 0x8;

    // AttachedLabel's flags ([MS-XLS] 2.4.5).
    private const ushort ShowValue = 0x0001, ShowPercent = 0x0002, ShowLabel = 0x0010;

    // LineFormat's styles, weights and flags ([MS-XLS] 2.4.156).
    private const ushort SolidLine = 0, DashLine = 1, NoLine = 5, DarkGreyLine = 6, MediumGreyLine = 7, LightGreyLine = 8;
    private const short HairlineWeight = -1;
    private const ushort AxisOn = 0x0004, AutomaticColourFlag = 0x0008;

    // AreaFormat's fill patterns ([MS-XLS] 2.4.3).
    private const ushort NoFill = 0, SolidFill = 1;

    // MarkerFormat's markers and flags ([MS-XLS] 2.4.160), and the marker size, 5 points in twips.
    private const ushort NoMarker = 0, SquareMarker = 1, DiamondMarker = 2, TriangleMarker = 3, XMarker = 4,
        AsteriskMarker = 5, ShortBarMarker = 6;
    private const int MarkerSize = 100;

    // Frame's types and flags ([MS-XLS] 2.4.128).
    private const ushort PlainFrame = 0, ShadowFrame = 4, AutomaticFrame = 0x0003;

    // Tick's label positions and flags ([MS-XLS] 2.4.327).
    private const byte NoLabels = 0, LowLabels = 1, HighLabels = 2, NextToAxisLabels = 3;
    private const ushort AutomaticTickColour = 0x0001, AutomaticTickBackground = 0x0002;

    // ValueRange's flags ([MS-XLS] 2.4.341).
    private const ushort AutoMin = 0x01, AutoMax = 0x02, AutoMajor = 0x04, AutoMinor = 0x08, AutoCross = 0x10,
        LogScale = 0x20, Reversed = 0x40, MaxCrossValue = 0x80;

    // CatSerRange's flags ([MS-XLS] 2.4.39).
    private const ushort Between = 0x01, MaxCross = 0x02, ReverseCategories = 0x04;

    // AxcExt for an axis of categories: everything automatic, and not a date axis ([MS-XLS] 2.4.9).
    private const ushort AutomaticCategoryAxis = 0x00EF;

    // Bar's flags ([MS-XLS] 2.4.15), and Line's and Area's ([MS-XLS] 2.4.156, 2.4.3).
    private const ushort Transpose = 0x01, StackedFlag = 0x02, PercentFlag = 0x04;
    private const ushort LineStacked = 0x01, LinePercent = 0x02;

    // ChartFormat's varied flag ([MS-XLS] 2.4.48).
    private const ushort Varied = 0x0001;

    // CrtLine's lines ([MS-XLS] 2.4.68).
    private const ushort DropLines = 0, HiLoLines = 1;

    // Legend's flags ([MS-XLS] 2.4.152): automatic position, a bit that is always set, automatic x and y, one column.
    private const ushort AutomaticLegend = 0x000F, OneColumn = 0x0010;
    private const byte LegendSpacing = 1;

    // ShtProps: plot visible cells only, and the default plot area ([MS-XLS] 2.4.257); empty cells left as gaps.
    private const ushort SheetProperties = 0x001A;

    // The legend positions BIFF shares with Excel 1.x: bottom, corner, top and right (OOo §7, CHLEGEND).
    private const byte RightLegend = 3;

    // Window2's flags in a chart sheet: selected and shown ([MS-XLS] 2.4.346).
    private const ushort SelectedWindow = 0x0600;

    // The percentage format of a pie's percent labels (docs/Display.md).
    private const string PercentFormat = "0.00%";

    private readonly ChartDocument _document;
    private readonly IBiff8ChartWorkbook _workbook;
    private readonly List<ExcelExportIssue> _issues;
    private readonly ExcelVersion _version;
    private readonly int _width, _height;

    // The charts written, main first, and the series of each, in the order of the Series records.
    private readonly List<Chart> _charts = [];
    private readonly List<(Chart Chart, ChartSeries Series, int InChart)> _series = [];

    public Biff8ChartWriter(ChartDocument document, IBiff8ChartWorkbook workbook, List<ExcelExportIssue> issues)
    {
        _document = document;
        _workbook = workbook;
        _issues = issues;
        _version = document.NumberFormatSource?.Version == ExcelFormatVersion.Version18 ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        var area = document.MainChart.ChartArea.Box;
        (_width, _height) = area.Width > 0 && area.Height > 0 ? (area.Width, area.Height) : (DefaultWidth, DefaultHeight);

        var main = document.MainChart;
        _charts.Add(main);
        if (document.OverlayChart is { } overlay && !document.SeriesOf(overlay).IsEmpty)
        {
            if (main.Type == ChartType.Pie || overlay.Type == ChartType.Pie)
            {
                // A pie has no axes, so it cannot share a chart with another chart group.
                issues.Add(new ExcelExportIssue(ExcelExportIssueKind.ChartOverlayLeftOut, null, null));
            }
            else
            {
                _charts.Add(overlay);
            }
        }

        foreach (var chart in _charts)
        {
            var series = document.SeriesOf(chart);
            for (int i = 0; i < series.Length; i++)
            {
                _series.Add((chart, series[i], i));
            }

            foreach (var text in chart.Texts)
            {
                if (text.Kind is ChartTextKind.FreeText or ChartTextKind.Unattached)
                {
                    issues.Add(new ExcelExportIssue(ExcelExportIssueKind.ChartTextLeftOut, null, text.IsArrow ? "arrow" : text.Text));
                }
            }
        }
    }

    // Whether the overlay keeps axes of its own, as a secondary axis group.
    private bool OverlayHasOwnAxes => _charts.Count > 1
        && (!_charts[1].SharesValueAxisScale || (_charts[1].Type == ChartType.Scatter) != (_charts[0].Type == ChartType.Scatter));

    public void Write(Biff8RecordBuffer r, bool selected)
    {
        r.Record(Bof, [.. Le16(Biff8), .. Le16(ChartSubstream), .. Le16(Build), .. Le16(BuildYear), .. Le32(0), .. Le32(FileHistory)]);
        WritePageSetup(r);
        r.Record(Units, Le16(0));
        r.Record(ChartRecord, [.. Le32(0), .. Le32(0), .. Le32(FixedPoint(_width)), .. Le32(FixedPoint(_height))]);
        r.Record(Begin, []);
        r.Record(Scl, [.. Le16(1), .. Le16(1)]);
        r.Record(PlotGrowth, [.. Le32(FixedPointOne), .. Le32(FixedPointOne)]);
        WriteFrame(r, _document.MainChart.ChartArea);
        for (int i = 0; i < _series.Count; i++)
        {
            WriteSeries(r, i);
        }

        r.Record(ShtProps, [.. Le16(SheetProperties), 0, 0]);
        WriteDefaultText(r, UnscaledText);
        WriteDefaultText(r, ScaledText);
        r.Record(AxesUsed, Le16(OverlayHasOwnAxes ? 2 : 1));
        WriteAxisGroup(r, primary: true);
        if (OverlayHasOwnAxes)
        {
            WriteAxisGroup(r, primary: false);
        }

        if (Titled(FindText(_document.MainChart, ChartTextKind.ChartTitle)) is { } title)
        {
            WriteLabel(r, title, TextOf(title), (ChartTitleObject, 0, 0));
        }
        else if (_document.AutomaticTitle is { } automatic)
        {
            // Excel 1.x titles a chart of one series with its name, in its automatic title font.
            r.Record(Text, TextRecord(AlignCentre, AlignCentre, null, default, AutoMode, AutomaticLabel, 0));
            r.Record(Begin, []);
            r.Record(Pos, PosRecord(ParentMode, ParentMode, default));
            r.Record(FontX, Le16(_workbook.Font(ChartDocument.AutomaticTitleFont)));
            WriteBrai(r, NamePart, LiteralData, null, []);
            WriteSeriesText(r, automatic);
            r.Record(ObjectLink, [.. Le16(ChartTitleObject), .. Le16(0), .. Le16(0)]);
            r.Record(End, []);
        }

        WriteDataLabelTexts(r);
        r.Record(End, []);
        WriteSeriesData(r);
        r.Record(Window2, [.. Le16(selected ? SelectedWindow : 0), .. new byte[8]]);
        r.Record(Eof, []);
    }

    private void WritePageSetup(Biff8RecordBuffer r)
    {
        var setup = _document.PageSetup ?? ChartPageSetup.CreateDefault();
        r.Record(Header, HeaderFooterRecord(HeaderFooter.Convert(setup.Header)));
        r.Record(Footer, HeaderFooterRecord(HeaderFooter.Convert(setup.Footer)));
        r.Record(HCenter, Le16(0));
        r.Record(VCenter, Le16(0));
        // Excel 1.x keeps the left and top margins and the printed size; BIFF the four margins.
        r.Record(LeftMargin, Le64(setup.LeftMargin));
        r.Record(RightMargin, Le64(setup.LeftMargin));
        r.Record(TopMargin, Le64(setup.TopMargin));
        r.Record(BottomMargin, Le64(setup.TopMargin));
        // No printer settings: paper, scale, first page, fit width and height, the no-printer flag, resolutions,
        // header and footer margins and copies ([MS-XLS] 2.4.257).
        const ushort NoPrinter = 0x0004;
        r.Record(Setup, [.. Le16(0), .. Le16(100), .. Le16(1), .. Le16(1), .. Le16(1), .. Le16(NoPrinter), .. Le16(0), .. Le16(0),
            .. Le64(0.5), .. Le64(0.5), .. Le16(1)]);
        // Fit to Page fills the page; otherwise the chart prints at its size on screen ([MS-XLS] 2.4.203).
        r.Record(PrintSize, Le16(setup.FitToPage ? 1 : 3));
    }

    private static byte[] HeaderFooterRecord(string text)
    {
        if (text.Length == 0)
        {
            return [];
        }

        var record = new List<byte>();
        LongString(record, text.Length > 255 ? text[..255] : text);
        return [.. record];
    }

    private static int FixedPoint(int twips) => (int)((long)twips * FixedPointOne / TwipsPerPoint);

    // A box measured in twips up from the chart's bottom, as SPRC from the chart's top left.
    private (int X, int Y, int Width, int Height) Place(ChartBox box)
    {
        if (box.Width <= 0 || box.Height <= 0)
        {
            return default;
        }

        return (Scale(box.Left, _width), Scale(_height - box.Top - box.Height, _height), Scale(box.Width, _width), Scale(box.Height, _height));

        static int Scale(int twips, int whole) => Math.Clamp((int)Math.Round(twips * (double)Sprc / whole), 0, short.MaxValue);
    }

    private void WriteFrame(Biff8RecordBuffer r, ChartAreaFormat area)
    {
        r.Record(Frame, [.. Le16(area.HasShadow ? ShadowFrame : PlainFrame), .. Le16(AutomaticFrame)]);
        r.Record(Begin, []);
        r.Record(LineFormat, LineFormatRecord(area.Border.Pattern, area.Border.Color, area.Border.Weight));
        var fore = area.ForegroundColor;
        r.Record(AreaFormat, AreaFormatRecord(area.BackgroundPattern, fore, area.BackgroundColor == fore ? ExcelColor.White : area.BackgroundColor));
        r.Record(End, []);
    }

    // A series: its name, values, categories and bubble sizes, its format and its points' formats, and its chart group.
    private void WriteSeries(Biff8RecordBuffer r, int index)
    {
        var (chart, series, inChart) = _series[index];
        bool text = series.SeriesType == ChartSeriesType.Text;
        int categories = text ? series.CategoryTexts.Count : series.CategoryValues.Count;
        r.Record(Series, [.. Le16(text ? TextData : NumericData), .. Le16(NumericData), .. Le16(categories),
            .. Le16(series.Values.Count), .. Le16(NumericData), .. Le16(0)]);
        r.Record(Begin, []);

        // The name: the series' text, or none.
        WriteBrai(r, NamePart, LiteralData, null, []);
        if (series.Name.Length > 0)
        {
            WriteSeriesText(r, series.Name);
        }

        var version = _document.OpenedVersion;
        ushort valueFormat = _workbook.NumberFormat(FormatCode(series.GetValueFormat(version)));
        var valuesReference = series.GetValuesHeldAs(version) == ChartReferenceKind.Formula && series.TryGetValuesRange(out var values)
            ? AreaToken(series, values) : null;
        WriteBrai(r, ValuesPart, valuesReference is null ? LiteralData : ReferenceData, valueFormat, valuesReference ?? []);

        var categoriesKind = series.GetCategoriesHeldAs(version);
        if (categoriesKind == ChartReferenceKind.None || categories == 0)
        {
            WriteBrai(r, CategoriesPart, AutomaticData, null, []);
        }
        else
        {
            var categoriesReference = categoriesKind == ChartReferenceKind.Formula && series.TryGetCategoriesRange(out var range)
                ? AreaToken(series, range) : null;
            ushort? categoryFormat = text ? null : _workbook.NumberFormat(FormatCode(series.GetCategoryFormat(version)));
            WriteBrai(r, CategoriesPart, categoriesReference is null ? LiteralData : ReferenceData, categoryFormat, categoriesReference ?? []);
        }

        WriteBrai(r, BubblesPart, LiteralData, null, []);
        WriteSeriesFormats(r, chart, series, inChart, index);
        r.Record(SerToCrt, Le16(_charts.IndexOf(chart)));
        r.Record(End, []);
    }

    // A BRAI record: a part of a series, its kind, its number format when it has one of its own, and its formula.
    private static void WriteBrai(Biff8RecordBuffer r, byte part, byte kind, ushort? format, byte[] formula)
    {
        r.Record(Brai, [part, kind, .. Le16(format is null ? 0 : UnlinkedFormat), .. Le16(format ?? 0), .. Le16(formula.Length), .. formula]);
    }

    private static void WriteSeriesText(Biff8RecordBuffer r, string text)
    {
        var record = new List<byte>();
        record.AddRange(Le16(0));
        string kept = text.Length > byte.MaxValue ? text[..byte.MaxValue] : text;
        record.Add((byte)kept.Length);
        Biff8FormulaWriter.ShortString(record, kept);
        r.Record(SeriesText, [.. record]);
    }

    // A reference to a series' cells in its source document: tArea3d, as a series formula's references are
    // ([MS-XLS] 2.5.198.28), or null when the workbook cannot refer to the document.
    private byte[]? AreaToken(ChartSeries series, ExcelRange range)
    {
        string document = series.GetSourceDocument(_document.OpenedVersion);
        if (document.Length == 0 || _workbook.SheetFor(document) is not { } sheet)
        {
            return null;
        }

        const byte Area3d = 0x3B;
        return [Area3d, .. Le16(sheet), .. Le16(range.FirstRow), .. Le16(range.LastRow), .. Le16(range.FirstColumn), .. Le16(range.LastColumn)];
    }

    // The series' format, and in a chart that varies by point each point's, with data labels where the chart has them.
    private void WriteSeriesFormats(Biff8RecordBuffer r, Chart chart, ChartSeries series, int inChart, int index)
    {
        bool byPoint = ChartAutomaticFormat.VariesByPoint(_document, chart);
        var format = ChartAutomaticFormat.FormatOf(chart, byPoint ? 0 : inChart);
        int automatic = ChartAutomaticFormat.Index(_document, chart, inChart);
        var (seriesLabels, pointLabels) = Labels(chart);

        r.Record(DataFormat, [.. Le16(WholeSeries), .. Le16(index), .. Le16(index), .. Le16(0)]);
        r.Record(Begin, []);
        switch (chart.Type)
        {
            case ChartType.Line or ChartType.Scatter:
                var (line, lineColour) = ChartAutomaticFormat.SeriesLine(_document, chart, format, automatic);
                r.Record(LineFormat, LineFormatRecord(line, lineColour, format.Line.Weight));
                r.Record(AreaFormat, AreaFormatRecord(ChartPattern.None, ExcelColor.Black, ExcelColor.White));
                r.Record(PieFormat, Le16(0));
                r.Record(MarkerFormat, MarkerFormatRecord(ChartAutomaticFormat.Marker(chart, format, automatic)));
                break;
            default:
                var (border, borderColour) = ChartAutomaticFormat.Border(format);
                r.Record(LineFormat, LineFormatRecord(border, borderColour, format.Line.Weight));
                var (fill, fore, back) = byPoint ? (ChartPattern.None, ExcelColor.Black, ExcelColor.White) : ChartAutomaticFormat.Fill(chart, format, automatic);
                r.Record(AreaFormat, AreaFormatRecord(fill, fore, back));
                r.Record(PieFormat, Le16(0));
                break;
        }

        // Series labels show a pie slice's category, an area's series name and other charts' values; point labels
        // show the values (docs/Display.md, "Data labels").
        ushort labels = seriesLabels
            ? chart.Type is ChartType.Pie or ChartType.Area ? ShowLabel : ShowValue
            : pointLabels ? ShowValue : (ushort)0;
        if (labels != 0)
        {
            r.Record(AttachedLabel, Le16(labels));
        }

        r.Record(End, []);

        if (ChartAutomaticFormat.PointsHaveOwnFormats(_document, chart))
        {
            // Each point after the first with a format of its own: its marker and the line to it.
            for (int point = 1; point < series.PointCount; point++)
            {
                if (!ChartAutomaticFormat.HasOwnFormat(chart, point))
                {
                    continue;
                }

                var pointFormat = ChartAutomaticFormat.FormatOf(chart, point);
                r.Record(DataFormat, [.. Le16(point), .. Le16(index), .. Le16(index), .. Le16(0)]);
                r.Record(Begin, []);
                var (pointLine, pointLineColour) = ChartAutomaticFormat.SeriesLine(_document, chart, pointFormat, automatic);
                r.Record(LineFormat, LineFormatRecord(pointLine, pointLineColour, pointFormat.Line.Weight));
                r.Record(AreaFormat, AreaFormatRecord(ChartPattern.None, ExcelColor.Black, ExcelColor.White));
                r.Record(PieFormat, Le16(0));
                r.Record(MarkerFormat, MarkerFormatRecord(ChartAutomaticFormat.Marker(chart, pointFormat, automatic)));
                r.Record(End, []);
            }
        }

        if (!ChartAutomaticFormat.WritesPointFormats(_document, chart))
        {
            return;
        }

        for (int point = 0; point < series.PointCount; point++)
        {
            var pointFormat = ChartAutomaticFormat.FormatOf(chart, point);
            r.Record(DataFormat, [.. Le16(point), .. Le16(index), .. Le16(index), .. Le16(0)]);
            r.Record(Begin, []);
            var (border, borderColour) = ChartAutomaticFormat.Border(pointFormat);
            r.Record(LineFormat, LineFormatRecord(border, borderColour, pointFormat.Line.Weight));
            var (fill, fore, back) = ChartAutomaticFormat.Fill(chart, pointFormat, point);
            r.Record(AreaFormat, AreaFormatRecord(fill, fore, back));
            r.Record(PieFormat, Le16(chart.Type == ChartType.Pie ? pointFormat.Explosion : 0));
            if (chart.Type == ChartType.Pie && pointLabels && pointFormat.PercentLabels)
            {
                r.Record(AttachedLabel, Le16(ShowPercent));
            }

            r.Record(End, []);
        }
    }

    // Whether a chart has series labels or, failing those, point labels: its default series format decides.
    private static (bool Series, bool Points) Labels(Chart chart)
    {
        var defaults = chart.DefaultSeriesFormat;
        return (defaults.SeriesLabel, !defaults.SeriesLabel && defaults.PointLabels);
    }

    // The text a chart's default text formats apply to, in the main chart's axis font.
    private void WriteDefaultText(Biff8RecordBuffer r, ushort kind)
    {
        r.Record(DefaultText, Le16(kind));
        var axis = _document.MainChart.CategoryAxis;
        r.Record(Text, TextRecord(AlignCentre, AlignCentre, null, default, AutoText | GeneratedText | AutoMode, AutomaticLabel, 0));
        r.Record(Begin, []);
        r.Record(Pos, PosRecord(ParentMode, ParentMode, default));
        r.Record(FontX, Le16(_workbook.Font(_document.GetLabelFont(axis))));
        WriteBrai(r, NamePart, LiteralData, null, []);
        r.Record(End, []);
    }

    // An axis group: the main chart's axes, plot area and chart groups, or the overlay's own axes and chart group.
    private void WriteAxisGroup(Biff8RecordBuffer r, bool primary)
    {
        var chart = primary ? _charts[0] : _charts[1];
        r.Record(AxisParent, [.. Le16(primary ? 0 : 1), .. new byte[16]]);
        r.Record(Begin, []);
        var plot = Place(_document.MainChart.PlotArea.Box);
        r.Record(Pos, PosRecord(ParentMode, ParentMode, plot));
        if (chart.Type != ChartType.Pie)
        {
            WriteAxes(r, chart);
            if (Titled(FindText(chart, ChartTextKind.CategoryAxisTitle)) is { } categoryTitle)
            {
                WriteLabel(r, categoryTitle, TextOf(categoryTitle), (CategoryAxisObject, 0, 0));
            }

            if (Titled(FindText(chart, ChartTextKind.ValueAxisTitle)) is { } valueTitle)
            {
                WriteLabel(r, valueTitle, TextOf(valueTitle), (ValueAxisObject, 0, 0));
            }

            if (primary)
            {
                r.Record(PlotArea, []);
                WriteFrame(r, chart.PlotArea);
            }
        }

        WriteChartGroup(r, chart, 0);
        if (primary && _charts.Count > 1 && !OverlayHasOwnAxes)
        {
            WriteChartGroup(r, _charts[1], 1);
        }

        r.Record(End, []);
    }

    private void WriteAxes(Biff8RecordBuffer r, Chart chart)
    {
        bool scatter = chart.Type == ChartType.Scatter;
        var series = _document.SeriesOf(chart);
        var version = _document.OpenedVersion;

        // The category axis, or a scatter chart's X axis.
        r.Record(Axis, [.. Le16(0), .. new byte[16]]);
        r.Record(Begin, []);
        if (scatter)
        {
            r.Record(ValueRange, ValueRangeRecord(chart.XScale, crossesAtMaximum: false));
        }
        else
        {
            ushort flags = (ushort)((chart.Type == ChartType.ColumnOrBar || chart.ValueAxisCrossesBetweenCategories ? Between : 0)
                | (chart.ValueAxisCrossesAtMaximumCategory ? MaxCross : 0) | (chart.CategoriesInReverseOrder ? ReverseCategories : 0));
            r.Record(CatSerRange, [.. Le16(Math.Max((int)chart.ValueAxisCrossesAtCategory, 1)), .. Le16(Math.Max((int)chart.CategoriesBetweenTickLabels, 1)),
                .. Le16(1), .. Le16(flags)]);
            r.Record(AxcExt, [.. Le16(0), .. Le16(0), .. Le16(1), .. Le16(0), .. Le16(1), .. Le16(0), .. Le16(0), .. Le16(0), .. Le16(AutomaticCategoryAxis)]);
        }

        string? categoryFormat = series.IsEmpty || !scatter && series[0].SeriesType == ChartSeriesType.Text
            ? null : FormatCode(series[0].GetCategoryFormat(version));
        WriteAxisParts(r, chart.CategoryAxis, categoryFormat);
        r.Record(End, []);

        // The value axis.
        r.Record(Axis, [.. Le16(1), .. new byte[16]]);
        r.Record(Begin, []);
        r.Record(ValueRange, ValueRangeRecord(chart.ValueScale, crossesAtMaximum: false));
        WriteAxisParts(r, chart.ValueAxis, series.IsEmpty ? null : FormatCode(series[0].GetValueFormat(version)));
        r.Record(End, []);
    }

    // An axis's number format, ticks and labels, font, line and gridlines. Chart > Axes hides an axis by clearing its
    // line's pattern (spec §16.5), which hides its ticks and labels too.
    private void WriteAxisParts(Biff8RecordBuffer r, ChartAxis axis, string? formatCode)
    {
        if (formatCode is not null)
        {
            r.Record(IFmtRecord, Le16(_workbook.NumberFormat(formatCode)));
        }

        bool shown = axis.Line.Pattern != ChartPattern.None;
        var descriptor = axis.Font;
        bool automatic = TextColour(descriptor) is null;
        var colour = TextColour(descriptor) ?? ExcelColor.Black;
        byte labels = !shown ? NoLabels : axis.TickLabelPosition switch
        {
            TickLabelPosition.None => NoLabels,
            TickLabelPosition.Low => LowLabels,
            TickLabelPosition.High => HighLabels,
            _ => NextToAxisLabels,
        };
        r.Record(Tick, [shown ? (byte)axis.MajorTickMarks : (byte)0, shown ? (byte)axis.MinorTickMarks : (byte)0, labels, (byte)Transparent,
            .. Rgb(colour), .. new byte[16], .. Le16((ushort)(AutomaticTickBackground | (automatic ? AutomaticTickColour : 0))),
            .. Le16(automatic ? AutomaticTextColour : FirstPaletteColour + (int)colour), .. Le16(0)]);
        r.Record(FontX, Le16(_workbook.Font(_document.GetLabelFont(axis))));
        r.Record(AxisLine, Le16(0));
        r.Record(LineFormat, LineFormatRecord(axis.Line.Pattern, axis.Line.Color, axis.Line.Weight, axisLine: true));
        if (axis.MajorGridlines.Pattern != ChartPattern.None)
        {
            r.Record(AxisLine, Le16(1));
            r.Record(LineFormat, LineFormatRecord(axis.MajorGridlines.Pattern, axis.MajorGridlines.Color, axis.MajorGridlines.Weight));
        }

        if (axis.MinorGridlines.Pattern != ChartPattern.None)
        {
            r.Record(AxisLine, Le16(2));
            r.Record(LineFormat, LineFormatRecord(axis.MinorGridlines.Pattern, axis.MinorGridlines.Color, axis.MinorGridlines.Weight));
        }
    }

    // A scale. A logarithmic scale's values are exponents of ten in BIFF as in Excel 1.x (spec §16.5), as Excel 2.2
    // writes them. With no scale, everything is automatic.
    private static byte[] ValueRangeRecord(ChartScale? scale, bool crossesAtMaximum)
    {
        if (scale is null)
        {
            return [.. new byte[40], .. Le16(AutoMin | AutoMax | AutoMajor | AutoMinor | AutoCross)];
        }

        ushort flags = (ushort)((scale.AutomaticMinimum ? AutoMin : 0) | (scale.AutomaticMaximum ? AutoMax : 0)
            | (scale.AutomaticMajorUnit ? AutoMajor : 0) | (scale.AutomaticMinorUnit ? AutoMinor : 0)
            | (scale.AutomaticCrossesAt ? AutoCross : 0) | (scale.IsLogarithmic ? LogScale : 0) | (scale.ValuesInReverseOrder ? Reversed : 0)
            | (crossesAtMaximum ? MaxCrossValue : 0));
        return [.. Le64(scale.Minimum), .. Le64(scale.Maximum), .. Le64(scale.MajorUnit), .. Le64(scale.MinorUnit),
            .. Le64(scale.CrossesAt), .. Le16(flags)];
    }

    // A chart group: its type, the overlay's series, the legend, drop and hi-lo lines.
    private void WriteChartGroup(Biff8RecordBuffer r, Chart chart, int order)
    {
        bool byPoint = ChartAutomaticFormat.VariesByPoint(_document, chart);
        r.Record(ChartFormat, [.. new byte[16], .. Le16(byPoint ? Varied : 0), .. Le16(order)]);
        r.Record(Begin, []);
        // Bar's flags put stacked and 100% after transposed; Line's and Area's start with them.
        ushort stacking = (ushort)((chart.IsStacked || chart.IsPercent ? StackedFlag : 0) | (chart.IsPercent ? PercentFlag : 0));
        ushort lineStacking = (ushort)((chart.IsStacked || chart.IsPercent ? LineStacked : 0) | (chart.IsPercent ? LinePercent : 0));
        switch (chart.Type)
        {
            case ChartType.ColumnOrBar:
                // Cluster spacing is the gap between clusters as a percentage of a bar's width, as pcGap is; a stacked
                // chart's bars overlap fully.
                short overlap = chart.IsStacked || chart.IsPercent ? (short)100 : (short)Math.Clamp((int)chart.Overlap, -100, 100);
                r.Record(Bar, [.. Le16(unchecked((ushort)overlap)), .. Le16(Math.Clamp((int)chart.ClusterSpacing, 0, 500)),
                    .. Le16((ushort)((chart.IsBar ? Transpose : 0) | stacking))]);
                break;
            case ChartType.Line:
                r.Record(Line, Le16(lineStacking));
                break;
            case ChartType.Area:
                r.Record(Area, Le16(lineStacking));
                break;
            case ChartType.Pie:
                // Excel 1.x measures the first slice's angle from 12 o'clock clockwise, as anStart does.
                r.Record(Pie, [.. Le16((chart.FirstSliceAngle % 360 + 360) % 360), .. Le16(0), .. Le16(0)]);
                break;
            default:
                r.Record(Scatter, [.. Le16(100), .. Le16(1), .. Le16(0)]);
                break;
        }

        r.Record(CrtLink, new byte[10]);
        if (order > 0)
        {
            var list = new List<byte>();
            var series = _document.SeriesOf(chart);
            list.AddRange(Le16(series.Length));
            for (int i = 0; i < _series.Count; i++)
            {
                if (_series[i].Chart == chart)
                {
                    list.AddRange(Le16(i + 1));
                }
            }

            r.Record(SeriesList, [.. list]);
        }

        if (order == 0 && chart.HasLegend)
        {
            WriteLegend(r, chart);
        }

        if (chart.Type is ChartType.Line or ChartType.Area && chart.DropLines.Pattern != ChartPattern.None)
        {
            r.Record(CrtLine, Le16(DropLines));
            r.Record(LineFormat, LineFormatRecord(chart.DropLines.Pattern, chart.DropLines.Color, chart.DropLines.Weight));
        }

        if (chart.Type == ChartType.Line && chart.HiLoLines.Pattern != ChartPattern.None)
        {
            r.Record(CrtLine, Le16(HiLoLines));
            r.Record(LineFormat, LineFormatRecord(chart.HiLoLines.Pattern, chart.HiLoLines.Color, chart.HiLoLines.Weight));
        }

        r.Record(End, []);
    }

    private void WriteLegend(Biff8RecordBuffer r, Chart chart)
    {
        var place = Place(chart.LegendArea.Box);
        byte position = (byte)chart.LegendPosition;
        r.Record(Legend, [.. Le32(place.X), .. Le32(place.Y), .. Le32(place.Width), .. Le32(place.Height), position, LegendSpacing,
            .. Le16(AutomaticLegend | (position == RightLegend ? OneColumn : 0))]);
        r.Record(Begin, []);
        var box = chart.LegendArea.Box;
        r.Record(Pos, PosRecord(ChartMode, AbsoluteMode, (place.X, place.Y, box.Width / TwipsPerPoint, box.Height / TwipsPerPoint)));
        var font = chart.GetLegendFont(_document.OpenedVersion);
        r.Record(Text, TextRecord(AlignCentre, AlignCentre, TextColour(chart.LegendFont), default, AutoText | GeneratedText | AutoMode, AutomaticLabel, 0));
        r.Record(Begin, []);
        r.Record(Pos, PosRecord(ParentMode, ParentMode, default));
        r.Record(FontX, Le16(_workbook.Font(font)));
        WriteBrai(r, NamePart, LiteralData, null, []);
        r.Record(End, []);
        WriteFrame(r, chart.LegendArea);
        r.Record(End, []);
    }

    // A title or a data label with text of its own: its alignment, colour, font, text, frame and the object it
    // belongs to.
    private void WriteLabel(Biff8RecordBuffer r, ChartText text, string content, (ushort Object, int Series, int Point) link)
    {
        byte horizontal = text.HorizontalAlignment switch
        {
            ChartHorizontalAlignment.Left => AlignNear,
            ChartHorizontalAlignment.Right => AlignFar,
            _ => AlignCentre,
        };
        byte vertical = text.VerticalAlignment switch
        {
            ChartVerticalAlignment.Top => AlignNear,
            ChartVerticalAlignment.Bottom => AlignFar,
            _ => AlignCentre,
        };
        var place = Place(text.Area.Box);
        r.Record(Text, TextRecord(horizontal, vertical, TextColour(text.Font), place, AutoMode,
            link.Object == DataObject ? LabelPosition(text.Kind == ChartTextKind.DataLabel ? ChartOf(text) : null) : AutomaticLabel,
            text.IsVertical ? Stacked : (ushort)0));
        r.Record(Begin, []);
        r.Record(Pos, PosRecord(ParentMode, ParentMode, default));
        r.Record(FontX, Le16(_workbook.Font(text.GetFont())));
        WriteBrai(r, NamePart, LiteralData, null, []);
        if (content.Length > 0)
        {
            WriteSeriesText(r, content);
        }

        WriteFrame(r, text.Area);
        r.Record(ObjectLink, [.. Le16(link.Object), .. Le16(link.Series), .. Le16(link.Point)]);
        r.Record(End, []);
    }

    private Chart? ChartOf(ChartText text)
    {
        foreach (var chart in _charts)
        {
            if (chart.Texts.Contains(text))
            {
                return chart;
            }
        }

        return null;
    }

    // The data labels' text: for each series with labels, one in its chart's label font, and a label of a point
    // that has text of its own.
    private void WriteDataLabelTexts(Biff8RecordBuffer r)
    {
        for (int index = 0; index < _series.Count; index++)
        {
            var (chart, series, inChart) = _series[index];
            var (seriesLabels, pointLabels) = Labels(chart);
            if (seriesLabels || pointLabels)
            {
                var template = seriesLabels ? chart.SeriesLabelTemplate : chart.PointLabelTemplate;
                ushort show = seriesLabels
                    ? chart.Type is ChartType.Pie or ChartType.Area ? ShowLabelText : ShowValueText
                    : ShowValueText;
                r.Record(Text, TextRecord(AlignCentre, AlignCentre, TextColour(template.Font), default, (ushort)(AutoText | AutoMode | show),
                    LabelPosition(chart), 0));
                r.Record(Begin, []);
                r.Record(Pos, PosRecord(ParentMode, ParentMode, default));
                r.Record(FontX, Le16(_workbook.Font(template.GetFont())));
                WriteBrai(r, NamePart, LiteralData, _workbook.NumberFormat(FormatCode(series.GetValueFormat(_document.OpenedVersion))), []);
                r.Record(ObjectLink, [.. Le16(DataObject), .. Le16(index), .. Le16(WholeSeries)]);
                r.Record(End, []);

                if (chart.Type == ChartType.Pie && pointLabels)
                {
                    // A slice whose format asks for a percentage shows it, in two decimal places.
                    for (int point = 0; point < series.PointCount; point++)
                    {
                        if (ChartAutomaticFormat.FormatOf(chart, point).PercentLabels)
                        {
                            r.Record(Text, TextRecord(AlignCentre, AlignCentre, TextColour(template.Font), default,
                                AutoText | AutoMode | ShowPercentText, LabelPosition(chart), 0));
                            r.Record(Begin, []);
                            r.Record(Pos, PosRecord(ParentMode, ParentMode, default));
                            r.Record(FontX, Le16(_workbook.Font(template.GetFont())));
                            WriteBrai(r, NamePart, LiteralData, _workbook.NumberFormat(PercentFormat), []);
                            r.Record(ObjectLink, [.. Le16(DataObject), .. Le16(index), .. Le16(point)]);
                            r.Record(End, []);
                        }
                    }
                }
            }

            foreach (var text in chart.Texts)
            {
                if (text.Kind == ChartTextKind.DataLabel && text.SeriesNumber == inChart + 1 && !text.IsAutomaticText && text.Text is { Length: > 0 }
                    && text.PointNumber is > 0 and not byte.MaxValue && text.PointNumber <= series.PointCount)
                {
                    WriteLabel(r, text, text.Text, (DataObject, index, text.PointNumber - 1));
                }
            }
        }
    }

    // Where Excel 1.x puts a label (docs/Display.md): outside a pie slice, beyond a column's or bar's end, centred on
    // its part in a stacked chart, and right of a line or scatter point. An area's label has no position to give.
    private static ushort LabelPosition(Chart? chart) => chart?.Type switch
    {
        ChartType.Pie => OutsideEndLabel,
        ChartType.ColumnOrBar => chart.IsStacked || chart.IsPercent ? CentreLabel : OutsideEndLabel,
        ChartType.Line or ChartType.Scatter => RightLabel,
        _ => AutomaticLabel,
    };

    // A Text record: alignments, transparent background, colour (null for automatic), place, flags, data label
    // position and rotation ([MS-XLS] 2.4.324).
    private static byte[] TextRecord(byte horizontal, byte vertical, ExcelColor? colour, (int X, int Y, int Width, int Height) place,
        ushort flags, ushort labelPosition, ushort rotation)
    {
        var shown = colour ?? ExcelColor.Black;
        return [horizontal, vertical, .. Le16(Transparent), .. Rgb(shown), .. Le32(place.X), .. Le32(place.Y), .. Le32(place.Width),
            .. Le32(place.Height), .. Le16((ushort)(flags | (colour is null ? AutoColour : 0))),
            .. Le16(colour is null ? AutomaticTextColour : FirstPaletteColour + (int)shown), .. Le16(labelPosition), .. Le16(rotation)];
    }

    private static byte[] PosRecord(ushort topLeft, ushort bottomRight, (int X, int Y, int Width, int Height) place)
        => [.. Le16(topLeft), .. Le16(bottomRight), .. Le16(place.X), .. Le16(0), .. Le16(place.Y), .. Le16(0),
            .. Le16(place.Width), .. Le16(0), .. Le16(place.Height), .. Le16(0)];

    // A font descriptor's colour when it is not automatic: Excel 1.5's colour, unless it is black (spec §16.4).
    private static ExcelColor? TextColour(ChartFontDescriptor descriptor)
        => !descriptor.AutomaticColor && descriptor.Color != ExcelColor.Black ? descriptor.Color : null;

    // A line: its style, the weight Excel 1.x gives it (a hairline is BIFF's narrow line, medium and thick the next
    // two), and its colour. The grey patterns are BIFF's grey lines, and the striped ones dashed lines, as Excel 2.2
    // converts them; white is a solid white line.
    private static byte[] LineFormatRecord(ChartPattern pattern, ExcelColor colour, ChartLineWeight weight, bool axisLine = false)
    {
        if (pattern == ChartPattern.None)
        {
            return [.. Rgb(ExcelColor.Black), .. Le16(NoLine), .. Le16(unchecked((ushort)HairlineWeight)), .. Le16(AutomaticColourFlag), .. Le16(AutomaticLineColour)];
        }

        ushort style = pattern switch
        {
            ChartPattern.DarkGray => DarkGreyLine,
            ChartPattern.Gray => MediumGreyLine,
            ChartPattern.LightGray => LightGreyLine,
            ChartPattern.Solid or ChartPattern.White => SolidLine,
            _ => DashLine,
        };
        var shown = pattern == ChartPattern.White ? ExcelColor.White : colour;
        short width = weight switch
        {
            ChartLineWeight.Medium => 1,
            ChartLineWeight.Thick => 2,
            _ => 0,
        };
        return [.. Rgb(shown), .. Le16(style), .. Le16(unchecked((ushort)width)), .. Le16(axisLine ? AxisOn : 0), .. Le16(FirstPaletteColour + (int)shown)];
    }

    // A fill: none, solid, or the BIFF pattern nearest the Mac's 8 by 8 pattern ([MS-XLS] 2.4.3, spec §16.4).
    private static byte[] AreaFormatRecord(ChartPattern pattern, ExcelColor fore, ExcelColor back)
    {
        ushort fill = pattern switch
        {
            ChartPattern.None => NoFill,
            ChartPattern.Solid or ChartPattern.White => SolidFill,
            ChartPattern.DarkGray => 0x03,
            ChartPattern.Gray => 0x02,
            ChartPattern.LightGray => 0x04,
            ChartPattern.HorizontalStripes => 0x05,
            ChartPattern.VerticalStripes => 0x06,
            ChartPattern.DiagonalDown => 0x07,
            ChartPattern.DiagonalUp => 0x08,
            ChartPattern.Grid => 0x0F,
            ChartPattern.DiagonalGrid => 0x10,
            ChartPattern.ThickDiagonalUp => 0x08,
            ChartPattern.ThinDiagonalUp => 0x0E,
            ChartPattern.ThickDiagonalDown => 0x07,
            ChartPattern.ThinDiagonalDown => 0x0D,
            _ => 0x02,
        };
        if (pattern == ChartPattern.White)
        {
            fore = back;
        }

        return [.. Rgb(fore), .. Rgb(back), .. Le16(fill), .. Le16(0), .. Le16(FirstPaletteColour + (int)fore), .. Le16(FirstPaletteColour + (int)back)];
    }

    // A marker: BIFF's shape nearest Excel 1.x's, five points across, its outline in its colour and its inside in its
    // mask's colour, or for a filled marker its colour too.
    private static byte[] MarkerFormatRecord((ChartMarker Marker, ExcelColor Fore, ExcelColor Back) marker)
    {
        ushort shape = marker.Marker switch
        {
            ChartMarker.None => NoMarker,
            ChartMarker.FilledDiamond or ChartMarker.Diamond => DiamondMarker,
            ChartMarker.FilledSquare or ChartMarker.Square => SquareMarker,
            ChartMarker.FilledTriangle or ChartMarker.Triangle => TriangleMarker,
            ChartMarker.X => XMarker,
            ChartMarker.Asterisk => AsteriskMarker,
            _ => ShortBarMarker,
        };
        var inside = ChartAutomaticFormat.IsFilled(marker.Marker) ? marker.Fore : marker.Back;
        return [.. Rgb(marker.Fore), .. Rgb(inside), .. Le16(shape), .. Le16(0),
            .. Le16(FirstPaletteColour + (int)marker.Fore), .. Le16(FirstPaletteColour + (int)inside), .. Le32(MarkerSize)];
    }

    // The colour as the default palette holds it: Excel 1.5's eight colours as pure red, green and blue, as Excel 2.2
    // writes them.
    private static byte[] Rgb(ExcelColor colour) => colour switch
    {
        ExcelColor.White => [0xFF, 0xFF, 0xFF, 0],
        ExcelColor.Red => [0xFF, 0, 0, 0],
        ExcelColor.Green => [0, 0xFF, 0, 0],
        ExcelColor.Blue => [0, 0, 0xFF, 0],
        ExcelColor.Yellow => [0xFF, 0xFF, 0, 0],
        ExcelColor.Magenta => [0xFF, 0, 0xFF, 0],
        ExcelColor.Cyan => [0, 0xFF, 0xFF, 0],
        _ => [0, 0, 0, 0],
    };

    // The values the chart file holds, as the chart sheet's cache: each series' values, then its categories, in the
    // series' column ([MS-XLS] 2.1.7.20.1, SERIESDATA).
    private void WriteSeriesData(Biff8RecordBuffer r)
    {
        int rows = 0;
        foreach (var (_, series, _) in _series)
        {
            rows = Math.Max(rows, Math.Max(series.Values.Count, Math.Max(series.CategoryValues.Count, series.CategoryTexts.Count)));
        }

        r.Record(Dimensions, [.. Le32(0), .. Le32(rows), .. Le16(0), .. Le16(_series.Count), .. Le16(0)]);
        ushort xf = _workbook.CellXf;
        r.Record(SIIndex, Le16(ValuesData));
        for (int column = 0; column < _series.Count; column++)
        {
            var values = _series[column].Series.Values;
            for (int row = 0; row < values.Count; row++)
            {
                r.Record(Number, [.. Le16(row), .. Le16(column), .. Le16(xf), .. Le64(values[row].ToDouble())]);
            }
        }

        r.Record(SIIndex, Le16(CategoriesData));
        for (int column = 0; column < _series.Count; column++)
        {
            var series = _series[column].Series;
            if (series.SeriesType == ChartSeriesType.Text)
            {
                for (int row = 0; row < series.CategoryTexts.Count; row++)
                {
                    var record = new List<byte>();
                    record.AddRange(Le16(row));
                    record.AddRange(Le16(column));
                    record.AddRange(Le16(xf));
                    string text = series.CategoryTexts[row];
                    LongString(record, text.Length > byte.MaxValue ? text[..byte.MaxValue] : text);
                    r.Record(Label, [.. record]);
                }
            }
            else
            {
                for (int row = 0; row < series.CategoryValues.Count; row++)
                {
                    r.Record(Number, [.. Le16(row), .. Le16(column), .. Le16(xf), .. Le64(series.CategoryValues[row].ToDouble())]);
                }
            }
        }

        r.Record(SIIndex, Le16(BubbleData));
    }

    // A text object's text: its own, or for automatic text what Excel shows, the only series' name for a chart title.
    private string TextOf(ChartText text)
    {
        if (!text.IsAutomaticText)
        {
            return text.Text ?? string.Empty;
        }

        return text.Kind == ChartTextKind.ChartTitle ? _document.AutomaticTitle ?? string.Empty : string.Empty;
    }

    // A title Excel draws: one with text, its own or automatic. An automatic axis title shows nothing.
    private ChartText? Titled(ChartText? title) => title is not null && TextOf(title).Length > 0 ? title : null;

    private static ChartText? FindText(Chart chart, ChartTextKind kind)
    {
        foreach (var text in chart.Texts)
        {
            if (text.Kind == kind)
            {
                return text;
            }
        }

        return null;
    }

    // A series' number format as a format code: a built-in format, or one of the source sheet's when it is known
    // (ChartDocument.NumberFormatSource); General otherwise, and for a series whose points have mixed formats.
    private string FormatCode(int index)
    {
        ExcelNumberFormat? format = index == ChartSeries.MixedFormats ? null
            : _document.NumberFormatSource?.GetNumberFormat(index, ExcelLanguage.English)
                ?? (index < ExcelNumberFormat.BuiltIn.Count ? ExcelNumberFormat.BuiltIn[index] : null);
        return format is null ? "General" : format.ToText(_version);
    }
}
