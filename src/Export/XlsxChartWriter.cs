using System.Globalization;
using System.Text;
using System.Xml;

using MacExcelReader.Charts;
using MacExcelReader.Internal;
using MacExcelReader.Rendering;

namespace MacExcelReader.Export;

// Writes a chart document as a DrawingML chart part (ECMA-376 Part 1, §21.2): the chart and its overlay, their series
// with references to the cells they plot and the values the chart file holds, axes, scales, legend, titles, data
// labels and formats; free text and arrows go in a drawing of their own over the chart (WriteUserShapes).
internal sealed class XlsxChartWriter
{
    public const string ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    public const string DrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public const string ChartDrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing";
    private const string RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    // Axis identifiers: the main chart's two axes, and the overlay's when it has its own.
    private const int MainCategoryAxis = 1;
    private const int MainValueAxis = 2;
    private const int OverlayCategoryAxis = 3;
    private const int OverlayValueAxis = 4;

    // DrawingML lengths: English Metric Units, 12,700 a point, 635 a twip; font sizes in hundredths of a point.
    private const int EmuPerPoint = 12700;
    private const int EmuPerTwip = 635;
    private const int FontSizeUnit = 100;

    // A DrawingML angle is in 60,000ths of a degree.
    private const int AngleUnit = 60000;

    // The screen depth whose colours the export takes: Excel 1.5's 8-bit colour screen (docs/Display.md).
    private const int ColourScreenDepth = 8;

    private readonly ChartDocument _document;
    private readonly Func<string, string?> _sheetFor;
    private readonly List<ExcelExportIssue> _issues;
    private readonly ExcelVersion _version;

    // The chart's free text and arrows, which go in the user-shapes drawing.
    private readonly List<ChartText> _shapes = [];

    // sheetFor gives the text formulas put before a reference to a series' source document ("Sheet1", "[1]Sheet1"),
    // or null when the series cannot refer to it and keeps only its values.
    public XlsxChartWriter(ChartDocument document, Func<string, string?> sheetFor, List<ExcelExportIssue> issues)
    {
        _document = document;
        _sheetFor = sheetFor;
        _issues = issues;
        _version = document.NumberFormatSource?.Version == ExcelFormatVersion.Version18 ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        foreach (var chart in document.Charts)
        {
            foreach (var text in chart.Texts)
            {
                if (text.Kind is ChartTextKind.FreeText or ChartTextKind.Unattached)
                {
                    _shapes.Add(text);
                }
            }
        }
    }

    // Whether the chart has free text or arrows, which the user-shapes drawing holds.
    public bool HasShapes => _shapes.Count > 0;

    // The size the chart is drawn at, in EMUs: its chart area as Excel last drew it, or six inches by four.
    public (long Width, long Height) Size
    {
        get
        {
            var box = _document.MainChart.ChartArea.Box;
            return box.Width > 0 && box.Height > 0
                ? ((long)box.Width * EmuPerTwip, (long)box.Height * EmuPerTwip)
                : (6L * 72 * EmuPerPoint, 4L * 72 * EmuPerPoint);
        }
    }

    public void WriteChart(XmlWriter w, string? userShapesId)
    {
        var main = _document.MainChart;
        w.WriteStartElement("c", "chartSpace", ChartNamespace);
        w.WriteAttributeString("xmlns", "a", null, DrawingNamespace);
        w.WriteAttributeString("xmlns", "r", null, RelationshipsNamespace);

        // Chart files count dates from 1904, as the sheets do (spec §16.3).
        Value(w, "date1904", "1");
        Value(w, "roundedCorners", "0");
        w.WriteStartElement("chart", ChartNamespace);
        var title = FindText(main, ChartTextKind.ChartTitle);
        if (title is not null)
        {
            WriteTitle(w, title);
        }

        Value(w, "autoTitleDeleted", title is null ? "1" : "0");
        WritePlotArea(w);
        if (main.HasLegend)
        {
            WriteLegend(w, main);
        }

        Value(w, "plotVisOnly", "1");
        Value(w, "dispBlanksAs", "gap");
        w.WriteEndElement();
        WriteAreaProperties(w, main.ChartArea);
        if (userShapesId is not null)
        {
            w.WriteStartElement("userShapes", ChartNamespace);
            w.WriteAttributeString("r", "id", RelationshipsNamespace, userShapesId);
            w.WriteEndElement();
        }

        w.WriteEndElement();
    }

    private void WritePlotArea(XmlWriter w)
    {
        var main = _document.MainChart;
        var overlay = _document.OverlayChart;
        w.WriteStartElement("plotArea", ChartNamespace);
        w.WriteStartElement("layout", ChartNamespace);
        w.WriteEndElement();

        bool overlayWritten = false;
        bool overlayOwnAxes = false;
        if (overlay is not null && !_document.SeriesOf(overlay).IsEmpty)
        {
            if (main.Type == ChartType.Pie || overlay.Type == ChartType.Pie)
            {
                // A pie has no axes, so it cannot share a plot area with another chart.
                _issues.Add(new ExcelExportIssue(ExcelExportIssueKind.ChartOverlayLeftOut, null, null));
            }
            else
            {
                overlayOwnAxes = !overlay.SharesValueAxisScale || (overlay.Type == ChartType.Scatter) != (main.Type == ChartType.Scatter);
                overlayWritten = true;
            }
        }

        int seriesIndex = 0;
        WriteChartGroup(w, main, MainCategoryAxis, MainValueAxis, ref seriesIndex);
        if (overlayWritten)
        {
            WriteChartGroup(w, overlay!, overlayOwnAxes ? OverlayCategoryAxis : MainCategoryAxis,
                overlayOwnAxes ? OverlayValueAxis : MainValueAxis, ref seriesIndex);
        }

        if (main.Type != ChartType.Pie)
        {
            WriteAxes(w, main, MainCategoryAxis, MainValueAxis);
            if (overlayOwnAxes)
            {
                // Excel 1.x draws an overlay's own axes where the main chart's are, each on its own scale.
                WriteAxes(w, overlay!, OverlayCategoryAxis, OverlayValueAxis);
            }
        }

        WriteAreaProperties(w, main.PlotArea);
        w.WriteEndElement();
    }

    private void WriteChartGroup(XmlWriter w, Chart chart, int categoryAxis, int valueAxis, ref int seriesIndex)
    {
        var series = _document.SeriesOf(chart);
        string grouping = chart.IsPercent ? "percentStacked" : chart.IsStacked ? "stacked" : "standard";
        switch (chart.Type)
        {
            case ChartType.ColumnOrBar:
                w.WriteStartElement("barChart", ChartNamespace);
                Value(w, "barDir", chart.IsBar ? "bar" : "col");
                Value(w, "grouping", chart.IsPercent ? "percentStacked" : chart.IsStacked ? "stacked" : "clustered");
                break;
            case ChartType.Line:
                w.WriteStartElement("lineChart", ChartNamespace);
                Value(w, "grouping", grouping);
                break;
            case ChartType.Area:
                w.WriteStartElement("areaChart", ChartNamespace);
                Value(w, "grouping", grouping);
                break;
            case ChartType.Pie:
                w.WriteStartElement("pieChart", ChartNamespace);
                break;
            default:
                w.WriteStartElement("scatterChart", ChartNamespace);
                Value(w, "scatterStyle", "lineMarker");
                break;
        }

        bool byPoint = VariesByPoint(chart);
        Value(w, "varyColors", byPoint ? "1" : "0");
        for (int i = 0; i < series.Length; i++)
        {
            WriteSeries(w, chart, series[i], i, seriesIndex++);
        }

        switch (chart.Type)
        {
            case ChartType.ColumnOrBar:
                // Cluster spacing is the gap between clusters as a percentage of a bar's width, as gapWidth is; a
                // stacked chart's bars overlap fully.
                Value(w, "gapWidth", Math.Clamp((int)chart.ClusterSpacing, 0, 500).ToString(CultureInfo.InvariantCulture));
                Value(w, "overlap", (chart.IsStacked || chart.IsPercent ? 100 : Math.Clamp((int)chart.Overlap, -100, 100)).ToString(CultureInfo.InvariantCulture));
                break;
            case ChartType.Line:
                WriteLines(w, "dropLines", chart.DropLines);
                WriteLines(w, "hiLowLines", chart.HiLoLines);
                Value(w, "marker", "1");
                break;
            case ChartType.Area:
                WriteLines(w, "dropLines", chart.DropLines);
                break;
            case ChartType.Pie:
                // Excel 1.x measures the first slice's angle from 12 o'clock clockwise, as DrawingML does.
                Value(w, "firstSliceAng", ((chart.FirstSliceAngle % 360 + 360) % 360).ToString(CultureInfo.InvariantCulture));
                break;
        }

        if (chart.Type != ChartType.Pie)
        {
            Value(w, "axId", categoryAxis.ToString(CultureInfo.InvariantCulture));
            Value(w, "axId", valueAxis.ToString(CultureInfo.InvariantCulture));
        }

        w.WriteEndElement();
    }

    // A pie, or a chart of one series that varies by category, gives each point a format of its own.
    private bool VariesByPoint(Chart chart)
        => chart.Type == ChartType.Pie ? chart.VaryByCategory : chart.VaryByCategory && _document.SeriesOf(chart).Length == 1;

    private void WriteLines(XmlWriter w, string element, ChartLineFormat line)
    {
        if (line.Pattern == ChartPattern.None)
        {
            return;
        }

        w.WriteStartElement(element, ChartNamespace);
        w.WriteStartElement("spPr", ChartNamespace);
        WriteLine(w, line.Pattern, line.Color, line.Weight);
        w.WriteEndElement();
        w.WriteEndElement();
    }

    private void WriteSeries(XmlWriter w, Chart chart, ChartSeries series, int inChart, int index)
    {
        w.WriteStartElement("ser", ChartNamespace);
        Value(w, "idx", index.ToString(CultureInfo.InvariantCulture));
        Value(w, "order", index.ToString(CultureInfo.InvariantCulture));
        w.WriteStartElement("tx", ChartNamespace);
        w.WriteElementString("v", ChartNamespace, Clean(series.Name));
        w.WriteEndElement();

        bool byPoint = VariesByPoint(chart);
        var format = ChartAutomaticFormat.FormatOf(chart, byPoint ? 0 : inChart);
        int automatic = ChartAutomaticFormat.Index(_document, chart, inChart);
        w.WriteStartElement("spPr", ChartNamespace);
        switch (chart.Type)
        {
            case ChartType.Line or ChartType.Scatter:
                // A line or scatter series is its line; the markers have their own format.
                var (linePattern, lineColour) = SeriesLine(chart, inChart, format, automatic);
                if (chart.Type == ChartType.Scatter && format.AutomaticLine)
                {
                    // Excel 1.x joins a scatter chart's points only when its line is set.
                    linePattern = ChartPattern.None;
                }

                WriteLine(w, linePattern, lineColour, format.Line.Weight);
                break;
            default:
                if (!byPoint)
                {
                    WriteFill(w, chart, format, automatic);
                }

                WriteLine(w, format.AutomaticLine ? ChartPattern.Solid : format.Line.Pattern,
                    format.AutomaticLine ? ExcelColor.Black : format.Line.Color, format.Line.Weight);
                break;
        }

        w.WriteEndElement();
        if (chart.Type == ChartType.ColumnOrBar)
        {
            Value(w, "invertIfNegative", "0");
        }

        if (chart.Type is ChartType.Line or ChartType.Scatter)
        {
            WriteMarker(w, chart, format, automatic);
        }

        if (chart.Type == ChartType.Pie && format.Explosion != 0 && !byPoint)
        {
            Value(w, "explosion", format.Explosion.ToString(CultureInfo.InvariantCulture));
        }

        if (byPoint)
        {
            for (int point = 0; point < series.PointCount; point++)
            {
                var pointFormat = ChartAutomaticFormat.FormatOf(chart, point);
                w.WriteStartElement("dPt", ChartNamespace);
                Value(w, "idx", point.ToString(CultureInfo.InvariantCulture));
                if (chart.Type == ChartType.Pie && pointFormat.Explosion != 0)
                {
                    Value(w, "explosion", pointFormat.Explosion.ToString(CultureInfo.InvariantCulture));
                }

                w.WriteStartElement("spPr", ChartNamespace);
                WriteFill(w, chart, pointFormat, point);
                WriteLine(w, pointFormat.AutomaticLine ? ChartPattern.Solid : pointFormat.Line.Pattern,
                    pointFormat.AutomaticLine ? ExcelColor.Black : pointFormat.Line.Color, pointFormat.Line.Weight);
                w.WriteEndElement();
                w.WriteEndElement();
            }
        }

        WriteDataLabels(w, chart, series, inChart);
        bool scatter = chart.Type == ChartType.Scatter;
        WriteCategories(w, series, scatter ? "xVal" : "cat");
        WriteValues(w, series, scatter ? "yVal" : "val");
        if (chart.Type is ChartType.Line or ChartType.Scatter)
        {
            Value(w, "smooth", "0");
        }

        w.WriteEndElement();
    }

    // A series' line (3c.03 in 1.5): in a line chart of more than one series whose lines are automatic and which has
    // no markers, Excel's colours in turn, and for each round of seven the next line pattern; otherwise its own,
    // black while automatic.
    private (ChartPattern Pattern, ExcelColor Colour) SeriesLine(Chart chart, int series, ChartPointFormat format, int index)
    {
        if (chart.Type == ChartType.Line && format.AutomaticLine && !format.AutomaticMarker && format.Marker == ChartMarker.None
            && _document.SeriesOf(chart).Length > 1)
        {
            return ((ChartPattern)(index / ChartAutomaticFormat.AutomaticColours % ChartAutomaticFormat.PatternCount + 1),
                ChartAutomaticFormat.Colour(index, ChartAutomaticFormat.AvoidedColour(chart, index)));
        }

        return format.AutomaticLine ? (ChartPattern.Solid, ExcelColor.Black) : (format.Line.Pattern, format.Line.Color);
    }

    // An area's fill: its own pattern and colours, or for an automatic area the pattern and colour of its turn
    // (3c.03, 3c.08, 3c.09 in 1.5). An automatic pie slice is filled only when the pie varies by category.
    private void WriteFill(XmlWriter w, Chart chart, ChartPointFormat format, int index)
    {
        if (!format.AutomaticArea)
        {
            var fore = format.AreaForegroundColor;
            WriteFill(w, format.AreaPattern, fore, format.AreaBackgroundColor == fore ? ExcelColor.White : format.AreaBackgroundColor);
            return;
        }

        if (chart.Type == ChartType.Pie && !chart.VaryByCategory)
        {
            WriteFill(w, ChartPattern.None, ExcelColor.Black, ExcelColor.White);
            return;
        }

        var skip = index <= ChartAutomaticFormat.ExcelColours && chart.DropLines.Pattern != ChartPattern.None
            ? chart.DropLines.Color : ChartAutomaticFormat.AvoidedColour(chart, index);
        var colour = ChartAutomaticFormat.Colour(index, skip);
        WriteFill(w, ChartAutomaticFormat.ColourPattern(index), colour, colour == ExcelColor.White ? ExcelColor.Black : ExcelColor.White);
    }

    // A marker (3c.03 in 1.5): an automatic one takes the markers in turn, a round of colours each, a line chart's in
    // Excel's colours after white and a scatter chart's in its series' area colours.
    private void WriteMarker(XmlWriter w, Chart chart, ChartPointFormat format, int index)
    {
        var marker = format.AutomaticMarker
            ? (ChartMarker)(index / ChartAutomaticFormat.AutomaticColours % ChartAutomaticFormat.MarkerCount15 + 1)
            : format.Marker;
        w.WriteStartElement("marker", ChartNamespace);
        string symbol = marker switch
        {
            ChartMarker.None => "none",
            ChartMarker.FilledDiamond or ChartMarker.Diamond => "diamond",
            ChartMarker.FilledSquare or ChartMarker.Square => "square",
            ChartMarker.FilledTriangle or ChartMarker.Triangle => "triangle",
            ChartMarker.X => "x",
            ChartMarker.Asterisk => "star",
            _ => "dash",
        };
        Value(w, "symbol", symbol);
        if (marker != ChartMarker.None)
        {
            Value(w, "size", "5");
            ExcelColor colour;
            if (chart.Type == ChartType.Scatter && format.AutomaticArea)
            {
                var skip = ChartAutomaticFormat.AvoidedColour(chart, index);
                colour = ChartAutomaticFormat.Colour(index, skip);
            }
            else
            {
                colour = format.AutomaticMarker ? ChartAutomaticFormat.Colour(index, ExcelColor.White) : format.AreaForegroundColor;
            }

            w.WriteStartElement("spPr", ChartNamespace);
            bool filled = marker is ChartMarker.FilledDiamond or ChartMarker.FilledSquare or ChartMarker.FilledTriangle;
            if (filled)
            {
                WriteSolid(w, "solidFill", colour);
            }
            else
            {
                w.WriteElementString("noFill", DrawingNamespace, null);
            }

            WriteLine(w, ChartPattern.Solid, colour, ChartLineWeight.Hairline);
            w.WriteEndElement();
        }

        w.WriteEndElement();
    }

    // Data labels (docs/Display.md, "Data labels"): the chart's default series format decides whether it has series
    // labels or, failing those, point labels. A pie's series labels show each slice's category, its point labels the
    // value or, where the slice's own format says so, the percentage; an area's series label shows the series' name
    // once, in the middle; other charts' labels show each value. A label attached to one point with text of its own
    // keeps the text.
    private void WriteDataLabels(XmlWriter w, Chart chart, ChartSeries series, int inChart)
    {
        var defaults = chart.DefaultSeriesFormat;
        bool seriesLabels = defaults.SeriesLabel;
        bool pointLabels = !seriesLabels && defaults.PointLabels;
        var attached = new List<ChartText>();
        foreach (var text in chart.Texts)
        {
            if (text.Kind == ChartTextKind.DataLabel && text.SeriesNumber == inChart + 1 && !text.IsAutomaticText && text.Text is { Length: > 0 }
                && text.PointNumber is > 0 and not byte.MaxValue && text.PointNumber <= series.PointCount)
            {
                attached.Add(text);
            }
        }

        if (!seriesLabels && !pointLabels && attached.Count == 0)
        {
            return;
        }

        var template = seriesLabels ? chart.SeriesLabelTemplate : chart.PointLabelTemplate;
        string valueFormat = FormatCode(series.GetValueFormat(_document.OpenedVersion));
        bool pie = chart.Type == ChartType.Pie;
        bool areaName = seriesLabels && chart.Type == ChartType.Area;
        string? position = LabelPosition(chart);
        w.WriteStartElement("dLbls", ChartNamespace);
        for (int point = 0; point < series.PointCount; point++)
        {
            ChartText? own = null;
            foreach (var text in attached)
            {
                if (text.PointNumber - 1 == point)
                {
                    own = text;
                }
            }

            bool percent = pie && pointLabels && ChartAutomaticFormat.FormatOf(chart, point).PercentLabels;
            bool middle = areaName && point == (series.PointCount - 1) / 2;
            if (own is null && !percent && !areaName)
            {
                continue;
            }

            w.WriteStartElement("dLbl", ChartNamespace);
            Value(w, "idx", point.ToString(CultureInfo.InvariantCulture));
            if (areaName && !middle && own is null)
            {
                Value(w, "delete", "1");
                w.WriteEndElement();
                continue;
            }

            if (own is not null)
            {
                w.WriteStartElement("tx", ChartNamespace);
                WriteRichText(w, own.Text!, own.GetFont(), own.Font, vertical: false);
                w.WriteEndElement();
                WritePosition(w, position);
                WriteLabelFlags(w, value: false, category: false, name: false, percent: false);
            }
            else
            {
                if (percent)
                {
                    WriteNumberFormat(w, PercentFormat);
                }

                WriteTextProperties(w, template.GetFont(), template.Font);
                WritePosition(w, position);
                WriteLabelFlags(w, value: !percent && !middle, category: false, name: middle, percent: percent);
            }

            w.WriteEndElement();
        }

        if (seriesLabels || pointLabels)
        {
            WriteNumberFormat(w, valueFormat);
            WriteTextProperties(w, template.GetFont(), template.Font);
            WritePosition(w, position);
            WriteLabelFlags(w, value: !seriesLabels || !pie && !areaName, category: seriesLabels && pie, name: false, percent: false);
        }
        else
        {
            Value(w, "delete", "1");
        }

        w.WriteEndElement();
    }

    // Where Excel 1.x puts a label (docs/Display.md): outside a pie slice, beyond a column's or bar's end, centred on
    // its part in a stacked chart, and right of a line or scatter point. An area's label has no position to give.
    private static string? LabelPosition(Chart chart) => chart.Type switch
    {
        ChartType.Pie => "outEnd",
        ChartType.ColumnOrBar => chart.IsStacked || chart.IsPercent ? "ctr" : "outEnd",
        ChartType.Line or ChartType.Scatter => "r",
        _ => null,
    };

    private static void WritePosition(XmlWriter w, string? position)
    {
        if (position is not null)
        {
            Value(w, "dLblPos", position);
        }
    }

    // The format of a pie's percentage labels: two decimal places (docs/Display.md).
    private const string PercentFormat = "0.00%";

    private static void WriteNumberFormat(XmlWriter w, string formatCode)
    {
        w.WriteStartElement("numFmt", ChartNamespace);
        w.WriteAttributeString("formatCode", formatCode);
        w.WriteAttributeString("sourceLinked", "0");
        w.WriteEndElement();
    }

    private static void WriteLabelFlags(XmlWriter w, bool value, bool category, bool name, bool percent)
    {
        Value(w, "showLegendKey", "0");
        Value(w, "showVal", value ? "1" : "0");
        Value(w, "showCatName", category ? "1" : "0");
        Value(w, "showSerName", name ? "1" : "0");
        Value(w, "showPercent", percent ? "1" : "0");
        Value(w, "showBubbleSize", "0");
    }

    private void WriteCategories(XmlWriter w, ChartSeries series, string element)
    {
        var kind = series.GetCategoriesHeldAs(_document.OpenedVersion);
        bool text = series.SeriesType == ChartSeriesType.Text;
        int count = text ? series.CategoryTexts.Count : series.CategoryValues.Count;
        if (kind == ChartReferenceKind.None || count == 0)
        {
            return;
        }

        w.WriteStartElement(element, ChartNamespace);
        string? reference = kind == ChartReferenceKind.Formula && series.TryGetCategoriesRange(out var range) ? Reference(series, range) : null;
        if (text)
        {
            WriteStrings(w, reference, series.CategoryTexts);
        }
        else
        {
            WriteNumbers(w, reference, series.CategoryValues, FormatCode(series.GetCategoryFormat(_document.OpenedVersion)));
        }

        w.WriteEndElement();
    }

    private void WriteValues(XmlWriter w, ChartSeries series, string element)
    {
        w.WriteStartElement(element, ChartNamespace);
        var kind = series.GetValuesHeldAs(_document.OpenedVersion);
        string? reference = kind == ChartReferenceKind.Formula && series.TryGetValuesRange(out var range) ? Reference(series, range) : null;
        WriteNumbers(w, reference, series.Values, FormatCode(series.GetValueFormat(_document.OpenedVersion)));
        w.WriteEndElement();
    }

    // A reference to a series' cells in its source document, or null when the series has none the workbook can hold.
    private string? Reference(ChartSeries series, ExcelRange range)
    {
        string document = series.GetSourceDocument(_document.OpenedVersion);
        string? sheet = document.Length == 0 ? null : _sheetFor(document);
        if (sheet is null)
        {
            return null;
        }

        var text = new StringBuilder(sheet.Length + 16).Append(sheet).Append('!');
        AppendCell(text, range.FirstRow, range.FirstColumn);
        if (range.RowCount > 1 || range.ColumnCount > 1)
        {
            text.Append(':');
            AppendCell(text, range.LastRow, range.LastColumn);
        }

        return text.ToString();

        static void AppendCell(StringBuilder text, int row, int column)
        {
            text.Append('$');
            XlsxFormulaWriter.AppendColumnName(text, column);
            text.Append('$').Append(row + 1);
        }
    }

    private static void WriteStrings(XmlWriter w, string? reference, List<string> values)
    {
        if (reference is not null)
        {
            w.WriteStartElement("strRef", ChartNamespace);
            w.WriteElementString("f", ChartNamespace, reference);
            w.WriteStartElement("strCache", ChartNamespace);
        }
        else
        {
            w.WriteStartElement("strLit", ChartNamespace);
        }

        Value(w, "ptCount", values.Count.ToString(CultureInfo.InvariantCulture));
        for (int i = 0; i < values.Count; i++)
        {
            w.WriteStartElement("pt", ChartNamespace);
            w.WriteAttributeString("idx", i.ToString(CultureInfo.InvariantCulture));
            w.WriteElementString("v", ChartNamespace, Clean(values[i]));
            w.WriteEndElement();
        }

        w.WriteEndElement();
        if (reference is not null)
        {
            w.WriteEndElement();
        }
    }

    private static void WriteNumbers(XmlWriter w, string? reference, List<MicrosoftDecimal> values, string formatCode)
    {
        if (reference is not null)
        {
            w.WriteStartElement("numRef", ChartNamespace);
            w.WriteElementString("f", ChartNamespace, reference);
            w.WriteStartElement("numCache", ChartNamespace);
        }
        else
        {
            w.WriteStartElement("numLit", ChartNamespace);
        }

        w.WriteElementString("formatCode", ChartNamespace, formatCode);
        Value(w, "ptCount", values.Count.ToString(CultureInfo.InvariantCulture));
        for (int i = 0; i < values.Count; i++)
        {
            w.WriteStartElement("pt", ChartNamespace);
            w.WriteAttributeString("idx", i.ToString(CultureInfo.InvariantCulture));
            w.WriteElementString("v", ChartNamespace, values[i].ToDouble().ToString("R", CultureInfo.InvariantCulture));
            w.WriteEndElement();
        }

        w.WriteEndElement();
        if (reference is not null)
        {
            w.WriteEndElement();
        }
    }

    // A series' number format as a format code: a built-in format, or one of the source sheet's when it is known
    // (ChartDocument.NumberFormatSource); General otherwise, and for a series whose points have mixed formats.
    private string FormatCode(int index)
    {
        ExcelNumberFormat? format = index == ChartSeries.MixedFormats ? null
            : _document.NumberFormatSource?.GetNumberFormat(index, ExcelLanguage.English)
                ?? (index < ExcelNumberFormat.BuiltIn.Count ? ExcelNumberFormat.BuiltIn[index] : null);
        return format is null ? "General" : XlsxWriter.Escape(format.ToText(_version));
    }

    private void WriteAxes(XmlWriter w, Chart chart, int categoryId, int valueId)
    {
        bool scatter = chart.Type == ChartType.Scatter;
        string categoryPosition = chart.IsBar ? "l" : "b";
        string valuePosition = chart.IsBar ? "b" : "l";

        // The category axis, or a scatter chart's X axis.
        if (scatter)
        {
            w.WriteStartElement("valAx", ChartNamespace);
        }
        else
        {
            w.WriteStartElement("catAx", ChartNamespace);
        }

        Value(w, "axId", categoryId.ToString(CultureInfo.InvariantCulture));
        w.WriteStartElement("scaling", ChartNamespace);
        if (scatter && chart.XScale is { } xScale)
        {
            WriteScaling(w, xScale);
        }
        else
        {
            Value(w, "orientation", chart.CategoriesInReverseOrder ? "maxMin" : "minMax");
        }

        w.WriteEndElement();
        WriteAxisBody(w, chart.CategoryAxis, categoryPosition, FindText(chart, ChartTextKind.CategoryAxisTitle), valueId,
            NumberFormatOf(chart, categories: true));

        // Where the category axis crosses the value axis: at the value scale's crossing point.
        WriteCrossing(w, chart.ValueScale);
        if (scatter)
        {
            Value(w, "crossBetween", "midCat");
            if (chart.XScale is { } units)
            {
                WriteUnits(w, units);
            }
        }
        else
        {
            Value(w, "auto", "1");
            Value(w, "lblAlgn", "ctr");
            Value(w, "lblOffset", "100");
            if (chart.CategoriesBetweenTickLabels > 1)
            {
                Value(w, "tickLblSkip", chart.CategoriesBetweenTickLabels.ToString(CultureInfo.InvariantCulture));
            }

            Value(w, "noMultiLvlLbl", "0");
        }

        w.WriteEndElement();

        // The value axis.
        w.WriteStartElement("valAx", ChartNamespace);
        Value(w, "axId", valueId.ToString(CultureInfo.InvariantCulture));
        w.WriteStartElement("scaling", ChartNamespace);
        WriteScaling(w, chart.ValueScale);
        w.WriteEndElement();
        WriteAxisBody(w, chart.ValueAxis, valuePosition, FindText(chart, ChartTextKind.ValueAxisTitle), categoryId,
            NumberFormatOf(chart, categories: false));

        // Where the value axis crosses the category axis: a category number, the last category, or for a scatter
        // chart the X scale's crossing point.
        if (scatter && chart.XScale is { } x)
        {
            WriteCrossing(w, x);
        }
        else if (chart.ValueAxisCrossesAtMaximumCategory)
        {
            Value(w, "crosses", "max");
        }
        else if (chart.ValueAxisCrossesAtCategory > 1)
        {
            Value(w, "crossesAt", chart.ValueAxisCrossesAtCategory.ToString(CultureInfo.InvariantCulture));
        }
        else
        {
            Value(w, "crosses", "autoZero");
        }

        Value(w, "crossBetween", scatter || !chart.ValueAxisCrossesBetweenCategories && chart.Type != ChartType.ColumnOrBar ? "midCat" : "between");
        WriteUnits(w, chart.ValueScale);
        w.WriteEndElement();
    }

    // The part an axis element shares: whether it shows, its gridlines, title, number format, ticks, line and font.
    private void WriteAxisBody(XmlWriter w, ChartAxis axis, string position, ChartText? title, int crossAxis, string? formatCode)
    {
        // Chart > Axes hides an axis by clearing its line's pattern (spec §16.5), which hides its labels too.
        Value(w, "delete", axis.Line.Pattern == ChartPattern.None ? "1" : "0");
        Value(w, "axPos", position);
        WriteGridlines(w, "majorGridlines", axis.MajorGridlines);
        WriteGridlines(w, "minorGridlines", axis.MinorGridlines);
        if (title is not null)
        {
            WriteTitle(w, title);
        }

        if (formatCode is not null)
        {
            w.WriteStartElement("numFmt", ChartNamespace);
            w.WriteAttributeString("formatCode", formatCode);
            w.WriteAttributeString("sourceLinked", "0");
            w.WriteEndElement();
        }

        Value(w, "majorTickMark", TickMark(axis.MajorTickMarks));
        Value(w, "minorTickMark", TickMark(axis.MinorTickMarks));
        Value(w, "tickLblPos", axis.TickLabelPosition switch
        {
            TickLabelPosition.None => "none",
            TickLabelPosition.Low => "low",
            TickLabelPosition.High => "high",
            _ => "nextTo",
        });
        w.WriteStartElement("spPr", ChartNamespace);
        WriteLine(w, axis.Line.Pattern, axis.Line.Color, axis.Line.Weight);
        w.WriteEndElement();
        WriteTextProperties(w, _document.GetLabelFont(axis), axis.Font);
        Value(w, "crossAx", crossAxis.ToString(CultureInfo.InvariantCulture));
    }

    private static string TickMark(TickMarkType type) => type switch
    {
        TickMarkType.Inside => "in",
        TickMarkType.Outside => "out",
        TickMarkType.Cross => "cross",
        _ => "none",
    };

    private void WriteGridlines(XmlWriter w, string element, ChartLineFormat line)
    {
        if (line.Pattern == ChartPattern.None)
        {
            return;
        }

        w.WriteStartElement(element, ChartNamespace);
        w.WriteStartElement("spPr", ChartNamespace);
        WriteLine(w, line.Pattern, line.Color, line.Weight);
        w.WriteEndElement();
        w.WriteEndElement();
    }

    // A scale's fixed fields: a logarithmic scale holds exponents of ten (spec §16.5); automatic fields are left for
    // the reader to work out.
    private static void WriteScaling(XmlWriter w, ChartScale scale)
    {
        if (scale.IsLogarithmic)
        {
            Value(w, "logBase", "10");
        }

        Value(w, "orientation", scale.ValuesInReverseOrder ? "maxMin" : "minMax");
        if (!scale.AutomaticMaximum)
        {
            Value(w, "max", Number(scale.IsLogarithmic ? Math.Pow(10, scale.Maximum) : scale.Maximum));
        }

        if (!scale.AutomaticMinimum)
        {
            Value(w, "min", Number(scale.IsLogarithmic ? Math.Pow(10, scale.Minimum) : scale.Minimum));
        }
    }

    // Where the other axis crosses this scale: its crossing point when fixed, else zero or the end nearer it.
    private static void WriteCrossing(XmlWriter w, ChartScale scale)
    {
        if (!scale.AutomaticCrossesAt)
        {
            Value(w, "crossesAt", Number(scale.CrossesAt));
        }
        else
        {
            Value(w, "crosses", "autoZero");
        }
    }

    // Fixed units of a linear scale; a logarithmic scale's units are left automatic.
    private static void WriteUnits(XmlWriter w, ChartScale scale)
    {
        if (scale.IsLogarithmic)
        {
            return;
        }

        if (!scale.AutomaticMajorUnit && scale.MajorUnit > 0)
        {
            Value(w, "majorUnit", Number(scale.MajorUnit));
        }

        if (!scale.AutomaticMinorUnit && scale.MinorUnit > 0)
        {
            Value(w, "minorUnit", Number(scale.MinorUnit));
        }
    }

    // An axis's label format: its chart's first series' values' format, or for the category axis its categories',
    // when they are numbers or dates.
    private string? NumberFormatOf(Chart chart, bool categories)
    {
        var series = _document.SeriesOf(chart);
        if (series.IsEmpty || categories && series[0].SeriesType == ChartSeriesType.Text)
        {
            return null;
        }

        int index = categories ? series[0].GetCategoryFormat(_document.OpenedVersion) : series[0].GetValueFormat(_document.OpenedVersion);
        return FormatCode(index);
    }

    private void WriteLegend(XmlWriter w, Chart chart)
    {
        w.WriteStartElement("legend", ChartNamespace);
        Value(w, "legendPos", chart.LegendPosition switch
        {
            LegendPosition.Bottom => "b",
            LegendPosition.Corner => "tr",
            LegendPosition.Top => "t",
            _ => "r",
        });
        Value(w, "overlay", "0");
        WriteAreaProperties(w, chart.LegendArea);
        WriteTextProperties(w, chart.GetLegendFont(_document.OpenedVersion), chart.LegendFont);
        w.WriteEndElement();
    }

    private void WriteTitle(XmlWriter w, ChartText title)
    {
        w.WriteStartElement("title", ChartNamespace);
        string text = TextOf(title);
        if (text.Length > 0)
        {
            w.WriteStartElement("tx", ChartNamespace);
            WriteRichText(w, text, title.GetFont(), title.Font, title.IsVertical);
            w.WriteEndElement();
        }

        Value(w, "overlay", "0");
        WriteAreaProperties(w, title.Area);
        w.WriteEndElement();
    }

    // A text object's text: its own, or for automatic text what Excel shows, the only series' name for a chart title.
    private string TextOf(ChartText text)
    {
        if (!text.IsAutomaticText)
        {
            return text.Text ?? string.Empty;
        }

        var series = _document.SeriesOf(_document.MainChart);
        return text.Kind == ChartTextKind.ChartTitle && series.Length == 1 ? series[0].Name : string.Empty;
    }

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

    private static void WriteRichText(XmlWriter w, string text, ChartFont font, ChartFontDescriptor descriptor, bool vertical)
    {
        w.WriteStartElement("rich", ChartNamespace);
        w.WriteStartElement("a", "bodyPr", DrawingNamespace);
        if (vertical)
        {
            w.WriteAttributeString("vert", "wordArtVert");
        }

        w.WriteEndElement();
        w.WriteElementString("a", "lstStyle", DrawingNamespace, null);
        foreach (string line in text.Split('\r'))
        {
            w.WriteStartElement("a", "p", DrawingNamespace);
            w.WriteStartElement("a", "r", DrawingNamespace);
            WriteRunProperties(w, "rPr", font, descriptor);
            w.WriteElementString("a", "t", DrawingNamespace, Clean(line));
            w.WriteEndElement();
            w.WriteEndElement();
        }

        w.WriteEndElement();
    }

    private static void WriteTextProperties(XmlWriter w, ChartFont font, ChartFontDescriptor descriptor)
    {
        w.WriteStartElement("txPr", ChartNamespace);
        w.WriteElementString("a", "bodyPr", DrawingNamespace, null);
        w.WriteElementString("a", "lstStyle", DrawingNamespace, null);
        w.WriteStartElement("a", "p", DrawingNamespace);
        w.WriteStartElement("a", "pPr", DrawingNamespace);
        WriteRunProperties(w, "defRPr", font, descriptor);
        w.WriteEndElement();
        w.WriteStartElement("a", "endParaRPr", DrawingNamespace);
        w.WriteAttributeString("lang", "en-US");
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteEndElement();
    }

    // A run's font: the Mac family by name, its size, bold and italic, and Excel 1.5's text colour when it is not
    // automatic.
    internal static void WriteRunProperties(XmlWriter w, string element, ChartFont font, ChartFontDescriptor descriptor)
    {
        w.WriteStartElement("a", element, DrawingNamespace);
        w.WriteAttributeString("sz", (Math.Clamp(font.Size, 1, 4000) * FontSizeUnit).ToString(CultureInfo.InvariantCulture));
        w.WriteAttributeString("b", font.Bold ? "1" : "0");
        w.WriteAttributeString("i", font.Italic ? "1" : "0");
        if (!descriptor.AutomaticColor && descriptor.Color != ExcelColor.Black)
        {
            WriteSolid(w, "solidFill", descriptor.Color);
        }

        w.WriteStartElement("a", "latin", DrawingNamespace);
        w.WriteAttributeString("typeface", FontName(font.Family));
        w.WriteEndElement();
        w.WriteEndElement();
    }

    // A Mac font number's family: 0 the System font, Chicago, and 1 the application font, Geneva.
    private static string FontName(int family) => family == 1 ? "Geneva" : MacFont.FamilyName(family) ?? "Geneva";

    // A chart, plot or legend area, or a text box: its background and border.
    private static void WriteAreaProperties(XmlWriter w, ChartAreaFormat area)
    {
        w.WriteStartElement("spPr", ChartNamespace);
        var fore = area.ForegroundColor;
        WriteFill(w, area.BackgroundPattern, fore, area.BackgroundColor == fore ? ExcelColor.White : area.BackgroundColor);
        WriteLine(w, area.Border.Pattern, area.Border.Color, area.Border.Weight);
        w.WriteEndElement();
    }

    // A fill: none, a solid colour, or one of DrawingML's preset patterns nearest the Mac's 8 by 8 pattern, in the
    // pattern's colours for its set and clear pixels.
    internal static void WriteFill(XmlWriter w, ChartPattern pattern, ExcelColor fore, ExcelColor back)
    {
        switch (pattern)
        {
            case ChartPattern.None:
                w.WriteElementString("a", "noFill", DrawingNamespace, null);
                return;
            case ChartPattern.Solid:
                WriteSolid(w, "solidFill", fore);
                return;
            case ChartPattern.White:
                WriteSolid(w, "solidFill", back);
                return;
        }

        w.WriteStartElement("a", "pattFill", DrawingNamespace);
        w.WriteAttributeString("prst", PresetPattern(pattern));
        WriteSolid(w, "fgClr", fore);
        WriteSolid(w, "bgClr", back);
        w.WriteEndElement();
    }

    // The DrawingML preset nearest each Mac pattern (spec §16.4).
    internal static string PresetPattern(ChartPattern pattern) => pattern switch
    {
        ChartPattern.DarkGray => "pct75",
        ChartPattern.Gray => "pct50",
        ChartPattern.LightGray => "pct25",
        ChartPattern.HorizontalStripes => "dkHorz",
        ChartPattern.VerticalStripes => "dkVert",
        ChartPattern.DiagonalDown => "dkDnDiag",
        ChartPattern.DiagonalUp => "dkUpDiag",
        ChartPattern.Grid => "lgGrid",
        ChartPattern.DiagonalGrid => "diagCross",
        ChartPattern.ThickDiagonalUp => "wdUpDiag",
        ChartPattern.ThinDiagonalUp => "ltUpDiag",
        ChartPattern.ThickDiagonalDown => "wdDnDiag",
        ChartPattern.ThinDiagonalDown => "ltDnDiag",
        _ => "pct50",
    };

    // A line: its weight (a hairline one point, medium two, thick three, as the Mac's pen draws them), its colour, and
    // for a grey pattern the dashes the pattern makes of a thin line.
    internal static void WriteLine(XmlWriter w, ChartPattern pattern, ExcelColor colour, ChartLineWeight weight)
    {
        w.WriteStartElement("a", "ln", DrawingNamespace);
        if (pattern == ChartPattern.None)
        {
            w.WriteElementString("a", "noFill", DrawingNamespace, null);
            w.WriteEndElement();
            return;
        }

        int points = weight switch
        {
            ChartLineWeight.Medium => 2,
            ChartLineWeight.Thick => 3,
            _ => 1,
        };
        w.WriteAttributeString("w", (points * EmuPerPoint).ToString(CultureInfo.InvariantCulture));
        WriteSolid(w, "solidFill", pattern == ChartPattern.White ? ExcelColor.White : colour);
        string? dash = pattern switch
        {
            ChartPattern.DarkGray => "sysDash",
            ChartPattern.Gray => "sysDot",
            ChartPattern.LightGray => "dot",
            _ => null,
        };
        if (dash is not null)
        {
            w.WriteStartElement("a", "prstDash", DrawingNamespace);
            w.WriteAttributeString("val", dash);
            w.WriteEndElement();
        }

        w.WriteEndElement();
    }

    // A colour as Excel 1.5 shows it on an 8-bit colour screen.
    internal static void WriteSolid(XmlWriter w, string element, ExcelColor colour)
    {
        w.WriteStartElement("a", element, DrawingNamespace);
        w.WriteStartElement("a", "srgbClr", DrawingNamespace);
        w.WriteAttributeString("val", ColourBitmap.ScreenRgb(colour, ColourScreenDepth).ToString("X6", CultureInfo.InvariantCulture));
        w.WriteEndElement();
        w.WriteEndElement();
    }

    // The free text and arrows (spec §16.7), placed by their boxes as fractions of the chart area: a text box with
    // its text, and an arrow from the point of its box nearest the tip to the tip, its head at the tip. Excel measures
    // twips up from the chart's bottom, and a drawing measures down from its top.
    public void WriteUserShapes(XmlWriter w)
    {
        var area = _document.MainChart.ChartArea.Box;
        w.WriteStartElement("c", "userShapes", ChartNamespace);
        w.WriteAttributeString("xmlns", "cdr", null, ChartDrawingNamespace);
        w.WriteAttributeString("xmlns", "a", null, DrawingNamespace);
        int id = 2;
        foreach (var text in _shapes)
        {
            var box = text.Area.Box;
            if (area.Width <= 0 || area.Height <= 0)
            {
                _issues.Add(new ExcelExportIssue(ExcelExportIssueKind.ChartTextLeftOut, null, text.Text));
                continue;
            }

            w.WriteStartElement("cdr", "relSizeAnchor", ChartDrawingNamespace);
            if (text.IsArrow)
            {
                var tip = text.ArrowTip;
                int tailX = Math.Clamp((int)tip.X, box.Left, box.Left + box.Width);
                int tailY = Math.Clamp((int)tip.Y, box.Top, box.Top + box.Height);
                var (x1, y1) = Fraction(area, tailX, tailY);
                var (x2, y2) = Fraction(area, tip.X, tip.Y);
                WriteAnchor(w, "from", Math.Min(x1, x2), Math.Min(y1, y2));
                WriteAnchor(w, "to", Math.Max(x1, x2), Math.Max(y1, y2));
                WriteArrow(w, text, id++, (Math.Min(x1, x2), Math.Min(y1, y2), Math.Abs(x2 - x1), Math.Abs(y2 - y1)), flipH: x2 < x1, flipV: y2 < y1);
            }
            else
            {
                var (left, bottom) = Fraction(area, box.Left, box.Top);
                var (right, top) = Fraction(area, box.Left + box.Width, box.Top + box.Height);
                WriteAnchor(w, "from", left, top);
                WriteAnchor(w, "to", right, bottom);
                WriteTextBox(w, text, id++);
            }

            w.WriteEndElement();
        }

        w.WriteEndElement();
    }

    // A point in twips, up from the chart area's bottom left, as fractions of the area across and down.
    private static (double X, double Y) Fraction(ChartBox area, int x, int y)
        => (Math.Clamp((double)(x - area.Left) / area.Width, 0, 1), Math.Clamp(1 - (double)(y - area.Top) / area.Height, 0, 1));

    private static void WriteAnchor(XmlWriter w, string element, double x, double y)
    {
        w.WriteStartElement("cdr", element, ChartDrawingNamespace);
        w.WriteElementString("cdr", "x", ChartDrawingNamespace, Number(x));
        w.WriteElementString("cdr", "y", ChartDrawingNamespace, Number(y));
        w.WriteEndElement();
    }

    private void WriteTextBox(XmlWriter w, ChartText text, int id)
    {
        w.WriteStartElement("cdr", "sp", ChartDrawingNamespace);
        w.WriteAttributeString("macro", string.Empty);
        w.WriteAttributeString("textlink", string.Empty);
        w.WriteStartElement("cdr", "nvSpPr", ChartDrawingNamespace);
        w.WriteStartElement("cdr", "cNvPr", ChartDrawingNamespace);
        w.WriteAttributeString("id", id.ToString(CultureInfo.InvariantCulture));
        w.WriteAttributeString("name", $"Text {id - 1}");
        w.WriteEndElement();
        w.WriteStartElement("cdr", "cNvSpPr", ChartDrawingNamespace);
        w.WriteAttributeString("txBox", "1");
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteStartElement("cdr", "spPr", ChartDrawingNamespace);
        WriteGeometry(w, "rect");
        var fore = text.Area.ForegroundColor;
        WriteFill(w, text.Area.BackgroundPattern, fore, text.Area.BackgroundColor == fore ? ExcelColor.White : text.Area.BackgroundColor);
        WriteLine(w, text.Area.Border.Pattern, text.Area.Border.Color, text.Area.Border.Weight);
        w.WriteEndElement();
        w.WriteStartElement("cdr", "txBody", ChartDrawingNamespace);
        w.WriteStartElement("a", "bodyPr", DrawingNamespace);
        w.WriteAttributeString("wrap", "none");
        w.WriteAttributeString("lIns", "0");
        w.WriteAttributeString("tIns", "0");
        w.WriteAttributeString("rIns", "0");
        w.WriteAttributeString("bIns", "0");
        w.WriteAttributeString("anchor", text.VerticalAlignment switch
        {
            ChartVerticalAlignment.Center => "ctr",
            ChartVerticalAlignment.Bottom => "b",
            _ => "t",
        });
        if (text.IsVertical)
        {
            w.WriteAttributeString("vert", "wordArtVert");
        }

        w.WriteEndElement();
        w.WriteElementString("a", "lstStyle", DrawingNamespace, null);
        string align = text.HorizontalAlignment switch
        {
            ChartHorizontalAlignment.Left => "l",
            ChartHorizontalAlignment.Right => "r",
            _ => "ctr",
        };
        foreach (string line in (text.Text ?? string.Empty).Split('\r'))
        {
            w.WriteStartElement("a", "p", DrawingNamespace);
            w.WriteStartElement("a", "pPr", DrawingNamespace);
            w.WriteAttributeString("algn", align);
            w.WriteEndElement();
            w.WriteStartElement("a", "r", DrawingNamespace);
            WriteRunProperties(w, "rPr", text.GetFont(), text.Font);
            w.WriteElementString("a", "t", DrawingNamespace, Clean(line));
            w.WriteEndElement();
            w.WriteEndElement();
        }

        w.WriteEndElement();
        w.WriteEndElement();
    }

    // An arrow: its place in EMUs within the chart, as fractions of it; the anchor places it, and the transform repeats
    // the place and says which way the line runs.
    private void WriteArrow(XmlWriter w, ChartText arrow, int id, (double X, double Y, double Width, double Height) place, bool flipH, bool flipV)
    {
        w.WriteStartElement("cdr", "cxnSp", ChartDrawingNamespace);
        w.WriteAttributeString("macro", string.Empty);
        w.WriteStartElement("cdr", "nvCxnSpPr", ChartDrawingNamespace);
        w.WriteStartElement("cdr", "cNvPr", ChartDrawingNamespace);
        w.WriteAttributeString("id", id.ToString(CultureInfo.InvariantCulture));
        w.WriteAttributeString("name", $"Arrow {id - 1}");
        w.WriteEndElement();
        w.WriteElementString("cdr", "cNvCxnSpPr", ChartDrawingNamespace, null);
        w.WriteEndElement();
        w.WriteStartElement("cdr", "spPr", ChartDrawingNamespace);
        w.WriteStartElement("a", "xfrm", DrawingNamespace);
        if (flipH)
        {
            w.WriteAttributeString("flipH", "1");
        }

        if (flipV)
        {
            w.WriteAttributeString("flipV", "1");
        }

        var (width, height) = Size;
        w.WriteStartElement("a", "off", DrawingNamespace);
        w.WriteAttributeString("x", ((long)(place.X * width)).ToString(CultureInfo.InvariantCulture));
        w.WriteAttributeString("y", ((long)(place.Y * height)).ToString(CultureInfo.InvariantCulture));
        w.WriteEndElement();
        w.WriteStartElement("a", "ext", DrawingNamespace);
        w.WriteAttributeString("cx", ((long)(place.Width * width)).ToString(CultureInfo.InvariantCulture));
        w.WriteAttributeString("cy", ((long)(place.Height * height)).ToString(CultureInfo.InvariantCulture));
        w.WriteEndElement();
        w.WriteEndElement();
        WriteGeometry(w, "line");

        // The shaft, then its head at the tip: the line's end point.
        var line = arrow.ArrowLine;
        w.WriteStartElement("a", "ln", DrawingNamespace);
        int points = line.Weight switch
        {
            ChartLineWeight.Medium => 2,
            ChartLineWeight.Thick => 3,
            _ => 1,
        };
        w.WriteAttributeString("w", (points * EmuPerPoint).ToString(CultureInfo.InvariantCulture));
        WriteSolid(w, "solidFill", line.Color);
        if (arrow.HeadLength != ArrowHeadLength.None)
        {
            w.WriteStartElement("a", "tailEnd", DrawingNamespace);
            w.WriteAttributeString("type", arrow.HeadStyle == ArrowHeadStyle.Open ? "arrow" : "triangle");
            w.WriteAttributeString("w", HeadSize((int)arrow.HeadWidth));
            w.WriteAttributeString("len", HeadSize((int)arrow.HeadLength - 1));
            w.WriteEndElement();
        }

        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteEndElement();

        static string HeadSize(int size) => size switch
        {
            <= 0 => "sm",
            1 => "med",
            _ => "lg",
        };
    }

    private static void WriteGeometry(XmlWriter w, string preset)
    {
        w.WriteStartElement("a", "prstGeom", DrawingNamespace);
        w.WriteAttributeString("prst", preset);
        w.WriteElementString("a", "avLst", DrawingNamespace, null);
        w.WriteEndElement();
    }

    private static void Value(XmlWriter w, string element, string value)
    {
        w.WriteStartElement(element, ChartNamespace);
        w.WriteAttributeString("val", value);
        w.WriteEndElement();
    }

    private static string Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);

    // Text the XML cannot hold: control characters other than tab and line feed are left out.
    private static string Clean(string text)
    {
        foreach (char c in text)
        {
            if (c < ' ' && c is not '\t' and not '\n')
            {
                var result = new StringBuilder(text.Length);
                foreach (char d in text)
                {
                    if (d >= ' ' || d is '\t' or '\n')
                    {
                        result.Append(d);
                    }
                }

                return result.ToString();
            }
        }

        return text;
    }
}
