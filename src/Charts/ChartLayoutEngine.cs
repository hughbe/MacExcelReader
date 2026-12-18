using MacExcelReader.Rendering;

namespace MacExcelReader.Charts;

/// <summary>
/// How Excel 1.00 lays a chart out when it draws it (<c>37.03</c>–<c>37.10</c>; docs/Display.md, "Laying out a
/// chart"): the chart area inside the drawing, the border, title and ticks, the provisional plot area it counts
/// tick labels against (<c>37.0a</c>), and the room the labels then take (<c>37.09</c>, <c>37.0e</c>). It works either
/// forward from the chart area, or back from the plot area Excel saved. Lengths are in twips; vertical coordinates
/// run upwards, so a box's top field is its lower edge. Text is measured in the device's dots and mapped onto the
/// twips as the drawing maps them (<see cref="ChartDevice"/>): 20 twips a pixel on screen.
/// </summary>
internal sealed class ChartLayoutEngine
{
    // A pixel at the screen's 72 dots to the inch, which a few lengths are counted in whatever the device: the width of
    // 0 a category label's slot keeps (37.2b), and the pixel a border, an axis title and the legend take beside their
    // boxes (g240c+18, +20: the larger of the device's inch over its resolutions, 20 for the screen and the ImageWriter).
    private const int ScreenPixel = 20;

    private readonly ChartDocument _document;
    private readonly Chart _chart;
    private readonly MacFontSet _fonts;
    private readonly LabelFont _valueFont;
    private readonly LabelFont _categoryFont;
    private readonly bool _scatter;

    // The release laying the chart out: 1.03 gives a new font descriptor the default font it reads from its
    // resources at start-up, Geneva 10, where 1.00 gives Geneva 9 (0d.10 in 1.03, 0f.10 in 1.00).
    private readonly ExcelVersion _version;

    // The language whose built-in formats the numbers on the axes and labels are shown in.
    private readonly ExcelLanguage _language;

    // The device the chart is drawn on: how its dots map onto the drawing's twips, and the font sizes it draws in.
    private readonly ChartDevice _device;

    public ChartLayoutEngine(ChartDocument document, Chart chart, MacFontSet fonts, ExcelVersion version = ExcelVersion.Excel100, ChartDevice? device = null, ExcelLanguage? language = null)
    {
        _version = version;
        _language = language ?? ExcelLanguage.For(version);
        _document = document;
        _chart = chart;
        _fonts = fonts;
        _device = device ?? ChartDevice.Screen;
        _valueFont = GetFont(chart.ValueAxis);
        _categoryFont = GetFont(chart.CategoryAxis);
        _scatter = chart.Type == ChartType.Scatter;
    }

    // A rectangle as 37.0f shrinks it: vertical coordinates upwards from the chart area's foot.
    private record struct Rect(int Top, int Left, int Bottom, int Right)
    {
        public readonly int Height => Top - Bottom;

        public readonly int Width => Right - Left;
    }

    // The size of an axis's largest label box.
    private readonly record struct Extent(int Height, int Width);

    /// <summary>The value axis's label font, as Excel sets it to measure and draw the labels.</summary>
    internal LabelFont ValueFont => _valueFont;

    /// <summary>The category axis's label font.</summary>
    internal LabelFont CategoryFont => _categoryFont;

    /// <summary>The room, in pixels, the value axis's number labels are formatted in (37.2c).</summary>
    internal int ValueLabelRoom(ChartBox area, int plotWidth)
    {
        var scale = _chart.ValueScale;
        int slot = _chart.IsBar
            ? plotWidth / Math.Max(1, (int)(scale.MajorUnit == 0 ? 1 : (scale.Maximum - scale.Minimum) / scale.MajorUnit))
            : area.Width / 4;
        return Math.Max(_device.DotsAcross(slot), 4 * _valueFont.Measure("0"));
    }

    /// <summary>The layout Excel draws the chart with, worked forward from its chart area (or the default one).</summary>
    public ChartLayout LayOut()
    {
        var (area, top, left) = GetChartArea();
        var rect = new Rect(area.Height, 0, 0, area.Width);
        Border(ref rect, area);
        Title(ref rect, area);
        int belowTitle = rect.Top;
        Legend(ref rect, area);
        int tick = Math.Min(rect.Height, rect.Width) / 70;
        _hasSeries = !_document.SeriesOf(_chart).IsEmpty;
        if (_chart.Type == ChartType.Pie)
        {
            return LayOutPie(rect, area, top, left, tick, belowTitle);
        }

        AxisTitles(ref rect, area);
        if (!_hasSeries)
        {
            // 37.08: a chart without series (an overlay's) plots in the room left (37.10).
            return new ChartLayout(area, top, left, new ChartBox((short)rect.Bottom, (short)rect.Left, (short)rect.Height, (short)rect.Width),
                (short)tick, 0, 0, (short)(Math.Max(belowTitle, rect.Top) - rect.Top));
        }

        var provisional = rect;
        int valueSpaces = Count(category: false, provisional.Height, provisional.Width);
        int categorySpaces = Count(category: true, provisional.Height, provisional.Width);

        // 37.08: the scales are worked out first; the labels are measured from them in the plot area's width, and the
        // left and right taken off, then the bottom and top.
        var valueLabels = MeasureNumbers(_chart.ValueAxis, _chart.ValueScale, _valueFont, _chart.IsBar, provisional.Width, area);
        var categoryLabels = MeasureCategoryLabels(provisional.Width, area);
        int leftRoom = Room(vertical: false, valueLabels, categoryLabels, provisional.Width, tick, highSide: false);
        int rightRoom = Room(vertical: false, valueLabels, categoryLabels, provisional.Width, tick, highSide: true);
        Shrink(ref rect, area, leftRoom, vertical: false, highSide: false);
        Shrink(ref rect, area, rightRoom, vertical: false, highSide: true);
        // 37.09 measures again the labels along the top and bottom: a bar chart's value labels, otherwise the category
        // labels, in the plot area's new width.
        if (_chart.IsBar)
        {
            valueLabels = MeasureNumbers(_chart.ValueAxis, _chart.ValueScale, _valueFont, horizontal: true, rect.Width, area);
        }
        else
        {
            categoryLabels = MeasureCategoryLabels(rect.Width, area);
        }

        int bottomRoom = Room(vertical: true, valueLabels, categoryLabels, provisional.Height, tick, highSide: false);
        int topRoom = Room(vertical: true, valueLabels, categoryLabels, provisional.Height, tick, highSide: true);
        Shrink(ref rect, area, bottomRoom, vertical: true, highSide: false, raiseTop: true);
        Shrink(ref rect, area, topRoom, vertical: true, highSide: true);
        var plot = new ChartBox((short)rect.Bottom, (short)rect.Left, (short)rect.Height, (short)rect.Width);
        return new ChartLayout(area, top, left, plot, (short)tick, valueSpaces, categorySpaces, (short)(Math.Max(belowTitle, rect.Top) - rect.Top));
    }

    // 37.03's pass for a pie with its labels: the room the title and legend leave is the plot area (37.10); with
    // series, the labels' room comes off it (56.09) and the pie takes the largest square in the middle (56.03).
    private ChartLayout LayOutPie(Rect rect, ChartBox area, int top, int left, int tick, int belowTitle)
    {
        _pieLabelRoom = null;
        if (_document.SeriesOf(_chart).IsEmpty)
        {
            return new ChartLayout(area, top, left, new ChartBox((short)rect.Bottom, (short)rect.Left, (short)rect.Height, (short)rect.Width),
                (short)tick, 0, 0, (short)(Math.Max(belowTitle, rect.Top) - rect.Top));
        }

        // 56.09: across, the widest label and a sixteenth of the room; down, half the tallest label (a category label
        // and a value label stacked when the slices have both) and a sixteenth of the room, at least 300 twips. Each
        // comes off both sides.
        var (down, across) = PieLabelSize(area);
        across += rect.Width / 16;
        down = Math.Max(down / 2 + rect.Height / 16, PieLeastLabelRoom);
        int above = rect.Top;
        Shrink(ref rect, area, down, vertical: true, highSide: true);
        above -= rect.Top;
        Shrink(ref rect, area, down, vertical: true, highSide: false);
        Shrink(ref rect, area, across, vertical: false, highSide: true);
        Shrink(ref rect, area, across, vertical: false, highSide: false);
        _pieLabelRoom = (across, above);

        // 56.03: no smaller than two pixels.
        int size = Math.Max(Math.Min(rect.Width, rect.Height), 2 * ScreenPixel);
        var plot = new ChartBox((short)((rect.Top + rect.Bottom - size) / 2), (short)((rect.Left + rect.Right - size) / 2), (short)size, (short)size);
        return new ChartLayout(area, top, left, plot, (short)tick, 0, 0, (short)(Math.Max(belowTitle, rect.Top) - rect.Top));
    }

    // 56.09: the least room a pie's labels take above and below it.
    private const int PieLeastLabelRoom = 300;

    // What the last pie layout took off for its labels (56.09): across each side, and above, which Excel saves.
    private (int Across, int Above)? _pieLabelRoom;

    // The box of a pie's widest and tallest labels, in twips: the categories' labels in the category axis's font when a
    // slice has a series label (37.2b, every category in a fifth of the chart area's width), and its data labels when
    // one has point labels (56.0a), each laid out as a text object (33.1d).
    private Extent PieLabelSize(ChartBox area)
    {
        bool seriesLabels = false, pointLabels = false;
        int count = CategoryCount();
        for (int i = 0; i < count; i++)
        {
            var format = PointFormat(i);
            seriesLabels |= format.SeriesLabel;
            pointLabels |= format.PointLabels;
        }

        int slot = area.Width / 5;
        int height = 0, width = 0;
        if (seriesLabels)
        {
            (height, width) = MeasurePieCategories(slot);
        }

        if (pointLabels)
        {
            var labels = MeasurePieValues(slot);
            width = Math.Max(width, labels.Width);
            height += labels.Height;
        }

        return new Extent(height, width);
    }

    // 37.2b for a pie: every category's label wrapped in the slot.
    private Extent MeasurePieCategories(int slot)
    {
        var first = _document.SeriesOf(_chart)[0];
        int step = Math.Max(1, (int)_chart.CategoriesBetweenTickLabels);
        if (first.SeriesType != ChartSeriesType.Text && first.CategoriesHeldAs == ChartReferenceKind.None)
        {
            return MeasureLongestNumber(_categoryFont, slot, 1, CategoryCount() / step * step, 1);
        }

        int room = _device.DotsAcross(slot);
        Span<char> number = stackalloc char[ExcelValueFormatter.GeneralSize(64)];
        int lines = 0, widest = 0;
        for (int i = 0; i < first.PointCount; i++)
        {
            scoped ReadOnlySpan<char> text;
            if (first.SeriesType == ChartSeriesType.Text)
            {
                text = i < first.CategoryTexts.Count ? first.CategoryTexts[i] : default;
            }
            else
            {
                double value = i < first.CategoryValues.Count ? first.CategoryValues[i].ToDouble() : i + 1;
                int format = LabelFormat(first, i, categories: true);
                text = format == 0
                    ? number[..FormatInRoom(value, Math.Max(room, 4 * _categoryFont.Measure("0")), _categoryFont, number, _language.International.DecimalSeparator)]
                    : ExcelValueFormatter.Format(value, format, _document.NumberFormatSource, _version, _language);
            }

            var (labelLines, labelWidth) = Wrap(text, room, _categoryFont);
            lines = Math.Max(lines, labelLines);
            widest = Math.Max(widest, labelWidth);
        }

        return Box(lines, widest, _categoryFont);
    }

    // 56.0a: each slice's point label wrapped in the slot.
    private Extent MeasurePieValues(int slot)
    {
        var font = GetTextFont(_chart.PointLabelTemplate);
        int room = _device.DotsAcross(slot);
        int height = 0, width = 0;
        int count = CategoryCount();
        for (int i = 0; i < count; i++)
        {
            if (!PointFormat(i).PointLabels)
            {
                continue;
            }

            var (lines, textWidth) = Wrap(PieValueLabel(i), room, font);
            var box = Box(Math.Max(1, lines), textWidth, font);
            height = Math.Max(height, box.Height);
            width = Math.Max(width, box.Width);
        }

        return new Extent(height, width);
    }

    /// <summary>
    /// A pie slice's point label (56.0b, 56.0c): its value in the series' format, or with percentages its share of the
    /// total in 0.00% (`Draw Pie Percent Thirds`: 33.33%).
    /// </summary>
    internal string PieValueLabel(int index)
    {
        var series = _document.SeriesOf(_chart)[0];
        var values = series.Values;
        double value = index < values.Count ? values[index].ToDouble() : 0;
        if (PointFormat(index).PercentLabels)
        {
            double total = 0;
            foreach (var each in values)
            {
                total += Math.Abs(each.ToDouble());
            }

            double share = total == 0 ? 0 : Math.Abs(value) * 100 / total;
            return Math.Round(share, 2, MidpointRounding.AwayFromZero).ToString("0.00", System.Globalization.CultureInfo.InvariantCulture) + "%";
        }

        Span<char> number = stackalloc char[256];
        int length = FormatNumberLabel(value, 1000, GetTextFont(_chart.PointLabelTemplate), LabelFormat(series, index, categories: false), number, _document.NumberFormatSource, _language);
        return number[..length].ToString();
    }

    // A series' format, or for a pie a slice's: its own, or the chart's default.
    private ChartPointFormat PointFormat(int index)
    {
        foreach (var format in _chart.PointFormats)
        {
            if (format.SeriesOrPoint == index)
            {
                return format;
            }
        }

        return _chart.DefaultSeriesFormat;
    }

    // What the last LayOut found for the titles and the legend, which Save places: the chart title's box, each axis
    // title's box and the edge of the room it was laid out against, and the legend's size and the room before it.
    private Extent _titleBox;
    private readonly (ChartText? Text, Extent Box, bool Beside, int Edge)[] _axisTitles = new (ChartText?, Extent, bool, int)[2];
    private (int Height, int Width, Rect Room)? _legend;

    // Whether the last layout had series to plot.
    private bool _hasSeries = true;

    /// <summary>
    /// Writes a layout from <see cref="LayOut"/> into the chart as Excel does when it draws it: the chart and plot
    /// areas, the margins, the gap above the plot area (37.03, 37.10), the tick lengths, where each axis's line stands
    /// (37.02, 37.22), the legend's box (57.04, 57.05), and each title's box, placed as Excel places it when it draws the
    /// title (33.05).
    /// </summary>
    internal void Save(ChartLayout layout)
    {
        var chart = _chart;
        chart.ChartArea.Box = layout.ChartArea;
        chart.DrawingMargins = ((short)layout.TopMargin, (short)layout.LeftMargin);
        chart.PlotArea.Box = layout.PlotArea;
        chart.GapAbovePlot = layout.GapAbovePlot;
        chart.ValueAxis.TickLength = layout.TickLength;
        chart.CategoryAxis.TickLength = layout.TickLength;
        var plot = layout.PlotArea;
        if (_pieLabelRoom is { } labels)
        {
            // 56.09 keeps the room it took for a pie's labels where an axis keeps its labels' place.
            chart.CategoryAxis.TickLabelsAt = (short)labels.Across;
            chart.ValueAxis.TickLabelsAt = (short)labels.Above;
        }

        if (_hasSeries)
        {
            chart.CategoryAxis.LineAt = AxisLine(chart.CategoryAxis, categoryHere: true, vertical: !chart.IsBar, plot);
            chart.ValueAxis.LineAt = AxisLine(chart.ValueAxis, categoryHere: false, vertical: chart.IsBar, plot);
        }
        else if (chart.Type != ChartType.Pie)
        {
            // 37.08 clears the tick labels' places of a chart without series and draws no axes.
            chart.CategoryAxis.TickLabelsAt = 0;
            chart.ValueAxis.TickLabelsAt = 0;
        }
        var area = layout.ChartArea;
        foreach (var text in chart.Texts)
        {
            if (text.Kind == ChartTextKind.ChartTitle && !text.IsAutomaticText && text.Text is { Length: > 0 })
            {
                // 33.05: centred over the plot area, its foot on the gap above it and 5% of the chart area's height up,
                // raised by half its shadow.
                text.HorizontalPosition = TitlePosition;
                int shadow = Shadow(text.Area, area);
                text.Area.Box = new ChartBox(
                    (short)(plot.Top + plot.Height + layout.GapAbovePlot + area.Height * TitlePosition / 100 + (shadow >> 1)),
                    (short)((2 * plot.Left + plot.Width) / 2 - (_titleBox.Width >> 1)), (short)_titleBox.Height, (short)_titleBox.Width);
                break;
            }
        }

        foreach (var (text, box, beside, edge) in _axisTitles)
        {
            if (text is null)
            {
                continue;
            }

            // 33.05, 33.06: a pixel in from the edge of the room it took, centred along the plot area.
            text.Area.Box = beside
                ? new ChartBox((short)((2 * plot.Top + plot.Height) / 2 - (box.Height >> 1)), (short)(edge + ScreenPixel), (short)box.Height, (short)box.Width)
                : new ChartBox((short)(edge + ScreenPixel), (short)((2 * plot.Left + plot.Width) / 2 - (box.Width >> 1)), (short)box.Height, (short)box.Width);
        }

        if (_legend is { } legend)
        {
            chart.LegendArea.Box = LegendBox(legend.Height, legend.Width, legend.Room, plot, area);
        }
    }

    // The position 33.05 gives a chart title: 5% of the chart area's height.
    private const int TitlePosition = 5;

    // 37.22: an axis's line, its distance from the plot area's foot or left edge along the other axis.
    private short AxisLine(ChartAxis axis, bool categoryHere, bool vertical, ChartBox plot)
        => (short)((vertical ? plot.Top : plot.Left) + AxisDistance(axis, categoryHere, vertical, vertical ? plot.Height : plot.Width, fromSaved: false));

    // 57.04 puts the legend at the edge of the room it took: at the top of it, or in the corner and on the right its
    // shadow and a pixel in from the right, or at the bottom its shadow and a pixel up, centred across the room; 57.05
    // centres it along the plot area, at the top or bottom across it and on the right up and down, when it is no longer
    // than the plot area, and keeps it on the chart area.
    private ChartBox LegendBox(int height, int width, Rect room, ChartBox plot, ChartBox area)
    {
        height = Math.Min(height, area.Height);
        int shadow = _chart.LegendArea.HasShadow ? Math.Min(area.Height, area.Width) / 40 : 0;
        int top, left;
        switch (_chart.LegendPosition)
        {
            case LegendPosition.Bottom:
                (top, left) = (room.Bottom + shadow + ScreenPixel, (room.Left + room.Right - width) / 2);
                break;
            case LegendPosition.Top:
                (top, left) = (room.Top - height, (room.Left + room.Right - width) / 2);
                break;
            default:
                (top, left) = (room.Top - height, room.Right - width - shadow - ScreenPixel);
                break;
        }

        switch (_chart.LegendPosition)
        {
            case LegendPosition.Bottom or LegendPosition.Top when width <= plot.Width:
                left = (plot.Width - width) / 2 + plot.Left;
                break;
            case LegendPosition.Vertical when height <= plot.Height:
                top = (plot.Height - height) / 2 + plot.Top;
                break;
        }

        return new ChartBox((short)Math.Max(top, 0), (short)Math.Max(left, 0), (short)height, (short)width);
    }

    /// <summary>The number of tick labels Excel reckoned fit, worked back from the plot area it saved.</summary>
    public int GetLabelSpacesFromSaved(bool category)
    {
        var area = _chart.ChartArea.Box;
        var valueLabels = MeasureNumbers(_chart.ValueAxis, _chart.ValueScale, _valueFont, _chart.IsBar, _chart.PlotArea.Box.Width, area);
        var categoryLabels = MeasureCategoryLabels(_chart.PlotArea.Box.Width, area);
        bool horizontal = _chart.IsBar ^ category;
        return Count(category,
            horizontal ? 0 : ProvisionalFromSaved(vertical: true, valueLabels, categoryLabels),
            horizontal ? ProvisionalFromSaved(vertical: false, valueLabels, categoryLabels) : 0);
    }

    /// <summary>The size of an axis's largest tick label box, as the chart was saved.</summary>
    public (int Height, int Width) GetTickLabelSize(bool category)
    {
        var extent = category
            ? MeasureCategoryLabels(_chart.PlotArea.Box.Width, _chart.ChartArea.Box)
            : MeasureNumbers(_chart.ValueAxis, _chart.ValueScale, _valueFont, _chart.IsBar, _chart.PlotArea.Box.Width, _chart.ChartArea.Box);
        return (extent.Height, extent.Width);
    }

    // 37.0a: along a vertical axis the height less two of the other axis's label heights over a label height; along a
    // horizontal one (a bar chart's value axis, a scatter chart's X axis) the width over three widths of 0.
    private int Count(bool category, int height, int width)
    {
        var (own, other) = category ? (_categoryFont, _valueFont) : (_valueFont, _categoryFont);
        return _chart.IsBar ^ category
            ? width / Math.Max(1, 3 * _device.TwipsAcross(own.Measure("0")))
            : (height - 2 * _device.TwipsDown(other.Height)) / Math.Max(1, _device.TwipsDown(own.Height));
    }

    // 37.03: the saved chart area and margins, or for a chart Excel has not drawn, 15/16 of the drawing's width by
    // 23/25 of its height, centred.
    private (ChartBox Area, int Top, int Left) GetChartArea()
    {
        var box = AreaChart.ChartArea.Box;
        if (box.Height > 0 && box.Width > 0)
        {
            var (top, left) = AreaChart.DrawingMargins;
            return (box, top, left);
        }

        int width = _document.ChartWidth * 15 / 16, height = _document.ChartHeight * 23 / 25;
        return (new ChartBox(0, 0, (short)height, (short)width), (_document.ChartHeight - height) / 2, (_document.ChartWidth - width) / 2);
    }

    // 37.04: a border takes its weight plus two pixels off the left and top, and the right and bottom; a shadow a
    // fortieth of the chart area's smaller side more off the right and bottom (Draw Chart Area Border samples).
    private static void Border(ChartAreaFormat format, ref Rect rect, ChartBox area)
    {
        bool border = format.Border.Pattern != ChartPattern.None;
        if (!border && !format.HasShadow)
        {
            return;
        }

        int thickness = ((border ? (int)format.Border.Weight : -1) + 2) * ScreenPixel;
        int across = thickness, down = thickness;
        if (border)
        {
            Shrink(ref rect, area, across, vertical: false, highSide: false);
            Shrink(ref rect, area, down, vertical: true, highSide: true);
        }

        if (format.HasShadow)
        {
            int shadow = Math.Min(area.Width, area.Height) / 40;
            across += shadow;
            down += shadow;
        }

        Shrink(ref rect, area, across, vertical: false, highSide: true);
        Shrink(ref rect, area, down, vertical: true, highSide: false);
    }

    private void Border(ref Rect rect, ChartBox area) => Border(AreaChart.ChartArea, ref rect, area);

    // 37.00: an overlay is laid out in the main chart's area, with its border, shadow and margins, under the main chart's
    // title and beside its axis titles, placed as the main chart's bar setting places them (37.07, 37.05).
    private Chart AreaChart => _document.OverlayChart == _chart ? _document.MainChart : _chart;

    // 37.07: the title, laid out four-fifths of the chart area wide, takes its box and 5% of the chart area's height
    // off the top. With no title text of its own, a chart of one named series is titled with the series' name, but not
    // when an overlay holds series too.
    private void Title(ref Rect rect, ChartBox area)
    {
        ChartText? title = null;
        foreach (var text in AreaChart.Texts)
        {
            if (text.Kind == ChartTextKind.ChartTitle)
            {
                title = text;
                break;
            }
        }

        ReadOnlySpan<char> content;
        LabelFont font;
        if (title is { IsAutomaticText: false })
        {
            content = title.Text;
            font = GetTextFont(title);
        }
        else
        {
            // 37.07: the main chart's one series, in the overlay's pass too, and none in the overlay (33.0c).
            var series = _document.SeriesOf(_document.MainChart);
            if (series.Length != 1 || series[0].Name.Length == 0 || _document.OverlayChart is { } overlay && _document.SeriesOf(overlay).Length > 0)
            {
                return;
            }

            // The automatic title's font is the template text object's (37.07, 0f.0d; docs/Display.md).
            content = series[0].Name;
            font = title is null ? AutomaticTitleFont : GetTextFont(title);
        }

        if (title is not null)
        {
            _titleBox = TextBox(title, content, area.Width * 4 / 5, font);
        }

        int box = title is null
            ? _device.TwipsDown(Wrap(content, _device.DotsAcross(area.Width * 4 / 5), font).Lines * font.LineHeight + 2)
            : _titleBox.Height + Shadow(title.Area, area);
        Shrink(ref rect, area, box + area.Height * 5 / 100, vertical: true, highSide: true);
    }

    // 57.03, 57.04: the legend. Its entries are the series' names, or a single series' categories (not in an area chart
    // or with an overlay's series); each is a key, as wide as the font's ascent and widest character, and the text,
    // with a pixel of margin all round. Spaced 80 twips apart, a vertical legend (right, or in the corner) stacks them;
    // otherwise they go in as many columns as fit the chart area's width, rows as even as they can be, no more than
    // half the chart area high. The legend's box and 20 twips come off the bottom, the top, the right, or in the corner
    // the right and the top; a corner legend more than half the chart area high goes on the right.
    private void Legend(ref Rect rect, ChartBox area)
    {
        if (_document.OverlayChart == _chart)
        {
            // 57.03, 57.04: an overlay's pass takes the room of the main chart's legend.
            var main = new ChartLayoutEngine(_document, _document.MainChart, _fonts, _version, _device, _language);
            main.Legend(ref rect, area);
            if (_chart.HasLegend)
            {
                _legend = main._legend;
            }

            return;
        }

        if (!_chart.HasLegend || !HasAnySeries())
        {
            return;
        }

        var position = _chart.LegendPosition;
        int height, width;
        var saved = _chart.LegendArea.Box;
        if (!_chart.LegendArea.AutomaticSize && saved.Height > 0)
        {
            (height, width) = (saved.Height, saved.Width);
        }
        else
        {
            (height, width) = LegendSize(area, position is LegendPosition.Vertical or LegendPosition.Corner);
        }

        _legend = (height, width, rect);

        // The legend takes its box, its shadow (a fortieth of the chart area's smaller side) and a pixel (57.04, 38.02).
        int shadow = _chart.LegendArea.HasShadow ? Math.Min(area.Height, area.Width) / 40 : 0;
        int down = height + shadow + ScreenPixel, across = width + shadow + ScreenPixel;

        // Excel 1.5 gives a legend at the side 120 twips more room across (5e.04 in 1.5).
        if (_version >= ExcelVersion.Excel150)
        {
            across += 120;
        }
        switch (position)
        {
            case LegendPosition.Bottom:
                Shrink(ref rect, area, down, vertical: true, highSide: false);
                break;
            case LegendPosition.Top:
                Shrink(ref rect, area, down, vertical: true, highSide: true);
                break;
            case LegendPosition.Corner when area.Height / 2 > height:
                Shrink(ref rect, area, across, vertical: false, highSide: true);
                Shrink(ref rect, area, down, vertical: true, highSide: true);
                break;
            default:
                Shrink(ref rect, area, across, vertical: false, highSide: true);
                break;
        }
    }

    private (int Height, int Width) LegendSize(ChartBox area, bool stacked)
    {
        var legend = GetLegendLayout(area, stacked);
        if (stacked)
        {
            return (Math.Min(legend.Total + legend.Spacing, short.MaxValue), legend.Widest + 2 * legend.Spacing);
        }

        int rows = (legend.Entries - 1) / legend.Columns + 1;
        return (Math.Min(rows * (legend.Spacing + legend.Tallest) + legend.Spacing, area.Height / 2), legend.Columns * (legend.Spacing + legend.Widest) + legend.Spacing);
    }

    /// <summary>
    /// How the legend's entries are laid out (57.01): the spacing between them, the key's width in pixels, the
    /// room each entry's text wraps in (pixels), the widest and tallest entry's box and the stacked entries' total
    /// height in twips, and how many columns a legend across fits.
    /// </summary>
    internal readonly record struct LegendLayout(int Spacing, int Key, int TextRoom, int Entries, bool Categories, int Widest, int Tallest, int Total, int Columns);

    internal LegendLayout GetLegendLayout(ChartBox area, bool stacked)
    {
        var font = GetLegendFont();
        int spacing = _chart.LegendSpacing;
        bool categories = LegendShowsCategories();
        int entries = categories ? CategoryCount() : CountLegendSeries();
        int limit = stacked ? area.Width / 3 : Math.Max(area.Width / 5, (area.Width - spacing) / Math.Max(1, entries) - spacing);
        // 33.1d: the key takes no more than the room.
        int key = Math.Min(_device.DotsAcross(limit), LegendKey(font));

        // Each entry's box (57.01): the text wrapped beside its key, a pixel of margin all round.
        int total = 0, tallest = 0, widest = 0;
        Span<char> number = stackalloc char[ExcelValueFormatter.GeneralSize(20)];
        for (int i = 0; i < entries; i++)
        {
            var (boxHeight, boxWidth) = LegendEntrySize(i, key, _device.DotsAcross(limit) - key, number);
            total = Math.Min(total + spacing + boxHeight, short.MaxValue);
            tallest = Math.Max(tallest, boxHeight);
            widest = Math.Max(widest, boxWidth);
        }

        int columns = Math.Clamp((area.Width - spacing) / (spacing + widest), 1, Math.Max(1, entries));
        int rows = (entries - 1) / columns + 1;
        if (columns > 1 && (entries - 1) / (columns - 1) + 1 == rows)
        {
            columns--;
        }

        return new LegendLayout(spacing, key, _device.DotsAcross(limit) - key, entries, categories, widest, tallest, total, columns);
    }

    /// <summary>
    /// A legend entry's box in twips (33.1d): its text wrapped in the room beside its key, the key's width and a pixel of
    /// margin all round.
    /// </summary>
    internal (int Height, int Width) LegendEntrySize(int index, int key, int room, Span<char> number)
    {
        var font = GetLegendFont();
        scoped ReadOnlySpan<char> text = LegendShowsCategories() ? CategoryLabel(index, number) : LegendSeriesName(index);
        var (lines, textWidth) = Wrap(text, room, font);
        return (_device.TwipsDown((lines == 0 ? font.Font.Ascent : lines * font.LineHeight) + 2), _device.TwipsAcross(textWidth + key + 2));
    }

    // The room a legend entry's key takes in its box (33.1d): the key's width (below) less its pixel, and the font's
    // widest character, a pixel more in bold (GetFontInfo).
    private int LegendKey(LabelFont font) => LegendKeyWidth(font.Font.Ascent) - 1 + font.Font.WidMax + (font.Bold ? 1 : 0);

    /// <summary>
    /// The width of a legend entry's key (33.16): the font's ascent, scaled from the device's vertical dots to its
    /// horizontal ones as the drawing's resolutions stand (g240c+4, +6), and a pixel.
    /// </summary>
    internal int LegendKeyWidth(int ascent) => ascent * _device.KeyNumerator / _device.KeyDenominator + 1;

    /// <summary>A legend entry's text: a series' name, or a category's label.</summary>
    internal ReadOnlySpan<char> LegendText(int index, Span<char> number)
        => LegendShowsCategories() ? CategoryLabel(index, number) : LegendSeriesName(index);

    /// <summary>A category's label: its text, or its number in General.</summary>
    internal ReadOnlySpan<char> CategoryText(int index, Span<char> number) => CategoryLabel(index, number);

    /// <summary>The legend's font.</summary>
    internal LabelFont LegendFont => GetLegendFont();

    // A single series' legend lists its categories, unless the chart is an area chart or an overlay has series.
    private bool LegendShowsCategories()
        => _document.SeriesOf(_document.MainChart).Length == 1 && _document.MainChart.Type != ChartType.Area
            && (_document.OverlayChart is null || _document.SeriesOf(_document.OverlayChart).IsEmpty);

    private bool HasAnySeries()
    {
        foreach (var chart in _document.Charts)
        {
            if (!_document.SeriesOf(chart).IsEmpty)
            {
                return true;
            }
        }

        return false;
    }

    private int CountLegendSeries()
    {
        int count = 0;
        foreach (var chart in _document.Charts)
        {
            count += _document.SeriesOf(chart).Length;
        }

        return count;
    }

    // The legend lists the main chart's series, then the overlay's.
    private ReadOnlySpan<char> LegendSeriesName(int index)
    {
        var main = _document.SeriesOf(_document.MainChart);
        if (index < main.Length)
        {
            return main[index].Name;
        }

        return _document.OverlayChart is { } overlay ? _document.SeriesOf(overlay)[index - main.Length].Name : default;
    }

    // A category's label: its text, or its number in General.
    private ReadOnlySpan<char> CategoryLabel(int index, Span<char> number)
    {
        var first = _document.SeriesOf(_document.MainChart)[0];
        if (first.SeriesType == ChartSeriesType.Text)
        {
            return index < first.CategoryTexts.Count ? first.CategoryTexts[index] : default;
        }

        double value = index < first.CategoryValues.Count ? first.CategoryValues[index].ToDouble() : index + 1;
        return number[..ExcelValueFormatter.FormatGeneral(value, 20, number, _language.International.DecimalSeparator)];
    }

    // 37.05, 37.06: the axis titles, the category axis's first. A title beside the plot area (the value axis's,
    // or a bar chart's category axis's) is laid out a fifth of the chart area wide and takes its width and 20
    // twips off the left; one below it, half the chart area wide, takes its height and 20 twips off the bottom.
    // Vertical text swaps the widths.
    private void AxisTitles(ref Rect rect, ChartBox area)
    {
        AxisTitle(ref rect, area, ChartTextKind.CategoryAxisTitle, beside: AreaChart.IsBar);
        AxisTitle(ref rect, area, ChartTextKind.ValueAxisTitle, beside: !AreaChart.IsBar);
    }

    private void AxisTitle(ref Rect rect, ChartBox area, ChartTextKind kind, bool beside)
    {
        ChartText? title = null;
        foreach (var text in AreaChart.Texts)
        {
            if (text.Kind == kind)
            {
                title = text;
                break;
            }
        }

        if (title is null || title.IsAutomaticText || title.Text is not { } content)
        {
            return;
        }

        var box = TextBox(title, content, area.Width / (beside ^ title.IsVertical ? 5 : 2), GetTextFont(title));
        int shadow = Shadow(title.Area, area);
        _axisTitles[kind == ChartTextKind.CategoryAxisTitle ? 0 : 1] = (title, box, beside, beside ? rect.Left : rect.Bottom);
        if (beside)
        {
            Shrink(ref rect, area, box.Width + shadow + ScreenPixel, vertical: false, highSide: false);
        }
        else
        {
            Shrink(ref rect, area, box.Height + shadow + ScreenPixel, vertical: true, highSide: false);
        }
    }

    // The plot length along one dimension before the labels were laid out: the saved length plus the room 37.0e took
    // on each side, which depends on where the axis crosses, so it is worked out until it settles.
    private int ProvisionalFromSaved(bool vertical, Extent valueLabels, Extent categoryLabels)
    {
        var box = _chart.PlotArea.Box;
        int saved = vertical ? box.Height : box.Width;
        var area = _chart.ChartArea.Box;
        if (saved == (vertical ? area.Height : area.Width) / 4)
        {
            // Shrink stopped the plot area at a quarter of the chart area, so the labels' room cannot be added back:
            // the provisional rectangle is the one before them (`Chart Size Zero`, 40 pixels square).
            var rect = new Rect(area.Height, 0, 0, area.Width);
            Border(ref rect, area);
            Title(ref rect, area);
            Legend(ref rect, area);
            AxisTitles(ref rect, area);
            return vertical ? rect.Height : rect.Width;
        }

        int length = saved;
        for (int i = 0; i < 8; i++)
        {
            int next = saved + Room(vertical, valueLabels, categoryLabels, length, tick: null, highSide: false)
                + Room(vertical, valueLabels, categoryLabels, length, tick: null, highSide: true);
            if (next == length)
            {
                break;
            }

            length = next;
        }

        return length;
    }

    // 37.0e: the room taken on one side of the plot area for the labels and ticks along it. With no tick length given,
    // the saved one is taken, and the axis's position as it was saved.
    private int Room(bool vertical, Extent valueLabels, Extent categoryLabels, int length, int? tick, bool highSide)
    {
        int margin = vertical ? 0 : 100;
        ChartAxis axis;
        int labels;
        int? overhang;
        bool reverse;
        bool categoryHere = _chart.IsBar ^ vertical;
        if (categoryHere)
        {
            // The category axis's labels lie along these sides, the value axis's overhang the ends.
            axis = _chart.CategoryAxis;
            labels = Size(categoryLabels) + margin;
            overhang = Size(valueLabels);
            reverse = _chart.ValueScale.ValuesInReverseOrder;
        }
        else
        {
            axis = _chart.ValueAxis;
            labels = Size(valueLabels) + margin;
            overhang = _chart.ValueAxisCrossesBetweenCategories && !_scatter ? null : Size(categoryLabels);
            reverse = _scatter && _chart.XScale is { } x ? x.ValuesInReverseOrder : _chart.CategoriesInReverseOrder;
            if (axis.TickLabelPosition == TickLabelPosition.NextToAxis)
            {
                reverse ^= _chart.ValueAxisCrossesAtMaximumCategory;
            }
        }

        int room = 0;
        var position = axis.TickLabelPosition;
        if (reverse == highSide)
        {
            if (position == TickLabelPosition.NextToAxis)
            {
                // The labels sit by the axis line, so they take only what reaches past this side.
                int distance = AxisDistance(axis, categoryHere, vertical, length, fromSaved: tick is null);
                room = Math.Max(labels - (highSide ? length - distance : distance), 0);
            }
            else if (position == TickLabelPosition.Low)
            {
                room = labels;
            }
        }
        else if (position == TickLabelPosition.High)
        {
            room = labels;
        }

        if (overhang is { } other)
        {
            room = Math.Max(room, other / 2);
        }

        return room + 2 * (tick ?? axis.TickLength);

        int Size(Extent extent) => vertical ? extent.Height : extent.Width;
    }

    // How far an axis line lies from the low side of the plot area: in proportion as it was saved, or worked out
    // from where the other axis's scale crosses (37.22).
    private int AxisDistance(ChartAxis axis, bool categoryHere, bool vertical, int length, bool fromSaved)
    {
        if (fromSaved)
        {
            var box = _chart.PlotArea.Box;
            int savedLength = vertical ? box.Height : box.Width;
            int savedDistance = axis.LineAt - (vertical ? box.Top : box.Left);
            return savedLength == 0 ? 0 : (int)((long)savedDistance * length / savedLength);
        }

        double fraction;
        if (categoryHere)
        {
            // The category axis lies where the value axis crosses its scale.
            fraction = Fraction(_chart.ValueScale);
        }
        else if (_scatter && _chart.XScale is { } x)
        {
            fraction = Fraction(x);
        }
        else if (_chart.ValueAxisCrossesAtMaximumCategory)
        {
            fraction = 1;
        }
        else
        {
            int categories = CategoryCount();
            int at = Math.Max(1, (int)_chart.ValueAxisCrossesAtCategory) - 1;
            int spans = _chart.ValueAxisCrossesBetweenCategories ? categories : categories - 1;
            fraction = spans <= 0 ? 0 : Math.Min(1, (double)at / spans);
            if (_chart.CategoriesInReverseOrder)
            {
                fraction = 1 - fraction;
            }
        }

        return (int)(fraction * length);

        static double Fraction(ChartScale scale)
        {
            double range = scale.Maximum - scale.Minimum;
            double f = range == 0 ? 0 : Math.Clamp((scale.CrossesAt - scale.Minimum) / range, 0, 1);
            return scale.ValuesInReverseOrder ? 1 - f : f;
        }
    }

    // 37.0f: takes room off one side of the rectangle, but never below a quarter of the chart area. Below the plot
    // area (raiseTop) the top first moves up as far as the chart area allows.
    private static void Shrink(ref Rect rect, ChartBox area, int amount, bool vertical, bool highSide, bool raiseTop = false)
    {
        if (vertical)
        {
            int least = area.Height / 4;
            if (highSide)
            {
                rect.Top -= amount;
                if (rect.Height < least)
                {
                    rect.Top = rect.Bottom + least;
                }

                return;
            }

            rect.Bottom += amount;
            if (rect.Height < least && raiseTop)
            {
                rect.Top = Math.Min(rect.Bottom + least, area.Height);
            }

            if (rect.Height < least)
            {
                rect.Bottom = rect.Top - least;
            }

            return;
        }

        int narrowest = area.Width / 4;
        if (highSide)
        {
            rect.Right -= amount;
            if (rect.Width < narrowest)
            {
                rect.Right = rect.Left + narrowest;
            }

            return;
        }

        rect.Left += amount;
        if (rect.Width < narrowest)
        {
            rect.Left = rect.Right - narrowest;
        }
    }

    // The number of categories: as Excel 1.00 or 1.03 last counted them, or else, as in a chart Excel 1.5 saved
    // (which writes the count as a word, leaving byte 4 0), the most points of any series (37.13).
    internal int CategoryCount()
    {
        if (_chart.CategoryCount > 0)
        {
            return _chart.CategoryCount;
        }

        int count = 0;
        foreach (var series in _document.SeriesOf(_chart))
        {
            count = Math.Max(count, series.PointCount);
        }

        return count;
    }

    // 37.2a, 37.2c: number labels. Excel formats the scale's minimum and maximum, and when the major unit is not
    // whole the minimum plus a unit and the maximum less one, in General with the room of the label's slot (at least
    // four 0s; 33.01, 19.0d), and lays the longest out in the slot. A horizontal axis shares the plot area's width
    // among its intervals; a vertical one has a quarter of the chart area's width. A logarithmic scale's labels are
    // the powers of ten at its ends.
    private Extent MeasureNumbers(ChartAxis axis, ChartScale scale, LabelFont font, bool horizontal, int plotWidth, ChartBox area)
    {
        if (!HasLabels(axis))
        {
            return default;
        }

        double min = scale.Minimum, max = scale.Maximum, unit = scale.MajorUnit;
        int slot;
        if (horizontal)
        {
            double intervals = scale.IsLogarithmic ? Math.Log10(ChartAutomaticScale.Pow10(Floor(max)) / ChartAutomaticScale.Pow10(Floor(min)))
                : unit == 0 ? 1 : (max - min) / unit;
            slot = plotWidth / Math.Max(1, (int)intervals);
        }
        else
        {
            slot = area.Width / 4;
        }

        if (scale.IsLogarithmic)
        {
            min = ChartAutomaticScale.Pow10(Floor(min));
            max = ChartAutomaticScale.Pow10(Floor(max));
        }

        return MeasureLongestNumber(font, slot, min, max, scale.IsLogarithmic ? 1 : unit, NumberLabelFormatFor(axis == _chart.CategoryAxis), _document.NumberFormatSource, _language);

        static int Floor(double value) => (int)Math.Floor(value);
    }

    // 37.2c: of the ends (and, for a unit that is not whole, the values a unit inside them), the label with the most
    // characters, laid out in the slot.
    private Extent MeasureLongestNumber(LabelFont font, int slot, double min, double max, double unit, int format = 0, ExcelDocument? formats = null, ExcelLanguage? language = null)
    {
        int room = Math.Max(_device.DotsAcross(slot), 4 * font.Measure("0"));
        Span<char> best = stackalloc char[256];
        Span<char> text = stackalloc char[256];
        int bestLength = FormatNumberLabel(min, room, font, format, best, formats, language);
        bool fractional = Math.Truncate(unit) - unit != 0;
        ReadOnlySpan<double> others = fractional ? [max, min + unit, max - unit] : [max];
        foreach (double value in others)
        {
            // A power of ten past the largest number has no label (a fixed logarithmic maximum of 500).
            if (!double.IsFinite(value))
            {
                continue;
            }

            int length = FormatNumberLabel(value, room, font, format, text, formats, language);
            if (length > bestLength)
            {
                text[..length].CopyTo(best);
                bestLength = length;
            }
        }

        var (lines, width) = Wrap(best[..bestLength], _device.DotsAcross(slot), font);
        return Box(lines, width, font);
    }

    /// <summary>
    /// The number format an axis's number labels take (37.3d): the first series' first point's, in its values format
    /// for the value axis or its categories' (X values') for a scatter chart's X axis; General when there is no series.
    /// </summary>
    internal int NumberLabelFormatFor(bool xAxis)
        => _document.SeriesOf(_chart) is { Length: > 0 } series ? LabelFormat(series[0], 0, xAxis) : 0;

    /// <summary>
    /// The number format a point's label takes (37.3d): its series' format for its values or categories. A user format
    /// (19 or more) is the source sheet's while it is open (37.35), and General without it; for cells whose formats
    /// differ (<see cref="ChartSeries.MixedFormats"/>) it is the format of the point's own cell on that sheet, and
    /// General when the sheet is not open or the reference has no cell for the point.
    /// </summary>
    internal int LabelFormat(ChartSeries series, int point, bool categories)
    {
        int format = categories ? series.GetCategoryFormat(_document.OpenedVersion) : series.GetValueFormat(_document.OpenedVersion);
        if (_document.NumberFormatSource is not { } sheet)
        {
            return format >= ExcelNumberFormat.BuiltInCount ? 0 : format;
        }

        if (format != ChartSeries.MixedFormats)
        {
            return format;
        }

        return series.GetPointCell(point, categories) is { } cell && sheet.Cells.Find(cell) is { } found ? found.NumberFormat : 0;
    }

    /// <summary>A number label (33.01): General in the room, or the value in another format.</summary>
    internal static int FormatNumberLabel(double value, int room, LabelFont font, int format, Span<char> destination, ExcelDocument? formats = null, ExcelLanguage? language = null)
    {
        if (format == 0)
        {
            return FormatInRoom(value, room, font, destination, (language ?? ExcelLanguage.English).International.DecimalSeparator);
        }

        // A user format (19 on) is the source sheet's, when it is known (ChartDocument.NumberFormatSource).
        string text = ExcelValueFormatter.Format(value, format, formats, ExcelVersion.Excel100, language ?? ExcelLanguage.English);
        text.AsSpan(0, Math.Min(text.Length, destination.Length)).CopyTo(destination);
        return Math.Min(text.Length, destination.Length);
    }

    // General in a cell `room` pixels wide: as many characters as 0s fit, less a minus sign (19.0d).
    internal static int FormatInRoom(double value, int room, MacBitmapFont font, bool bold, Span<char> destination)
        => FormatInRoom(value, room, new LabelFont(font, bold), destination, '.');

    private static int FormatInRoom(double value, int room, LabelFont font, Span<char> destination, char decimalPoint)
    {
        // A font of size 0, which only a damaged file names, has digits no wide.
        int digits = (room - (value < 0 ? font.Measure("-") : 0)) / Math.Max(1, font.Measure("0"));
        return ExcelValueFormatter.FormatGeneral(value, Math.Clamp(digits, 0, 64), destination, decimalPoint);
    }

    // 37.2b: category labels, every so many as the axis says, each wrapped to its category's slot (33.1d); a scatter
    // chart's X axis has number labels.
    private Extent MeasureCategoryLabels(int plotWidth, ChartBox area)
    {
        if (_scatter && _chart.XScale is { } x)
        {
            return MeasureNumbers(_chart.CategoryAxis, x, _categoryFont, horizontal: !_chart.IsBar, plotWidth, area);
        }

        var series = _document.SeriesOf(_chart);
        if (!HasLabels(_chart.CategoryAxis) || series.IsEmpty)
        {
            return default;
        }

        int step = Math.Max(1, (int)_chart.CategoriesBetweenTickLabels);
        var first = series[0];
        if (first.SeriesType != ChartSeriesType.Text && first.CategoriesHeldAs == ChartReferenceKind.None)
        {
            // Number categories with no reference behind them are labelled 1 to the number of categories, in slots
            // of at least 210 twips.
            int labels = Math.Max(1, ((_chart.ValueAxisCrossesBetweenCategories ? 1 : 0) + CategoryCount() - 1) / step);
            int numberSlot = _chart.IsBar ? area.Width / 3 : Math.Max(plotWidth / labels, 210);
            return MeasureLongestNumber(_categoryFont, numberSlot, 1, CategoryCount() / step * step, 1);
        }

        // Otherwise each label is its category: text, or a number in the series' format for them (General with the
        // slot's room).
        int slot = _device.DotsAcross(SlotWidth(plotWidth, area, step));
        Span<char> number = stackalloc char[ExcelValueFormatter.GeneralSize(64)];
        int lines = 0, widest = 0;
        for (int i = 0; i < first.PointCount; i += step)
        {
            scoped ReadOnlySpan<char> text;
            if (first.SeriesType == ChartSeriesType.Text)
            {
                text = i < first.CategoryTexts.Count ? first.CategoryTexts[i] : default;
            }
            else
            {
                double value = i < first.CategoryValues.Count ? first.CategoryValues[i].ToDouble() : i + 1;
                int format = LabelFormat(first, i, categories: true);
                text = format == 0
                    ? number[..FormatInRoom(value, Math.Max(slot, 4 * _categoryFont.Measure("0")), _categoryFont, number, _language.International.DecimalSeparator)]
                    : ExcelValueFormatter.Format(value, format, _document.NumberFormatSource, _version, _language);
            }

            var (labelLines, labelWidth) = Wrap(text, slot, _categoryFont);
            lines = Math.Max(lines, labelLines);
            widest = Math.Max(widest, labelWidth);
        }

        return Box(lines, widest, _categoryFont);
    }

    /// <summary>
    /// A category's tick label as the layout measures it (37.2b): its number when the categories have no reference,
    /// its text, or its value in the series' format for them (General in the slot's room), and the slot, in
    /// pixels, it wraps in.
    /// </summary>
    internal string CategoryTickLabel(int index, int plotWidth, ChartBox area, out int slot)
    {
        var first = _document.SeriesOf(_chart)[0];
        int step = Math.Max(1, (int)_chart.CategoriesBetweenTickLabels);
        Span<char> number = stackalloc char[ExcelValueFormatter.GeneralSize(64)];
        if (first.SeriesType != ChartSeriesType.Text && first.CategoriesHeldAs == ChartReferenceKind.None)
        {
            int labels = Math.Max(1, ((_chart.ValueAxisCrossesBetweenCategories ? 1 : 0) + CategoryCount() - 1) / step);
            slot = _device.DotsAcross(_chart.IsBar ? area.Width / 3 : Math.Max(plotWidth / labels, 210));
            return (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        slot = _device.DotsAcross(SlotWidth(plotWidth, area, step));
        if (first.SeriesType == ChartSeriesType.Text)
        {
            return index < first.CategoryTexts.Count ? first.CategoryTexts[index] : string.Empty;
        }

        int format = LabelFormat(first, index, categories: true);
        double value = index < first.CategoryValues.Count ? first.CategoryValues[index].ToDouble() : index + 1;
        return format == 0
            ? number[..FormatInRoom(value, Math.Max(slot, 4 * _categoryFont.Measure("0")), _categoryFont, number, _language.International.DecimalSeparator)].ToString()
            : ExcelValueFormatter.Format(value, format, _document.NumberFormatSource, _version, _language).ToString();
    }

    // The width a category label wraps to: a third of the chart area's width in a bar chart; otherwise the plot
    // area's width shared among the labels, but never less than a 0.
    private int SlotWidth(int plotWidth, ChartBox area, int step)
    {
        if (_chart.IsBar)
        {
            return area.Width / 3;
        }

        int labels = Math.Max(1, ((_chart.ValueAxisCrossesBetweenCategories ? 1 : 0) + CategoryCount() - 1) / step);
        return Math.Max(plotWidth / labels, _categoryFont.Measure("0") * ScreenPixel);
    }

    // 33.1e and 33.1f: lays text out in lines no wider than `width` pixels, a word at a time (a word runs to and
    // includes the next space or hyphen), breaking a first word too wide for its line between characters. A return
    // or line feed ends a line. Gives the number of lines and the widest.
    private static (int Lines, int Width) Wrap(ReadOnlySpan<char> text, int width, LabelFont font) => Wrap(text, width, font, default);

    /// <summary>Lays text out in lines no wider than <paramref name="width"/> pixels as Excel does (33.1e), filling
    /// <paramref name="lines"/> with each line's characters.</summary>
    internal static (int Lines, int Width) Wrap(ReadOnlySpan<char> text, int width, MacBitmapFont font, bool bold, Span<Range> lines)
        => Wrap(text, width, new LabelFont(font, bold), lines);

    // Italic text (33.1f) wraps in half the font's ascent less room, and each line is that much wider.
    internal static (int Lines, int Width) Wrap(ReadOnlySpan<char> text, int width, LabelFont font, Span<Range> ranges)
    {
        int lines = 0, widest = 0, start = 0, extra = font.ItalicExtra;
        width -= extra;
        while (start < text.Length)
        {
            int used = 0, words = 0, at = start;
            while (at < text.Length)
            {
                int length = WordLength(text[at..]);
                int wordWidth = font.Measure(text.Slice(at, length));
                if (used + wordWidth <= width)
                {
                    used += wordWidth;
                    at += length;
                    words++;
                    if (at < text.Length && text[at] is '\r' or '\n')
                    {
                        at++;
                        break;
                    }

                    continue;
                }

                if (words == 0)
                {
                    // A word wider than the line: as many characters as fit, and at least one.
                    do
                    {
                        int charWidth = font.Measure(text.Slice(at, 1));
                        if (used + charWidth > width)
                        {
                            if (used == 0)
                            {
                                used = width;
                                at++;
                            }

                            break;
                        }

                        used += charWidth;
                        at++;
                    }
                    while (at < text.Length);
                }

                break;
            }

            if (lines < ranges.Length)
            {
                ranges[lines] = new Range(start, at);
            }

            lines++;
            widest = Math.Max(widest, used + extra);
            start = at;
        }

        return (lines, widest);
    }

    /// <summary>The width Excel aligns a line of text by (33.1d): the sum of its words' widths, each word measured on its
    /// own (33.21), so a hyphen splits the measure. In a scaled font, where <c>TextWidth</c> rounds its total down, that
    /// can be a pixel less than the line measured whole: "-0.5" in Monaco 12 (from Monaco 9) is 7 + 23, not 31.</summary>
    internal static int MeasureLine(ReadOnlySpan<char> text, LabelFont font)
    {
        int width = 0;
        while (text.Length > 0)
        {
            int length = Math.Max(1, WordLength(text));
            width += font.Measure(text[..length]);
            text = text[length..];
        }

        return width;
    }

    // 33.21: the characters up to and including the next space or hyphen; a return ends a word before it.
    private static int WordLength(ReadOnlySpan<char> text)
    {
        int count = 1;
        while (count < text.Length)
        {
            char c = text[count - 1];
            if (c is ' ' or '-')
            {
                break;
            }

            if (c == '\r')
            {
                return count - 1;
            }

            count++;
        }

        return count;
    }

    // 33.1d: a label's box is its lines and widest line with a pixel of margin all round.
    private Extent Box(int lines, int width, LabelFont font)
        => new(_device.TwipsDown(lines * font.LineHeight + 2), _device.TwipsAcross(width + 2));

    // 37.09: a hidden axis, or one without labels, takes no room.
    private static bool HasLabels(ChartAxis axis) => axis.Line.Pattern != ChartPattern.None && axis.TickLabelPosition != TickLabelPosition.None;

    private LabelFont GetFont(ChartAxis axis)
    {
        return GetFont(_document.GetLabelFont(axis));
    }

    // The legend's font as Excel opens it (spec §16.4, §16.5).
    private LabelFont GetLegendFont() => GetFont(_chart.GetLegendFont(_document.OpenedVersion));

    // A text object's font: the Macintosh font number and size it saves (spec §16.7), with its style.
    private LabelFont GetTextFont(ChartText text) => GetFont(text.GetFont());

    private LabelFont GetFont(ChartFont font) => GetFont(font.Family, font.Size, font.Bold) with { Italic = font.Italic };

    /// <summary>A text object's font, or the automatic title's (Geneva 9, from Excel's template text object).</summary>
    internal LabelFont TextFont(ChartText? text) => text is null ? AutomaticTitleFont : GetTextFont(text);

    // The character whose width a column of vertical text takes: M in 1.00, W from 1.01 on (33.1e).
    internal ExcelLanguage Language => _language;

    internal string VerticalColumnCharacter => _version >= ExcelVersion.Excel101 ? "W" : "M";

    // A new font descriptor's font, which the automatic title keeps: Geneva 9 in 1.00, Geneva 10 from 1.03 on.
    private LabelFont AutomaticTitleFont => GetFont(3, _version >= ExcelVersion.Excel103 ? 10 : 9, bold: false);

    // 33.1d: a text object's box: its lines and widest line, or for vertical text its stacked columns, with a pixel of
    // margin all round and a pixel more each side for a border.
    private Extent TextBox(ChartText text, ReadOnlySpan<char> content, int widthTwips, LabelFont font)
    {
        int border = text.Area.Border.Pattern == ChartPattern.None ? 0 : 2;
        if (text.IsVertical)
        {
            // 33.1e, 33.20: each character takes a line's height down a column; columns are as wide as an M (a W from
            // 1.03 on: 31.1e in 1.03, 33.20 in 1.5), with an n between them.
            int perChar = font.LineHeight;
            int column = Math.Max(1, _device.DotsAcross(widthTwips) / Math.Max(1, perChar));
            int columns = Math.Max(1, (content.Length + column - 1) / column);
            int tallest = Math.Min(content.Length, column) * perChar;
            int width = columns * (font.Measure(VerticalColumnCharacter) + font.Measure("n")) - font.Measure("n");
            return new(_device.TwipsDown(tallest + 2 + border), _device.TwipsAcross(width + 2 + border));
        }

        var (lines, textWidth) = Wrap(content, _device.DotsAcross(widthTwips), font);
        return new(_device.TwipsDown(lines * font.LineHeight + 2 + border), _device.TwipsAcross(textWidth + 2 + border));
    }

    // 38.02: a box with a shadow takes a fortieth of the chart area's smaller side more.
    private static int Shadow(ChartAreaFormat format, ChartBox area) => format.HasShadow ? Math.Min(area.Width, area.Height) / 40 : 0;

    // Font 1 is the application font, which the Font Manager draws in Geneva; a font the System has no bitmap family
    // for is drawn in the System font.
    private LabelFont GetFont(int family, int size, bool bold)
    {
        if (family == 1)
        {
            family = 3;
        }

        size = _device.FontSize(family, size);
        var font = _fonts.GetFont(family, size) ?? _fonts.GetFont(0, size) ?? _fonts.GetFont(0, 12)
            ?? throw new ArgumentException("The font set has no System font (Chicago).", "fonts");
        return new LabelFont(font, bold);
    }
}

/// <summary>
/// The layout Excel 1.00 draws a chart with, in twips: the chart area inside the drawing and its margins, the plot area
/// (chart coordinates run upwards, so its <see cref="ChartBox.Top"/> is its lower edge), the axes' tick length, and how
/// many tick labels Excel reckons fit along the value axis and the category (scatter X) axis, and how far below the room
/// the border and title leave the plot area's upper edge lies (<see cref="Chart.GapAbovePlot"/>).
/// </summary>
public readonly record struct ChartLayout(ChartBox ChartArea, int TopMargin, int LeftMargin, ChartBox PlotArea, short TickLength, int ValueLabelSpaces, int CategoryLabelSpaces, short GapAbovePlot);

/// <summary>A chart text's font as Excel sets it to measure and draw (33.22): the bitmap, and bold and italic.</summary>
internal readonly record struct LabelFont(MacBitmapFont Font, bool Bold, bool Italic = false)
{
    public int Height => Font.Ascent + Font.Descent;

    public int LineHeight => Font.Ascent + Font.Descent + Font.Leading;

    /// <summary>The width italic text takes beyond its characters: half the font's ascent (33.0a, 33.1f).</summary>
    public int ItalicExtra => Italic ? Font.Ascent / 2 : 0;

    public int Measure(ReadOnlySpan<char> text) => Font.MeasureText(text, Bold);
}
