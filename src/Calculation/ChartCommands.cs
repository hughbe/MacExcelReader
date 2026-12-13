using MacExcelReader.Charts;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>MAIN.CHART.TYPE's argument: the main chart's kind, in the order of the Main Chart Type dialog.</summary>
internal enum MainChartType
{
    Area = 1,
    Bar,
    Column,
    Line,
    Pie,
    Scatter,
}

/// <summary>OVERLAY.CHART.TYPE's argument: none, or the overlay's kind in the order of <see cref="MainChartType"/>.</summary>
internal enum OverlayChartType
{
    None = 1,
    Area,
    Bar,
    Column,
    Line,
    Pie,
    Scatter,
}

/// <summary>COPY.CHART's argument: the chart as shown on screen or as it would print.</summary>
internal enum CopyChartAs
{
    Shown = 1,
    Printed,
}

// The chart commands (docs/Calculation.md, "Chart commands"; `Chart Commands`): the Gallery formats, COMBINATION,
// MAIN.CHART.TYPE, OVERLAY.CHART.TYPE, PREFERRED, LEGEND, SELECT.CHART and COPY.CHART, each on the chart in front.
// With a sheet in front each gives #VALUE!.
internal sealed partial class CommandSession
{
    // How many formats each Gallery has in Excel 1.00: the six the Gallery dialog shows (five for Area, four for
    // Scatter), and a seventh for Column, Bar and Line and a fifth for Scatter that only the macro commands reach.
    private const int AreaFormats = 5, BarFormats = 7, ColumnFormats = 7, LineFormats = 7, PieFormats = 6, ScatterFormats = 5,
        CombinationFormats = 4;

    // GALLERY.AREA(n) and the rest (Gallery menu, 1.00): the main chart made that kind in format n, a number taken
    // whole; #VALUE! for a format the Gallery does not have.
    private Operand Gallery(FormulaEvaluator e, FunctionNumber number, ReadOnlySpan<Operand> arguments)
    {
        var (formatArgument, _) = arguments;

        // With no chart in front the command gives #VALUE! before it reads anything (`Macro Sweep`: GALLERY.LINE() on a
        // worksheet).
        if (Runner.ActiveChart is null)
        {
            return Operand.Of(ExcelError.Value);
        }

        int formats = number switch
        {
            FunctionNumber.GalleryArea => AreaFormats,
            FunctionNumber.GalleryBar => BarFormats,
            FunctionNumber.GalleryColumn => ColumnFormats,
            FunctionNumber.GalleryLine => LineFormats,
            FunctionNumber.GalleryPie => PieFormats,
            FunctionNumber.GalleryScatter => ScatterFormats,
            _ => CombinationFormats,
        };
        // Without a format the Gallery's dialog comes up with the last format any Gallery command chose selected, in
        // whatever gallery, or the first when this gallery has fewer; its OK applies it (`Gallery Three`: COLUMN(6) then
        // PIE() is Pie 6, COLUMN(7) then AREA() Area 1; MAIN.CHART.TYPE, OVERLAY.CHART.TYPE and PREFERRED leave the
        // number as it is; 1.00 and 1.5 alike).
        int format;
        var document = Runner.ActiveChart;
        if (!formatArgument.IsGiven())
        {
            format = Runner.LastGalleryFormat <= formats ? Runner.LastGalleryFormat : 1;
        }
        else if (!TryFormat(e, formatArgument, formats, out format))
        {
            return Operand.Of(ExcelError.Value);
        }

        Runner.LastGalleryFormat = format;

        if (number == FunctionNumber.Combination)
        {
            Combination(document, format);
        }
        else
        {
            ApplyGalleryFormat(document, number, format, Runner.Version);
        }

        Redrawn(document);
        return Operand.Of(true);
    }

    // A Gallery format of the main chart (spec §16.10): the chart is first reset, keeping its legend, fonts, areas and
    // text, then given the format's kind and options.
    private static void ApplyGalleryFormat(ChartDocument document, FunctionNumber number, int format, ExcelVersion version)
    {
        var chart = document.MainChart;
        var (type, bar) = number switch
        {
            FunctionNumber.GalleryArea => (ChartType.Area, false),
            FunctionNumber.GalleryBar => (ChartType.ColumnOrBar, true),
            FunctionNumber.GalleryColumn => (ChartType.ColumnOrBar, false),
            FunctionNumber.GalleryLine => (ChartType.Line, false),
            FunctionNumber.GalleryPie => (ChartType.Pie, false),
            _ => (ChartType.Scatter, false),
        };
        ResetForGallery(document, chart, type, bar);
        var series = chart.DefaultSeriesFormat;
        switch (type)
        {
            case ChartType.Area:
                // Every area format is stacked, and none crosses between categories.
                chart.IsStacked = true;
                chart.ValueAxisCrossesBetweenCategories = false;
                switch (format)
                {
                    case 2:
                        chart.IsPercent = true;
                        break;
                    case 3:
                        chart.DropLines.Pattern = ChartPattern.Solid;
                        break;
                    case 4:
                        chart.CategoryAxis.MajorGridlines.Pattern = chart.ValueAxis.MajorGridlines.Pattern = ChartPattern.Solid;
                        break;
                    case 5:
                        series.SeriesLabel = true;
                        break;
                }

                break;
            case ChartType.ColumnOrBar:
                switch (format)
                {
                    case 2:
                        chart.VaryByCategory = true;
                        break;
                    case 3:
                        chart.IsStacked = true;
                        chart.Overlap = FullOverlap;
                        break;
                    case 4:
                        chart.Overlap = PartOverlap;
                        break;
                    case 5:
                        chart.IsStacked = chart.IsPercent = true;
                        chart.Overlap = FullOverlap;
                        break;
                    case 6:
                        chart.ValueAxis.MajorGridlines.Pattern = ChartPattern.Solid;
                        break;
                    case 7:
                        series.PointLabels = true;
                        break;
                }

                break;
            case ChartType.Line:
                // Formats 1 to 6 do not cross between categories; the seventh, high-low lines without the lines, does.
                chart.ValueAxisCrossesBetweenCategories = format == 7;
                switch (format)
                {
                    case 2:
                        series.AutomaticMarker = false;
                        break;
                    case 3:
                    case 7:
                        series.Line.Pattern = ChartPattern.None;
                        series.AutomaticLine = false;
                        if (format == 7)
                        {
                            chart.HiLoLines.Pattern = ChartPattern.Solid;
                        }

                        break;
                    case 4:
                        chart.ValueAxis.MajorGridlines.Pattern = ChartPattern.Gray;
                        break;
                    case 5:
                        chart.CategoryAxis.MajorGridlines.Pattern = chart.ValueAxis.MajorGridlines.Pattern = ChartPattern.Gray;
                        break;
                    case 6:
                        chart.ValueAxis.MajorGridlines.Pattern = chart.ValueAxis.MinorGridlines.Pattern = ChartPattern.Gray;
                        chart.ValueScale.IsLogarithmic = true;
                        break;
                }

                break;
            case ChartType.Pie:
                chart.VaryByCategory = format != 2;
                switch (format)
                {
                    case 2:
                        series.Line.Pattern = ChartPattern.White;
                        series.AutomaticLine = false;
                        series.AreaPattern = ChartPattern.Solid;
                        series.AutomaticArea = false;
                        series.SeriesLabel = true;
                        break;
                    case 3:
                        // The first slice pulled out, as a format of point 0.
                        chart.AddPointFormat(0).Explosion = FirstSliceExplosion;
                        break;
                    case 4:
                        series.Explosion = EverySliceExplosion;
                        break;
                    case 5:
                        series.SeriesLabel = true;
                        break;
                    case 6:
                        series.PointLabels = series.PercentLabels = true;
                        break;
                }

                break;
            default:
                switch (format)
                {
                    case 2:
                        series.AutomaticLine = false;
                        break;
                    case 3:
                        chart.CategoryAxis.MajorGridlines.Pattern = chart.ValueAxis.MajorGridlines.Pattern = ChartPattern.Solid;
                        break;
                    case 4:
                        chart.ValueAxis.MajorGridlines.Pattern = chart.ValueAxis.MinorGridlines.Pattern = ChartPattern.Solid;
                        chart.ValueScale.IsLogarithmic = true;
                        break;
                    case 5:
                        chart.CategoryAxis.MajorGridlines.Pattern = chart.CategoryAxis.MinorGridlines.Pattern = ChartPattern.Solid;
                        chart.ValueAxis.MajorGridlines.Pattern = chart.ValueAxis.MinorGridlines.Pattern = ChartPattern.Solid;
                        chart.ValueScale.IsLogarithmic = chart.XScale!.IsLogarithmic = true;
                        break;
                }

                break;
        }

        if (version >= ExcelVersion.Excel150)
        {
            ApplyGalleryFormat150(chart, type, format);
        }
    }

    // What Excel 1.5's Line formats 4 to 6 and Scatter formats 4 and 5 do beyond 1.00's (`Chart Commands` in 1.5): Line 6
    // also shows the category axis's major gridlines in 50% grey, and the gridlines each shows have bit 10 of their
    // line format clear. A later format's reset leaves that bit as it is.
    private static void ApplyGalleryFormat150(Chart chart, ChartType type, int format)
    {
        var (category, value) = (chart.CategoryAxis, chart.ValueAxis);
        switch (type, format)
        {
            case (ChartType.Line, 4):
                value.MajorGridlines.Automatic = false;
                break;
            case (ChartType.Line, 5):
                category.MajorGridlines.Automatic = value.MajorGridlines.Automatic = false;
                break;
            case (ChartType.Line, 6):
                category.MajorGridlines.Pattern = ChartPattern.Gray;
                category.MajorGridlines.Automatic = value.MajorGridlines.Automatic = value.MinorGridlines.Automatic = false;
                break;
            case (ChartType.Scatter, 4):
                value.MajorGridlines.Automatic = value.MinorGridlines.Automatic = false;
                break;
            case (ChartType.Scatter, 5):
                category.MajorGridlines.Automatic = category.MinorGridlines.Automatic = false;
                value.MajorGridlines.Automatic = value.MinorGridlines.Automatic = false;
                break;
        }
    }

    // The overlap of stacked bars and columns, and of Bar and Column format 4 (spec §16.5, word 8).
    private const short FullOverlap = -100, PartOverlap = -30;

    // How far Pie formats 3 and 4 pull slices out, as a percentage of the radius (spec §16.8).
    private const ushort FirstSliceExplosion = 25, EverySliceExplosion = 20;

    // What every Gallery format and COMBINATION reset before setting their own options: the kind and its flags, the
    // overlap, gridlines, drop and high-low lines, a logarithmic and set scale, the tick labels' place, the crossing
    // between categories, the default series format and any data-point formats, and which series the chart plots. The
    // legend and everything else stays (`Chart Commands`; spec §16.10).
    private static void ResetForGallery(ChartDocument document, Chart chart, ChartType type, bool bar)
    {
        chart.Type = type;
        chart.IsBar = bar;
        chart.IsStacked = chart.IsPercent = chart.VaryByCategory = false;
        chart.Overlap = 0;
        foreach (var axis in (ReadOnlySpan<ChartAxis>)[chart.CategoryAxis, chart.ValueAxis])
        {
            axis.MajorGridlines.Pattern = axis.MinorGridlines.Pattern = ChartPattern.None;
            axis.TickLabelPosition = TickLabelPosition.NextToAxis;
        }

        chart.DropLines.Pattern = chart.HiLoLines.Pattern = ChartPattern.None;
        ResetScale(chart.ValueScale);
        chart.RemoveXScale();
        if (type == ChartType.Scatter)
        {
            chart.AddXScale();
        }

        chart.ValueAxisCrossesBetweenCategories = true;
        chart.RestoreNewDefaultSeriesFormat();
        chart.PointFormats.Clear();
        PlotSeries(document);

        static void ResetScale(ChartScale scale)
        {
            scale.AutomaticMinimum = scale.AutomaticMaximum = scale.AutomaticMajorUnit = scale.AutomaticMinorUnit = scale.AutomaticCrossesAt = true;
            scale.IsLogarithmic = false;
        }
    }

    // COMBINATION(n) (Gallery > Combination, 1.00): the main chart reset as a Gallery format resets it and made a
    // column chart (1, 2), line chart (3) or stacked area chart (4), with a new overlay of the later half of the series:
    // a line chart with its axes hidden (1), a line chart whose value axis shows, crossing at the last category (2, 3),
    // or a column chart (4).
    private void Combination(ChartDocument document, int format)
    {
        var main = document.MainChart;
        ResetForGallery(document, main, format switch { 3 => ChartType.Line, 4 => ChartType.Area, _ => ChartType.ColumnOrBar }, bar: false);
        main.IsStacked = format == 4;
        RemoveOverlay(document);
        var overlay = AddOverlay(document, format == 4 ? ChartType.ColumnOrBar : ChartType.Line, bar: false);
        if (format is 2 or 3)
        {
            overlay.ValueAxis.Line.Pattern = ChartPattern.Solid;
            overlay.ValueAxisCrossesAtMaximumCategory = true;
        }
    }

    // MAIN.CHART.TYPE(type) (Chart > Main Chart Type, 1.00): the main chart's kind, with only the series it plots
    // following it; everything else stays.
    private Operand MainChartKind(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (typeArgument, _) = arguments;
        if (Runner.ActiveChart is null)
        {
            return Operand.Of(ExcelError.Value);
        }

        // Without a type the dialog's OK keeps the chart's own kind (`Gallery Two`: MAIN.CHART.TYPE() after
        // MAIN.CHART.TYPE(3) leaves a line chart, in 1.00 and 1.5).
        int type;
        if (!typeArgument.IsGiven())
        {
            type = (int)KindOf(Runner.ActiveChart.MainChart);
        }
        else if (!TryFormat(e, typeArgument, (int)MainChartType.Scatter, out type))
        {
            return Operand.Of(ExcelError.Value);
        }

        var document = Runner.ActiveChart;
        SetKind(document.MainChart, (MainChartType)type);
        PlotSeries(document);
        Redrawn(document);
        return Operand.Of(true);
    }

    // OVERLAY.CHART.TYPE(type) (Chart > Overlay Chart Type, 1.00): none removes the overlay, FALSE when there is none;
    // another kind changes an overlay's kind, everything else staying, or adds a new overlay of that kind.
    private Operand OverlayChartKind(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (typeArgument, _) = arguments;
        if (Runner.ActiveChart is null)
        {
            return Operand.Of(ExcelError.Value);
        }

        // Without a type the dialog's OK keeps the overlay's kind, or None, which with no overlay is FALSE (`Gallery
        // Probe`, `Gallery Two`: OVERLAY.CHART.TYPE() in 1.00 and 1.5).
        var document = Runner.ActiveChart;
        int type;
        if (!typeArgument.IsGiven())
        {
            type = document.OverlayChart is { } current ? (int)KindOf(current) + 1 : (int)OverlayChartType.None;
        }
        else if (!TryFormat(e, typeArgument, (int)OverlayChartType.Scatter, out type))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (type == (int)OverlayChartType.None)
        {
            if (!RemoveOverlay(document))
            {
                return Operand.Of(false);
            }

            PlotSeries(document);
        }
        else if (document.OverlayChart is { } overlay)
        {
            SetKind(overlay, (MainChartType)(type - 1));
            PlotSeries(document);
        }
        else
        {
            var kind = (MainChartType)(type - 1);
            AddOverlay(document, KindType(kind), kind == MainChartType.Bar);
        }

        Redrawn(document);
        return Operand.Of(true);
    }

    // PREFERRED() (Gallery > Preferred, 1.00): the chart given the preferred format, which until Chart > Set Preferred
    // Format changes it is a new chart's: one chart, its record a new chart's, legend and all.
    private Operand Preferred()
    {
        if (Runner.ActiveChart is not { } document)
        {
            return Operand.Of(ExcelError.Value);
        }

        RemoveOverlay(document);
        document.MainChart.RestoreNewRecord(Runner.Version);
        PlotSeries(document);
        Redrawn(document);
        return Operand.Of(true);
    }

    // LEGEND(show) (Chart > Add Legend and Delete Legend, 1.00): the main chart's legend on or off, turned over when
    // the argument is left out; #VALUE! for one that is not a logical value.
    private Operand Legend(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (showArgument, _) = arguments;
        if (Runner.ActiveChart is not { } document)
        {
            return Operand.Of(ExcelError.Value);
        }

        var chart = document.MainChart;
        bool show = !chart.HasLegend;
        if (showArgument.IsGiven() && !FormulaEvaluator.TryBoolean(e.ToValue(showArgument), e.Language, out show, out _))
        {
            return Operand.Of(ExcelError.Value);
        }

        chart.HasLegend = show;
        Redrawn(document);
        return Operand.Of(true);
    }

    // SELECT.CHART() and COPY.CHART(as) (1.00): they change nothing in the chart; COPY.CHART takes the chart as shown (1)
    // or as printed (2), #VALUE! for anything else.
    private Operand ChartOnly(FormulaEvaluator e, FunctionNumber number, ReadOnlySpan<Operand> arguments)
    {
        var (asArgument, _) = arguments;
        if (Runner.ActiveChart is null)
        {
            return Operand.Of(ExcelError.Value);
        }

        // Without an argument COPY.CHART's dialog comes up and its OK copies the chart as shown (`Chart Sweep`:
        // COPY.CHART() is TRUE).
        int copyAs = (int)CopyChartAs.Shown;
        if (number == FunctionNumber.CopyChart && asArgument.IsGiven() && !TryFormat(e, asArgument, (int)CopyChartAs.Printed, out copyAs))
        {
            return Operand.Of(ExcelError.Value);
        }

        // Copying as printed lays the chart out for the printer, which gives a chart with no page setup Page Setup's
        // defaults (`Chart Sweep`: COPY.CHART(2) leaves Chart 06 with a page setup).
        if (number == FunctionNumber.CopyChart && copyAs == (int)CopyChartAs.Printed && Runner.ActiveChart is { PageSetup: null } chart)
        {
            chart.PageSetup = ChartPageSetup.CreateDefault(Runner.Mac.DefaultPrintRecord);
        }

        return Operand.Of(true);
    }

    // A format or type number: a number taken whole, from 1 to the last.
    private static bool TryFormat(FormulaEvaluator e, in Operand argument, int last, out int format)
    {
        format = 0;
        if (!e.TryNumber(e.ToValue(argument), out double number, out _) || number < 1 || number >= last + 1)
        {
            return false;
        }

        format = (int)number;
        return true;
    }

    // A chart's kind as the Main Chart Type dialog lists it.
    private static MainChartType KindOf(Chart chart) => chart.Type switch
    {
        ChartType.Area => MainChartType.Area,
        ChartType.ColumnOrBar => chart.IsBar ? MainChartType.Bar : MainChartType.Column,
        ChartType.Line => MainChartType.Line,
        ChartType.Pie => MainChartType.Pie,
        _ => MainChartType.Scatter,
    };

    private static ChartType KindType(MainChartType kind) => kind switch
    {
        MainChartType.Area => ChartType.Area,
        MainChartType.Bar or MainChartType.Column => ChartType.ColumnOrBar,
        MainChartType.Line => ChartType.Line,
        MainChartType.Pie => ChartType.Pie,
        _ => ChartType.Scatter,
    };

    // A chart made another kind: its type, bar flag and X-axis scale, which only a scatter chart has.
    private static void SetKind(Chart chart, MainChartType kind)
    {
        chart.Type = KindType(kind);
        chart.IsBar = kind == MainChartType.Bar;
        if (kind == MainChartType.Scatter)
        {
            chart.AddXScale();
        }
        else
        {
            chart.RemoveXScale();
        }
    }

    // A new overlay of the given kind: a new chart's record with its axes hidden and every overlay option flag set
    // (spec §16.5), plotting the later half of the series, or every series after a pie's one.
    private Chart AddOverlay(ChartDocument document, ChartType type, bool bar)
    {
        var overlay = Chart.CreateNew(Runner.Version);
        overlay.Type = type;
        overlay.IsBar = bar;
        if (type == ChartType.Scatter)
        {
            overlay.AddXScale();
        }

        overlay.CategoryAxis.Line.Pattern = overlay.ValueAxis.Line.Pattern = ChartPattern.None;
        overlay.OverlayFlags = AllOverlayFlags;
        int count = document.Series.Count;
        overlay.FirstOverlaySeries = document.MainChart.Type == ChartType.Pie ? 2 : (count + 1) / 2 + 1;
        document.Charts.Insert(0, overlay);
        PlotSeries(document);
        return overlay;
    }

    // The four overlay option flags (spec §16.5), all set in a new overlay.
    private const int AllOverlayFlags = 0x0F;

    private static bool RemoveOverlay(ChartDocument document)
    {
        if (document.OverlayChart is null)
        {
            return false;
        }

        document.Charts.RemoveAt(0);
        return true;
    }

    // Which series each chart plots, as its series word list (spec §16.8): the main chart those before the overlay's
    // first, and the overlay the rest; a pie only its first. A pie main chart leaves the overlay every series after
    // its one.
    private static void PlotSeries(ChartDocument document)
    {
        int count = document.Series.Count;
        var main = document.MainChart;
        int firstOverlay = count + 1;
        if (document.OverlayChart is { } overlay)
        {
            if (main.Type == ChartType.Pie)
            {
                overlay.FirstOverlaySeries = 2;
            }

            firstOverlay = overlay.FirstOverlaySeries;
            Plot(overlay, firstOverlay, count);
        }

        Plot(main, 1, Math.Min(count, firstOverlay - 1));

        static void Plot(Chart chart, int first, int last)
        {
            chart.SeriesWords.Clear();
            for (int i = first; i <= (chart.Type == ChartType.Pie ? Math.Min(first, last) : last); i++)
            {
                chart.SeriesWords.Add((ushort)i);
            }
        }
    }

    // What Excel works out about an overlay each time it draws the chart, as it does after every chart command: which
    // axes it shares with the main chart (docs/Display.md, "Overlays").
    private void Redrawn(ChartDocument document)
    {
        document.UpdateSharedScales();

        // Excel 1.5 clears a pie's plot area's automatic-area bit when it draws it, as it does after every command
        // (spec §16.10; `Gallery Two 1.5`: GALLERY.PIE(4)).
        if (Runner.Version >= ExcelVersion.Excel150)
        {
            foreach (var chart in document.Charts)
            {
                if (chart.Type == ChartType.Pie)
                {
                    chart.PlotArea.AutomaticArea = false;
                }
            }
        }
    }
}
