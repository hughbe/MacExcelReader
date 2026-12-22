using System.Buffers.Binary;
using System.IO.Compression;
using System.Xml.Linq;

using MacExcelReader.Charts;

using static MacExcelReader.Tests.TestData;

namespace MacExcelReader.Tests;

public class ChartExportTests
{
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";

    // The order of the children of each chart element the export writes (ECMA-376 Part 1, the CT_ types of
    // dml-chart.xsd), keyed by the element's name, or by its parent's and its own for a series. Excel refuses a chart
    // whose elements are out of order.
    private static readonly Dictionary<string, string[]> ChildOrder = new()
    {
        ["chartSpace"] = ["date1904", "lang", "roundedCorners", "style", "clrMapOvr", "pivotSource", "protection", "chart", "spPr", "txPr", "externalData", "printSettings", "userShapes", "extLst"],
        ["chart"] = ["title", "autoTitleDeleted", "pivotFmts", "view3D", "floor", "sideWall", "backWall", "plotArea", "legend", "plotVisOnly", "dispBlanksAs", "showDLblsOverMax", "extLst"],
        // A plot area's charts come in any order, and then its axes in any order.
        ["plotArea"] = ["layout", "*Chart", "*Ax", "dTable", "spPr", "extLst"],
        ["barChart"] = ["barDir", "grouping", "varyColors", "ser", "dLbls", "gapWidth", "overlap", "serLines", "axId", "extLst"],
        ["lineChart"] = ["grouping", "varyColors", "ser", "dLbls", "dropLines", "hiLowLines", "upDownBars", "marker", "smooth", "axId", "extLst"],
        ["areaChart"] = ["grouping", "varyColors", "ser", "dLbls", "dropLines", "axId", "extLst"],
        ["pieChart"] = ["varyColors", "ser", "dLbls", "firstSliceAng", "extLst"],
        ["scatterChart"] = ["scatterStyle", "varyColors", "ser", "dLbls", "axId", "extLst"],
        ["barChart/ser"] = ["idx", "order", "tx", "spPr", "invertIfNegative", "pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "shape", "extLst"],
        ["lineChart/ser"] = ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "smooth", "extLst"],
        ["areaChart/ser"] = ["idx", "order", "tx", "spPr", "pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "extLst"],
        ["pieChart/ser"] = ["idx", "order", "tx", "spPr", "explosion", "dPt", "dLbls", "cat", "val", "extLst"],
        ["scatterChart/ser"] = ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "trendline", "errBars", "xVal", "yVal", "smooth", "extLst"],
        ["dPt"] = ["idx", "invertIfNegative", "marker", "bubble3D", "explosion", "spPr", "pictureOptions", "extLst"],
        ["dLbls"] = ["dLbl", "delete", "numFmt", "spPr", "txPr", "dLblPos", "showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize", "separator", "showLeaderLines", "leaderLines", "extLst"],
        ["dLbl"] = ["idx", "delete", "layout", "tx", "numFmt", "spPr", "txPr", "dLblPos", "showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize", "separator", "extLst"],
        ["catAx"] = ["axId", "scaling", "delete", "axPos", "majorGridlines", "minorGridlines", "title", "numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx", "crosses", "crossesAt", "auto", "lblAlgn", "lblOffset", "tickLblSkip", "tickMarkSkip", "noMultiLvlLbl", "extLst"],
        ["valAx"] = ["axId", "scaling", "delete", "axPos", "majorGridlines", "minorGridlines", "title", "numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx", "crosses", "crossesAt", "crossBetween", "majorUnit", "minorUnit", "dispUnits", "extLst"],
        ["scaling"] = ["logBase", "orientation", "max", "min", "extLst"],
        ["legend"] = ["legendPos", "legendEntry", "layout", "overlay", "spPr", "txPr", "extLst"],
        ["title"] = ["tx", "layout", "overlay", "spPr", "txPr", "extLst"],
        ["marker"] = ["symbol", "size", "spPr", "extLst"],
        ["numRef"] = ["f", "numCache", "extLst"],
        ["strRef"] = ["f", "strCache", "extLst"],
        ["numCache"] = ["formatCode", "ptCount", "pt", "extLst"],
        ["numLit"] = ["formatCode", "ptCount", "pt", "extLst"],
        ["strCache"] = ["ptCount", "pt", "extLst"],
        ["strLit"] = ["ptCount", "pt", "extLst"],
    };

    [Theory]
    [MemberData(nameof(AllCharts), MemberType = typeof(TestData))]
    public void Xlsx_EveryChartExports(string sample)
    {
        var chart = ChartDocument.Load(SampleFile(sample));
        using var stream = new MemoryStream();
        chart.ExportXlsx(stream, out var issues);
        using var zip = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read);
        var parts = CheckPackage(zip);

        var space = parts["xl/charts/chart1.xml"].Root!;
        Assert.Equal("1", (string?)space.Element(C + "date1904")?.Attribute("val"));
        CheckOrder(space);

        // The chart sheet has the chart's page setup, or the one Excel gives a chart that has none, in the schema's order.
        var setup = chart.PageSetup ?? ChartPageSetup.CreateDefault();
        var sheet = parts["xl/chartsheets/sheet1.xml"].Root!;
        string[] order = ["sheetViews", "pageMargins", "pageSetup", "headerFooter", "drawing"];
        Assert.Equal(order.Where(name => sheet.Element(Main + name) is not null), sheet.Elements().Select(e => e.Name.LocalName));
        var margins = sheet.Element(Main + "pageMargins")!;
        Assert.Equal([setup.LeftMargin, setup.RightMargin, setup.TopMargin, setup.BottomMargin],
            new[] { "left", "right", "top", "bottom" }.Select(name => double.Parse(margins.Attribute(name)!.Value, System.Globalization.CultureInfo.InvariantCulture)));
        Assert.Equal((setup.Header.Length > 0, setup.Footer.Length > 0),
            (sheet.Descendants(Main + "oddHeader").Any(), sheet.Descendants(Main + "oddFooter").Any()));

        // Every series is there, main chart first, with its name and values; an overlay that cannot share the plot
        // area is reported.
        var expected = new List<ChartSeries>(chart.GetSeries(chart.MainChart));
        if (chart.OverlayChart is { } overlay)
        {
            var overlaySeries = chart.GetSeries(overlay);
            if (issues.Any(issue => issue.Kind == ExcelExportIssueKind.ChartOverlayLeftOut))
            {
                Assert.True(overlaySeries.Count > 0 && (overlay.Type == ChartType.Pie || chart.MainChart.Type == ChartType.Pie));
            }
            else
            {
                expected.AddRange(overlaySeries);
            }
        }

        var written = space.Descendants(C + "ser").ToList();
        Assert.Equal(expected.Count, written.Count);
        for (int i = 0; i < expected.Count; i++)
        {
            Assert.Equal(WithoutControls(expected[i].Name), (string?)written[i].Element(C + "tx")?.Element(C + "v"));
            var values = (written[i].Element(C + "val") ?? written[i].Element(C + "yVal"))!.Descendants(C + "pt")
                .Select(pt => double.Parse(pt.Element(C + "v")!.Value, System.Globalization.CultureInfo.InvariantCulture)).ToList();
            Assert.Equal(expected[i].Values.Select(v => v.ToDouble()), values);
        }
    }

    [Fact]
    public void ChartSheet_KeepsThePageSetup()
    {
        // US Letter on its side, 11 by 8.5 inches at 72 dots an inch, a chart 6 by 5 inches printed 1.5 inches in and 2
        // down: 3.5 inches are left on the right and 1.5 below. The French header's codes are the date's and the page's.
        var record = new byte[ChartPageSetup.PrintRecordSize];
        foreach (var (offset, value) in ((int, short)[])[(4, 72), (6, 72), (16, -20), (18, -10), (20, 592), (22, 782)])
        {
            System.Buffers.Binary.BinaryPrimitives.WriteInt16BigEndian(record.AsSpan(offset), value);
        }

        var setup = new ChartPageSetup { TopMargin = 2, PrintHeight = 5, LeftMargin = 1.5, PrintWidth = 6, Header = "&GSales <1>", Footer = "Page &p" };
        setup.SetPrintRecord(record);
        setup.FitToPage = true;
        Assert.Equal((11, 8.5, 3.5, 1.5), (setup.PaperWidth, setup.PaperHeight, setup.RightMargin, setup.BottomMargin));
        var chart = ChartDocument.Load(SampleFile("Excel 1.5/BREAK CHART"));
        chart.PageSetup = setup;

        var options = new ExcelExportOptions { Language = ExcelLanguage.French };
        using var stream = new MemoryStream();
        chart.ExportXlsx(stream, options);
        using var zip = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read);
        var sheet = CheckPackage(zip)["xl/chartsheets/sheet1.xml"].Root!;
        Assert.Equal("landscape", (string?)sheet.Element(Main + "pageSetup")?.Attribute("orientation"));
        Assert.Equal(["left=1.5", "right=3.5", "top=2", "bottom=1.5", "header=0.5", "footer=0.5"],
            sheet.Element(Main + "pageMargins")!.Attributes().Select(a => $"{a.Name}={a.Value}"));
        string header = sheet.Descendants(Main + "oddHeader").Single().Value;
        Assert.Equal("&LSales <1>", header);
        Assert.Equal("&CPage &P", sheet.Descendants(Main + "oddFooter").Single().Value);

        using var xls = new MemoryStream();
        chart.ExportXls(xls, options);
        const int HeaderRecord = 0x14, LeftMargin = 0x26, BottomMargin = 0x29;
        var records = ChartSubstream(xls.ToArray());
        Assert.Equal([1.5, 3.5, 2, 1.5], records.Where(r => r.Number is >= LeftMargin and <= BottomMargin).OrderBy(r => r.Number).Select(r => BitConverter.ToDouble(r.Data)));
        Assert.Equal(header, System.Text.Encoding.Latin1.GetString(records.Single(r => r.Number == HeaderRecord).Data.AsSpan(3)));

        // A chart printed at its size on screen gets margins that leave it that size: as wide as the window, whose pixels
        // Excel takes as the paper's dots, 72 to the inch here, and as high as the drawing's proportions make it.
        setup.FitToPage = false;
        using var screen = new MemoryStream();
        chart.ExportXlsx(screen);
        using var screenZip = new ZipArchive(new MemoryStream(screen.ToArray()), ZipArchiveMode.Read);
        var margins = CheckPackage(screenZip)["xl/chartsheets/sheet1.xml"].Root!.Element(Main + "pageMargins")!;
        double Margin(string side) => (double)margins.Attribute(side)!;
        double width = 11 - Margin("left") - Margin("right"), height = 8.5 - Margin("top") - Margin("bottom");
        Assert.Equal(1.5, Margin("left"));
        Assert.Equal(chart.WindowWidth, width * 72, 6);
        Assert.InRange(height * 72, width * 72 * chart.ChartHeight / chart.ChartWidth - 2, width * 72 * chart.ChartHeight / chart.ChartWidth + 2);
        Assert.InRange(Margin("top"), 2, 2 + (chart.WindowHeight / 72.0 - height) / 2 + 1 / 72.0);

        // A portrait page says so twice, since LibreOffice takes the second attribute's default as false.
        foreach (var (offset, value) in ((int, short)[])[(20, 782), (22, 592)])
        {
            System.Buffers.Binary.BinaryPrimitives.WriteInt16BigEndian(record.AsSpan(offset), value);
        }

        setup.SetPrintRecord(record);
        using var portrait = new MemoryStream();
        chart.ExportXlsx(portrait);
        using var portraitZip = new ZipArchive(new MemoryStream(portrait.ToArray()), ZipArchiveMode.Read);
        Assert.Equal(["orientation=portrait", "usePrinterDefaults=1"],
            CheckPackage(portraitZip)["xl/chartsheets/sheet1.xml"].Root!.Element(Main + "pageSetup")!.Attributes().Select(a => $"{a.Name}={a.Value}"));

        // With no paper in the print record the far margins repeat the near ones, and the page has no orientation.
        chart.PageSetup = new ChartPageSetup { TopMargin = 1, LeftMargin = 0.75 };
        Assert.Equal((0.75, 1.0), (chart.PageSetup.RightMargin, chart.PageSetup.BottomMargin));
        using var plain = new MemoryStream();
        chart.ExportXlsx(plain);
        using var plainZip = new ZipArchive(new MemoryStream(plain.ToArray()), ZipArchiveMode.Read);
        Assert.Equal(["sheetViews", "pageMargins", "drawing"], CheckPackage(plainZip)["xl/chartsheets/sheet1.xml"].Root!.Elements().Select(e => e.Name.LocalName));
    }

    [Fact]
    public void Xlsx_SheetWithItsChart_RefersToTheSheet()
    {
        var sheet = ExcelDocument.CreateWorksheet();
        sheet.Cells["B1"].SetValue("Jan");
        sheet.Cells["C1"].SetValue("Feb");
        sheet.Cells["A2"].SetValue("Apples");
        sheet.Cells["B2"].SetValue(1);
        sheet.Cells["C2"].SetValue(2);
        var chart = ChartDocument.CreateFromRange(sheet, ExcelRange.Parse("A1:C2"), "Disk:Sales");

        var options = new ExcelExportOptions { SheetName = "Sales", DocumentName = "Sales" };
        options.Charts.Add(new ExcelExportChart(chart, "Sales Chart"));
        using var stream = new MemoryStream();
        Assert.True(sheet.ExportXlsx(stream, options));
        using var zip = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read);
        var parts = CheckPackage(zip);

        var sheets = parts["xl/workbook.xml"].Descendants(Main + "sheet").Select(s => (string)s.Attribute("name")!).ToList();
        Assert.Equal(["Sales", "Sales Chart"], sheets);
        Assert.Null(zip.GetEntry("xl/externalLinks/externalLink1.xml"));
        var references = parts["xl/charts/chart1.xml"].Descendants(C + "f").Select(f => f.Value).ToList();
        Assert.Equal(["Sales!$B$1:$C$1", "Sales!$B$2:$C$2"], references);
    }

    [Fact]
    public void Xlsx_ChartOnItsOwn_LinksItsSourceWorkbook()
    {
        var chart = ChartFromRange();
        var options = new ExcelExportOptions { LinkTarget = name => new ExcelExportLink(name + " 1987.xlsx", "Data") };
        using var stream = new MemoryStream();
        Assert.True(chart.ExportXlsx(stream, options));
        using var zip = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read);
        var parts = CheckPackage(zip);

        Assert.Equal(["[1]Data!$B$1:$C$1", "[1]Data!$B$2:$C$2"], parts["xl/charts/chart1.xml"].Descendants(C + "f").Select(f => f.Value));
        var link = parts["xl/externalLinks/_rels/externalLink1.xml.rels"].Root!.Element(PackageRelationships + "Relationship")!;
        Assert.Equal("Disk:Sales 1987.xlsx", (string?)link.Attribute("Target"));
        Assert.Equal("External", (string?)link.Attribute("TargetMode"));
        Assert.Equal("Data", (string?)parts["xl/externalLinks/externalLink1.xml"].Descendants(Main + "sheetName").Single().Attribute("val"));
    }

    [Fact]
    public void Xlsx_ChartSeriesNotLinked_HoldOnlyTheirValues()
    {
        var chart = ChartFromRange();
        using var stream = new MemoryStream();
        Assert.True(chart.ExportXlsx(stream, new ExcelExportOptions { LinkChartSeries = false }));
        using var zip = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read);
        var parts = CheckPackage(zip);

        var space = parts["xl/charts/chart1.xml"];
        Assert.Empty(space.Descendants(C + "f"));
        Assert.Null(zip.GetEntry("xl/externalLinks/externalLink1.xml"));
        Assert.Equal(["1", "2"], space.Descendants(C + "numLit").Single().Elements(C + "pt").Select(pt => pt.Element(C + "v")!.Value));
        Assert.Equal(["Jan", "Feb"], space.Descendants(C + "strLit").Single().Elements(C + "pt").Select(pt => pt.Element(C + "v")!.Value));
    }

    [Fact]
    public void Xlsx_PiePercentLabels_ShowEachSlicesPercentage()
    {
        var chart = ChartDocument.Load(SampleFile("Excel 1.00/Draw Labels Pie Percent"));
        var space = ExportChart(chart);
        var labels = space.Descendants(C + "dLbls").Single();
        Assert.All(labels.Elements(C + "dLbl"), label =>
        {
            Assert.Equal("1", (string?)label.Element(C + "showPercent")?.Attribute("val"));
            Assert.Equal("0.00%", (string?)label.Element(C + "numFmt")?.Attribute("formatCode"));
        });
        Assert.Equal(chart.Series[0].PointCount, labels.Elements(C + "dLbl").Count());
    }

    [Fact]
    public void Xlsx_PieSeriesLabels_ShowTheCategories()
    {
        var space = ExportChart(ChartDocument.Load(SampleFile("Excel 1.00/Draw Excel Pie Labels")));
        var labels = space.Descendants(C + "dLbls").Single();
        Assert.Equal("1", (string?)labels.Element(C + "showCatName")?.Attribute("val"));
        Assert.Equal("0", (string?)labels.Element(C + "showVal")?.Attribute("val"));
        Assert.Equal("outEnd", (string?)labels.Element(C + "dLblPos")?.Attribute("val"));
    }

    [Fact]
    public void Xlsx_OverlayWithHiddenAxes_SharesTheMainChartsAxes()
    {
        var space = ExportChart(ChartDocument.Load(SampleFile("Excel 1.00/Draw Overlay Hidden Axes")));
        Assert.Equal(2, space.Descendants(C + "plotArea").Single().Elements().Count(e => e.Name == C + "catAx" || e.Name == C + "valAx"));
        var groups = space.Descendants(C + "plotArea").Single().Elements().Where(e => e.Element(C + "ser") is not null).ToList();
        Assert.Equal(["barChart", "lineChart"], groups.Select(g => g.Name.LocalName));
        Assert.All(groups, g => Assert.Equal(["1", "2"], g.Elements(C + "axId").Select(a => (string)a.Attribute("val")!)));
    }

    [Fact]
    public void Xlsx_OverlayWithItsOwnAxes_DrawsThemWhereTheMainChartsAre()
    {
        var space = ExportChart(ChartDocument.Load(SampleFile("Excel 1.00/Draw Overlay Line")));
        var axes = space.Descendants(C + "plotArea").Single().Elements().Where(e => e.Name == C + "catAx" || e.Name == C + "valAx").ToList();
        Assert.Equal(["b", "l", "b", "l"], axes.Select(a => (string)a.Element(C + "axPos")!.Attribute("val")!));
    }

    [Fact]
    public void Xlsx_FreeTextAndArrows_GoInTheChartsDrawing()
    {
        var chart = ChartDocument.Load(SampleFile("Excel 1.00/Draw Arrow"));
        using var stream = new MemoryStream();
        chart.ExportXlsx(stream);
        using var zip = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read);
        var parts = CheckPackage(zip);

        XNamespace cdr = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing";
        var shapes = parts["xl/drawings/shapes1.xml"].Root!.Elements(cdr + "relSizeAnchor").ToList();
        int arrows = chart.MainChart.Texts.Count(t => t.IsArrow);
        int texts = chart.MainChart.Texts.Count(t => !t.IsArrow && t.Kind is ChartTextKind.FreeText or ChartTextKind.Unattached);
        Assert.True(arrows > 0 && texts > 0);
        Assert.Equal(arrows, shapes.Count(s => s.Element(cdr + "cxnSp") is not null));
        Assert.Equal(texts, shapes.Count(s => s.Element(cdr + "sp") is not null));

        // Excel measures up from the chart's bottom; "Break-even Point" sits in the upper half of the chart.
        var label = shapes.Single(s => s.Descendants(A + "t").Any(t => t.Value == "Break-even Point"));
        Assert.True(double.Parse(label.Element(cdr + "from")!.Element(cdr + "y")!.Value, System.Globalization.CultureInfo.InvariantCulture) < 0.5);
    }

    [Fact]
    public void Xlsx_AutomaticAreas_TakeExcelsColoursInTurn()
    {
        var space = ExportChart(ChartDocument.Load(SampleFile("Excel 1.00/Draw Excel Column")));
        var fills = space.Descendants(C + "ser").Select(s => (string?)s.Element(C + "spPr")!.Element(A + "solidFill")?.Element(A + "srgbClr")?.Attribute("val")).ToList();
        Assert.Equal(["DD0000", "008800"], fills);
    }

    [Theory]
    [MemberData(nameof(AllCharts), MemberType = typeof(TestData))]
    public void Xls_EveryChartExports(string sample)
    {
        var chart = ChartDocument.Load(SampleFile(sample));
        using var stream = new MemoryStream();
        chart.ExportXls(stream, out var issues);
        var records = ChartSubstream(stream.ToArray());

        // Each Begin has its End, and no record is longer than BIFF8 allows.
        int depth = 0;
        foreach (var (number, data) in records)
        {
            Assert.True(data.Length <= 8224);
            depth += number == BeginRecord ? 1 : number == EndRecord ? -1 : 0;
            Assert.True(depth >= 0);
        }

        Assert.Equal(0, depth);
        Assert.Equal(EofRecord, records[^1].Number);

        // Every series is there, main chart first, with its name and its values in the chart's own data.
        var expected = new List<ChartSeries>(chart.GetSeries(chart.MainChart));
        if (chart.OverlayChart is { } overlay && !issues.Any(issue => issue.Kind == ExcelExportIssueKind.ChartOverlayLeftOut))
        {
            expected.AddRange(chart.GetSeries(overlay));
        }

        // A series' name follows its first BRAI (id 0), which follows its Series record and Begin; an unnamed series
        // has no SeriesText.
        var names = new List<string>();
        for (int i = 0; i + 3 < records.Count; i++)
        {
            if (records[i].Number == SeriesRecord)
            {
                Assert.Equal((BeginRecord, BraiRecord, 0), (records[i + 1].Number, records[i + 2].Number, (int)records[i + 2].Data[0]));
                names.Add(records[i + 3].Number == SeriesTextRecord ? SeriesText(records[i + 3].Data) : "");
            }
        }

        Assert.Equal(expected.Count, records.Count(record => record.Number == SeriesRecord));
        Assert.Equal(expected.Select(series => Truncated(series.Name)), names);
        var values = SeriesValues(records);
        for (int i = 0; i < expected.Count; i++)
        {
            Assert.Equal(expected[i].Values.Select(v => v.ToDouble()), values.GetValueOrDefault(i, []));
        }

        // The free text and arrows of a chart that has been drawn are shapes in the chart sheet's drawing, in the order
        // the chart holds them: a text box with its text, or a line. The drawing group in the globals is there when
        // the drawing is. A chart never drawn leaves them out and says so.
        var charts = new List<Chart> { chart.MainChart };
        if (expected.Count > chart.GetSeries(chart.MainChart).Count)
        {
            charts.Add(chart.OverlayChart!);
        }

        var shapes = charts.SelectMany(c => c.Texts).Where(text => text.Kind is ChartTextKind.FreeText or ChartTextKind.Unattached).ToList();
        var drawn = chart.MainChart.ChartArea.Box is { Width: > 0, Height: > 0 } ? shapes : [];
        Assert.Equal(shapes.Count - drawn.Count, issues.Count(issue => issue.Kind == ExcelExportIssueKind.ChartTextLeftOut));
        var (types, texts) = Drawing(records);
        Assert.Equal(drawn.Select(text => text.IsArrow ? LineShape : TextBoxShape), types);
        Assert.Equal(drawn.Where(text => !text.IsArrow).Select(text => Truncated((text.Text ?? "").Replace('\r', '\n'))), texts);
        Assert.Equal(drawn.Count > 0, GlobalRecords(stream.ToArray()).Any(record => record.Number == MsoDrawingGroupRecord));
    }

    [Fact]
    public void Xls_SheetWithTwoChartsOfShapes_NumbersEachDrawing()
    {
        // BREAKEVEN with its two charts, each with free text and an arrow: the drawing group in the globals has a
        // cluster for each chart sheet's drawing (OfficeArtFDGG, [MS-ODRAW] 2.2.48), its id from 1, and each drawing's
        // OfficeArtFDG gives its id as its instance and counts its shapes with the group shape.
        var options = new ExcelExportOptions();
        foreach (string name in new[] { "BREAK CHART", "PROFIT CHART" })
        {
            options.Charts.Add(new ExcelExportChart(ChartDocument.Load(SampleFile("Excel 1.5/" + name)), name));
        }

        using var stream = new MemoryStream();
        ExcelDocument.Load(SampleFile("Excel 1.5/BREAKEVEN")).ExportXls(stream, options);
        byte[] file = stream.ToArray();
        byte[] stream8 = ExportTests.Biff8File.WorkbookStream(file);
        var group = GlobalRecords(file).Single(record => record.Number == MsoDrawingGroupRecord).Data;
        Assert.Equal(3, BinaryPrimitives.ReadInt32LittleEndian(group.AsSpan(20)));   // clusters + 1
        Assert.Equal(2, BinaryPrimitives.ReadInt32LittleEndian(group.AsSpan(28)));   // drawings
        var charts = GlobalRecords(file).Where(record => record.Number == BoundSheetRecord && record.Data[5] == 2).ToList();
        Assert.Equal(2, charts.Count);
        for (int i = 0; i < charts.Count; i++)
        {
            var records = Records(stream8, BinaryPrimitives.ReadInt32LittleEndian(charts[i].Data), stopAtEof: true);
            var fdg = OfficeArtRecords(records).First(record => record.Type == FdgRecord).Data;
            Assert.Equal(i + 1, BinaryPrimitives.ReadUInt16LittleEndian(fdg) >> 4);
            int shapes = Drawing(records).Types.Count;
            Assert.Equal(shapes + 1, BinaryPrimitives.ReadInt32LittleEndian(fdg.AsSpan(8)));
            Assert.Equal((i + 1, shapes + 1), (BinaryPrimitives.ReadInt32LittleEndian(group.AsSpan(32 + 8 * i)), BinaryPrimitives.ReadInt32LittleEndian(group.AsSpan(36 + 8 * i))));
        }
    }

    [Fact]
    public void Xls_FreeTextAndArrows_ArePlacedInTheChartArea()
    {
        // BREAK CHART's "Revenue" box is 840 by 300 twips at (6374, 3016) up from the foot of a 9113 by 4821 chart
        // area; its arrow runs from (4528, 3247) to (5091, 2630). The drawing places them in 4000ths of the area
        // across and down.
        var records = ExportXls(ChartDocument.Load(SampleFile("Excel 1.5/BREAK CHART")));
        var anchors = Anchors(records);
        var texts = Drawing(records).Texts;
        int revenue = texts.IndexOf("Revenue");
        Assert.Equal((Sprc(6374, 9113), Sprc(4821 - 3316, 4821), Sprc(7214, 9113), Sprc(4821 - 3016, 4821)), anchors[revenue].Box);
        var arrow = anchors[^1];
        Assert.Equal((Sprc(4528, 9113), Sprc(4821 - 3247, 4821), Sprc(5091, 9113), Sprc(4821 - 2630, 4821)), arrow.Box);
        Assert.Equal(0u, arrow.Flags & 0xC0);

        static int Sprc(int twips, int size) => (int)Math.Round(4000.0 * twips / size);
    }

    [Fact]
    public void Xls_SheetWithItsChart_RefersToTheSheet()
    {
        var sheet = ExcelDocument.CreateWorksheet();
        sheet.Cells["B1"].SetValue("Jan");
        sheet.Cells["C1"].SetValue("Feb");
        sheet.Cells["A2"].SetValue("Apples");
        sheet.Cells["B2"].SetValue(1);
        sheet.Cells["C2"].SetValue(2);
        var chart = ChartDocument.CreateFromRange(sheet, ExcelRange.Parse("A1:C2"), "Disk:Sales");

        var options = new ExcelExportOptions { SheetName = "Sales", DocumentName = "Sales" };
        options.Charts.Add(new ExcelExportChart(chart, "Sales Chart"));
        using var stream = new MemoryStream();
        Assert.True(sheet.ExportXls(stream, options));
        byte[] file = stream.ToArray();

        var globals = GlobalRecords(file);
        var sheets = globals.Where(record => record.Number == BoundSheetRecord).ToList();
        Assert.Equal([0, 2], sheets.Select(record => (int)record.Data[5]));
        Assert.Equal(["Sales", "Sales Chart"], sheets.Select(record => ShortText(record.Data.AsSpan(6))));

        // The values and categories are tArea3d references through an EXTERNSHEET entry for the workbook's own
        // first sheet.
        var workbook = ExportTests.Biff8File.Read(file);
        var references = ChartSubstream(file).Where(record => record.Number == BraiRecord && record.Data[0] is 1 or 2)
            .Select(record => record.Data).ToList();
        Assert.Equal(2, references.Count);
        foreach (byte[] reference in references)
        {
            Assert.Equal(2, reference[1]);
            Assert.Equal(0x3B, reference[8]);
            var (book, (first, last)) = workbook.ExternSheets[BinaryPrimitives.ReadUInt16LittleEndian(reference.AsSpan(9))];
            Assert.True(workbook.SupBooks[book].Count > 0 && !workbook.SupBooks[book].IsSameSheet);
            Assert.Equal((0, 0), (first, last));
        }

        // Values B2:C2, then categories B1:C1: rows and columns from 0.
        Assert.Equal(Le([1, 1, 1, 2]), references[0].AsSpan(11, 8).ToArray());
        Assert.Equal(Le([0, 0, 1, 2]), references[1].AsSpan(11, 8).ToArray());
    }

    [Theory]
    [InlineData(ChartType.Line, false, false, 0)]
    [InlineData(ChartType.Line, true, false, 1)]
    [InlineData(ChartType.Line, false, true, 3)]
    [InlineData(ChartType.Area, true, false, 1)]
    [InlineData(ChartType.Area, false, true, 3)]
    public void Xls_StackedLinesAndAreas_SetBiff8sFlags(ChartType type, bool stacked, bool percent, int flags)
    {
        // [MS-XLS] 2.4.157 and 2.4.3: fStacked is bit 0 and f100 bit 1, which needs fStacked.
        var chart = ChartFromRange();
        chart.MainChart.Type = type;
        chart.MainChart.IsStacked = stacked;
        chart.MainChart.IsPercent = percent;
        var record = ExportXls(chart).Single(record => record.Number == (type == ChartType.Line ? LineRecord : AreaRecord));
        Assert.Equal(flags, BinaryPrimitives.ReadUInt16LittleEndian(record.Data));
    }

    [Fact]
    public void Xls_LogarithmicScale_KeepsItsExponents()
    {
        // Excel 1.x and BIFF8 both hold a logarithmic scale's ends as exponents of ten: 10 to 1000 is 1 to 3.
        var chart = ChartFromRange();
        var scale = chart.MainChart.ValueScale;
        scale.IsLogarithmic = true;
        (scale.Minimum, scale.AutomaticMinimum) = (1, false);
        (scale.Maximum, scale.AutomaticMaximum) = (3, false);
        var range = ExportXls(chart).Single(record => record.Number == ValueRangeRecord).Data;
        Assert.Equal(1.0, BinaryPrimitives.ReadDoubleLittleEndian(range));
        Assert.Equal(3.0, BinaryPrimitives.ReadDoubleLittleEndian(range.AsSpan(8)));
        Assert.NotEqual(0, BinaryPrimitives.ReadUInt16LittleEndian(range.AsSpan(40)) & 0x20);
    }

    [Fact]
    public void Xls_ChartOfOneNamedSeries_IsTitledWithItsName()
    {
        // Excel 1.x titles a chart of one named series with that name when the chart has no title of its own.
        string? last = null;
        bool titled = false;
        foreach (var (number, data) in ExportXls(ChartFromRange()))
        {
            if (number == SeriesTextRecord)
            {
                last = SeriesText(data);
            }
            else if (number == ObjectLinkRecord && BinaryPrimitives.ReadUInt16LittleEndian(data) == 1)
            {
                Assert.Equal("Apples", last);
                titled = true;
            }
        }

        Assert.True(titled);
    }

    [Fact]
    public void Xls_PieSlice_KeepsItsExplosion()
    {
        var chart = ChartFromRange();
        chart.MainChart.Type = ChartType.Pie;
        chart.MainChart.AddPointFormat(1).Explosion = 25;
        var records = ExportXls(chart);
        var slices = new Dictionary<int, int>();
        int point = -1;
        foreach (var (number, data) in records)
        {
            if (number == DataFormatRecord)
            {
                point = BinaryPrimitives.ReadInt16LittleEndian(data);
            }
            else if (number == PieFormatRecord)
            {
                slices[point] = BinaryPrimitives.ReadUInt16LittleEndian(data);
            }
        }

        // The series' own format, then each slice's, counted from 0: the second slice is pulled out.
        Assert.Equal(0, slices[-1]);
        Assert.Equal(0, slices[0]);
        Assert.Equal(25, slices[1]);
    }

    // OfficeArt's shape types for a line and a text box ([MS-ODRAW] 2.4.24), and its records: a container's version,
    // OfficeArtFSP and OfficeArtClientAnchorChart.
    internal const int LineShape = 20, TextBoxShape = 202;

    private const int ContainerVersion = 0xF, FdgRecord = 0xF008, FspRecord = 0xF00A, ClientAnchorRecord = 0xF010;

    private const int MsoDrawingGroupRecord = 0x00EB, MsoDrawingRecord = 0x00EC, TxORecord = 0x01B6, ContinueRecord = 0x003C;

    private const int EofRecord = 0x000A, BoundSheetRecord = 0x0085, NumberRecord = 0x0203, SeriesRecord = 0x1003,
        DataFormatRecord = 0x1006, PieFormatRecord = 0x100B, SeriesTextRecord = 0x100D, LineRecord = 0x1018,
        AreaRecord = 0x101A, ValueRangeRecord = 0x101F, ObjectLinkRecord = 0x1027, BeginRecord = 0x1033,
        EndRecord = 0x1034, BraiRecord = 0x1051, SIIndexRecord = 0x1065;

    // The chart sheet's records of a chart exported as .xls.
    internal static List<(int Number, byte[] Data)> ExportXls(ChartDocument chart)
    {
        using var stream = new MemoryStream();
        chart.ExportXls(stream);
        return ChartSubstream(stream.ToArray());
    }

    private static List<(int Number, byte[] Data)> Records(byte[] stream, int position, bool stopAtEof)
    {
        var records = new List<(int, byte[])>();
        while (position + 4 <= stream.Length)
        {
            int number = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(position));
            int length = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(position + 2));
            records.Add((number, stream.AsSpan(position + 4, length).ToArray()));
            position += 4 + length;
            if (stopAtEof && number == EofRecord)
            {
                break;
            }
        }

        return records;
    }

    private static List<(int Number, byte[] Data)> GlobalRecords(byte[] file)
        => Records(ExportTests.Biff8File.WorkbookStream(file), 0, stopAtEof: true);

    // The records of the workbook's chart sheet, from its BOF, which its BOUNDSHEET record points at.
    private static List<(int Number, byte[] Data)> ChartSubstream(byte[] file)
    {
        byte[] stream = ExportTests.Biff8File.WorkbookStream(file);
        var sheet = Records(stream, 0, stopAtEof: true).Single(record => record.Number == BoundSheetRecord && record.Data[5] == 2);
        int position = BinaryPrimitives.ReadInt32LittleEndian(sheet.Data);
        var records = Records(stream, position, stopAtEof: true);
        Assert.Equal((0x0809, 0x0600, 0x0020), (records[0].Number, BinaryPrimitives.ReadUInt16LittleEndian(records[0].Data), BinaryPrimitives.ReadUInt16LittleEndian(records[0].Data.AsSpan(2))));
        return records;
    }

    // Each series' values, from the Number records after SIIndex 1: a record's row is the point and its column the
    // series.
    private static Dictionary<int, List<double>> SeriesValues(List<(int Number, byte[] Data)> records)
    {
        var values = new Dictionary<int, List<double>>();
        int index = 0;
        foreach (var (number, data) in records)
        {
            if (number == SIIndexRecord)
            {
                index = BinaryPrimitives.ReadUInt16LittleEndian(data);
            }
            else if (number == NumberRecord && index == 1)
            {
                int series = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(2));
                var list = values.TryGetValue(series, out var found) ? found : values[series] = [];
                Assert.Equal(list.Count, BinaryPrimitives.ReadUInt16LittleEndian(data));
                list.Add(BinaryPrimitives.ReadDoubleLittleEndian(data.AsSpan(6)));
            }
        }

        return values;
    }

    // The shapes of a chart sheet's drawing, in order, and the text of each text box. The OfficeArt records of every
    // MsoDrawing record together must nest exactly: each container holds whole records. A TxO record's text is in the
    // CONTINUE record after it, a flags byte then the characters.
    internal static (List<int> Types, List<string> Texts) Drawing(List<(int Number, byte[] Data)> records)
    {
        var types = new List<int>();
        foreach (var (_, header, data) in OfficeArtRecords(records))
        {
            if (header == FspRecord && !IsGroupShape(data))
            {
                types.Add(Instance(data));
            }
        }

        var texts = new List<string>();
        for (int i = 0; i < records.Count; i++)
        {
            if (records[i].Number == TxORecord)
            {
                int length = BinaryPrimitives.ReadUInt16LittleEndian(records[i].Data.AsSpan(10));
                if (length == 0)
                {
                    texts.Add("");
                    continue;
                }

                Assert.Equal(ContinueRecord, records[i + 1].Number);
                var characters = records[i + 1].Data;
                texts.Add(characters[0] == 0
                    ? string.Concat(characters.Skip(1).Take(length).Select(b => (char)b))
                    : System.Text.Encoding.Unicode.GetString(characters, 1, 2 * length));
            }
        }

        return (types, texts);

        static bool IsGroupShape(byte[] fsp) => (BinaryPrimitives.ReadUInt32LittleEndian(fsp.AsSpan(12)) & 1) != 0;
        static int Instance(byte[] record) => BinaryPrimitives.ReadUInt16LittleEndian(record) >> 4;
    }

    // Each shape's anchor in the chart: its corners in 4000ths of the chart area, and its shape's flags.
    private static List<((int Left, int Top, int Right, int Bottom) Box, uint Flags)> Anchors(List<(int Number, byte[] Data)> records)
    {
        var anchors = new List<((int, int, int, int), uint)>();
        uint flags = 0;
        foreach (var (_, header, data) in OfficeArtRecords(records))
        {
            if (header == FspRecord)
            {
                flags = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(12));
            }
            else if (header == ClientAnchorRecord)
            {
                var corner = data.AsSpan(10);
                anchors.Add(((BinaryPrimitives.ReadInt32LittleEndian(corner), BinaryPrimitives.ReadInt32LittleEndian(corner[4..]),
                    BinaryPrimitives.ReadInt32LittleEndian(corner[8..]), BinaryPrimitives.ReadInt32LittleEndian(corner[12..])), flags));
            }
        }

        return anchors;
    }

    // The OfficeArt records of the MsoDrawing records, innermost first within each container: each a depth, its type
    // and its whole bytes from its header.
    private static List<(int Depth, int Type, byte[] Data)> OfficeArtRecords(List<(int Number, byte[] Data)> records)
    {
        byte[] drawing = [.. records.Where(record => record.Number == MsoDrawingRecord).SelectMany(record => record.Data)];
        var found = new List<(int, int, byte[])>();
        Walk(0, drawing.Length, 0);
        return found;

        void Walk(int position, int end, int depth)
        {
            while (position < end)
            {
                int version = BinaryPrimitives.ReadUInt16LittleEndian(drawing.AsSpan(position)) & 0xF;
                int type = BinaryPrimitives.ReadUInt16LittleEndian(drawing.AsSpan(position + 2));
                int length = BinaryPrimitives.ReadInt32LittleEndian(drawing.AsSpan(position + 4));
                Assert.True(position + 8 + length <= end);
                found.Add((depth, type, drawing.AsSpan(position, 8 + length).ToArray()));
                if (version == ContainerVersion)
                {
                    Walk(position + 8, position + 8 + length, depth + 1);
                }

                position += 8 + length;
            }

            Assert.Equal(end, position);
        }
    }

    // SeriesText ([MS-XLS] 2.4.254): two reserved bytes, then a ShortXLUnicodeString.
    private static string SeriesText(byte[] data) => ShortText(data.AsSpan(2));

    private static string ShortText(ReadOnlySpan<byte> data)
    {
        int length = data[0];
        return data[1] == 0
            ? string.Concat(data.Slice(2, length).ToArray().Select(b => (char)b))
            : System.Text.Encoding.Unicode.GetString(data.Slice(2, 2 * length));
    }

    private static string Truncated(string text) => text.Length > byte.MaxValue ? text[..byte.MaxValue] : text;

    private static byte[] Le(ushort[] words) => [.. words.SelectMany(word => new[] { (byte)word, (byte)(word >> 8) })];

    private static ChartDocument ChartFromRange()
    {
        var sheet = ExcelDocument.CreateWorksheet();
        sheet.Cells["B1"].SetValue("Jan");
        sheet.Cells["C1"].SetValue("Feb");
        sheet.Cells["A2"].SetValue("Apples");
        sheet.Cells["B2"].SetValue(1);
        sheet.Cells["C2"].SetValue(2);
        return ChartDocument.CreateFromRange(sheet, ExcelRange.Parse("A1:C2"), "Disk:Sales");
    }

    private static XElement ExportChart(ChartDocument chart)
    {
        using var stream = new MemoryStream();
        chart.ExportXlsx(stream);
        using var zip = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read);
        var space = CheckPackage(zip)["xl/charts/chart1.xml"].Root!;
        CheckOrder(space);
        return space;
    }

    // Reads every part, and checks that each has a content type and each relationship's part is there.
    private static Dictionary<string, XDocument> CheckPackage(ZipArchive zip)
    {
        var parts = new Dictionary<string, XDocument>(StringComparer.Ordinal);
        foreach (var entry in zip.Entries)
        {
            using var part = entry.Open();
            parts[entry.FullName] = XDocument.Load(part);
        }

        var types = parts["[Content_Types].xml"].Root!;
        var defaults = types.Elements(ContentTypes + "Default").Select(d => (string)d.Attribute("Extension")!).ToHashSet();
        var overrides = types.Elements(ContentTypes + "Override").Select(o => ((string)o.Attribute("PartName")!).TrimStart('/')).ToHashSet();
        foreach (string name in parts.Keys)
        {
            if (name != "[Content_Types].xml")
            {
                Assert.True(overrides.Contains(name) || defaults.Contains(Path.GetExtension(name).TrimStart('.')), $"{name} has no content type");
            }
        }

        Assert.All(overrides, name => Assert.True(parts.ContainsKey(name), $"{name} is not in the package"));
        foreach (var (name, document) in parts)
        {
            if (!name.EndsWith(".rels", StringComparison.Ordinal))
            {
                continue;
            }

            string folder = Path.GetDirectoryName(Path.GetDirectoryName(name))!.Replace('\\', '/');
            foreach (var relationship in document.Root!.Elements(PackageRelationships + "Relationship"))
            {
                if ((string?)relationship.Attribute("TargetMode") == "External")
                {
                    continue;
                }

                string target = Path.GetFullPath(Path.Combine("/" + folder, (string)relationship.Attribute("Target")!)).Replace('\\', '/');
                target = target[(target.IndexOf('/') + 1)..];
                if (Path.IsPathRooted(target))
                {
                    target = target.TrimStart('/');
                }

                Assert.True(parts.ContainsKey(target), $"{name} refers to {target}, which is missing");
            }
        }

        return parts;
    }

    // Checks every chart element's children against the schema's order.
    private static void CheckOrder(XElement element)
    {
        foreach (var child in element.Descendants().Prepend(element))
        {
            if (child.Name.Namespace != C)
            {
                continue;
            }

            string key = child.Name.LocalName == "ser" ? child.Parent!.Name.LocalName + "/ser" : child.Name.LocalName;
            if (!ChildOrder.TryGetValue(key, out var order))
            {
                continue;
            }

            int last = -1;
            foreach (var grandchild in child.Elements())
            {
                string name = grandchild.Name.LocalName;
                if (key == "plotArea" && (name.EndsWith("Chart", StringComparison.Ordinal) || name.EndsWith("Ax", StringComparison.Ordinal)))
                {
                    name = name.EndsWith("Chart", StringComparison.Ordinal) ? "*Chart" : "*Ax";
                }

                int index = Array.IndexOf(order, name);
                Assert.True(index >= 0, $"{key} cannot hold {grandchild.Name.LocalName}");
                Assert.True(index >= last, $"{key}: {grandchild.Name.LocalName} is out of order");
                last = index;
            }
        }
    }

    private static string WithoutControls(string text) => string.Concat(text.Where(c => c >= ' ' || c is '\t' or '\n'));
}
