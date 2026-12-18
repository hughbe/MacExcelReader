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
