using System.Buffers;
using MacExcelReader.Charts;
using MacExcelReader.Rendering;
using static MacExcelReader.Tests.TestData;

namespace MacExcelReader.Tests;

/// <summary>
/// Corrupts files at random and checks that the library only ever reports <see cref="ExcelFormatException"/>.
/// </summary>
public class FuzzTests
{
    // Every sheet and chart, at a lower iteration count than before because there are many more.
    public static TheoryData<string> Samples => new(AllSamples());

    [Theory]
    [MemberData(nameof(Samples))]
    public void CorruptedSamples_OnlyThrowFormatExceptions(string name)
    {
        var original = File.ReadAllBytes(SampleFile(name));
        var random = new Random(Seed(name));
        for (int iteration = 0; iteration < 150; iteration++)
        {
            Exercise(Corrupt(original, random));
        }
    }

    // Each sample corrupted and put through everything the library does with a document: recalculating,
    // formatting and laying out each cell, the exports, drawing its window and the pages it prints on, and the
    // clipboard. Excel's limits on what a file holds (a drawing size, a scale, a formula's operands) are what a
    // corrupted file breaks, and every one must give ExcelFormatException or be passed over as Excel passes it over.
    [Theory]
    [MemberData(nameof(Samples))]
    public void CorruptedSamples_CanBeUsedOrThrowFormatExceptions(string name)
    {
        // One corrupted copy of each sample keeps the test to a few minutes; the seed differs from sample to sample.
        var random = new Random(Seed(name) ^ 0x5A5A);
        byte[] bytes = Corrupt(File.ReadAllBytes(SampleFile(name)), random, maxChanges: random.Next(2) == 0 ? 4 : 40);
        if (bytes.Length > 0 && bytes[0] == 0x01)
        {
            UseChart(bytes);
        }
        else if (!(bytes.Length > 1 && bytes[0] == 0 && bytes[1] == 0))
        {
            ExcelDocument document;
            try
            {
                document = ExcelDocument.Read(bytes);
            }
            catch (ExcelFormatException)
            {
                return;
            }

            UseSheet(document);
        }
    }

    // A drawing size of a few twips scales the chart's points millions of pixels out of a window, which the renderer
    // once filled row by row, and an oval past QuickDraw's 16-bit plane, whose sums overflowed and never ended.
    [Theory]
    [InlineData("Excel 1.00/Scale Stacked Area")]
    [InlineData("Excel 1.00/Draw Pie Percent Small")]
    public void TinyDrawingSize_StillDraws(string sample)
    {
        var chart = ChartDocument.Load(SampleFile(sample));
        chart.ChartWidth = 1;
        chart.ChartHeight = 1;

        var bitmap = ChartRenderer.Render(chart, RenderTests.BoxFonts());

        Assert.True(bitmap.Width > 0 && bitmap.Height > 0);
    }

    [Fact]
    public void UndefinedPattern_IsAFormatError()
    {
        var chart = ChartDocument.Load(SampleFile("Excel 1.00/Scale Stacked Area"));
        chart.MainChart.PlotArea.BackgroundPattern = (ChartPattern)99;

        Assert.Throws<ExcelFormatException>(() => ChartRenderer.Render(chart, RenderTests.BoxFonts()));
    }

    [Fact]
    public void FormulaMissingAnOperand_KeepsItsValue()
    {
        // =1+ stored without its second operand: the sum has one value under it, not two.
        var document = ExcelDocument.CreateWorksheet();
        byte[] tokens = ExcelFormula.Parse("=1+2", document).Expression.ToArray();
        Assert.Equal(0x03, tokens[^1]);
        var formula = new ExcelFormula([.. tokens[..3], tokens[^1]]);
        formula.SetResult(ExcelValue.FromNumber(7));
        var cell = document.Cells["A1"];
        cell.SetFormula(formula);

        new ExcelCalculator(document).Recalculate();

        Assert.Equal(7, cell.Value.Number);
    }

    // A seed from the name that stays the same from run to run (string.GetHashCode changes with each process).
    private static int Seed(string name)
    {
        int seed = 17;
        foreach (char c in name)
        {
            seed = unchecked(seed * 31 + c);
        }

        return seed & 0x7FFF;
    }

    private static byte[] Corrupt(byte[] original, Random random, int maxChanges = 4)
    {
        var bytes = (byte[])original.Clone();
        int changes = 1 + random.Next(maxChanges);
        for (int i = 0; i < changes; i++)
        {
            bytes[random.Next(bytes.Length)] = (byte)random.Next(256);
        }

        if (random.Next(10) == 0)
        {
            Array.Resize(ref bytes, random.Next(bytes.Length));
        }

        return bytes;
    }

    private static void Try(Action action)
    {
        try
        {
            action();
        }
        catch (ExcelFormatException)
        {
        }
    }

    private static void UseChart(byte[] bytes)
    {
        ChartDocument chart;
        try
        {
            chart = ChartDocument.Read(bytes);
        }
        catch (ExcelFormatException)
        {
            return;
        }

        var fonts = RenderTests.BoxFonts();
        Try(() =>
        {
            foreach (var each in chart.Charts)
            {
                _ = chart.GetSeries(each);
                _ = chart.GetDataRange(each);
            }
        });
        Try(() => ChartRenderer.Render(chart, fonts));
        Try(() => ChartRenderer.RenderColour(chart, fonts));
        Try(() => chart.ExportXlsx(new MemoryStream(), out _));
        Try(() => chart.ExportXls(new MemoryStream(), out _));
        Try(() => chart.UpdateLayout(fonts));
    }

    private static void UseSheet(ExcelDocument document)
    {
        Try(() => document.ExportSylk(new ArrayBufferWriter<byte>()));
        foreach (var entry in document.Cells.NonEmptyCells)
        {
            Try(() =>
            {
                var cell = entry.GetCell();
                _ = cell.Value;
                _ = cell.Formula?.ToText(document);
                _ = ExcelValueFormatter.FormatCell(cell, document, column: entry.Column);
                _ = ExcelValueFormatter.LayoutCell(document, entry.Row, entry.Column);
            });
        }

        Try(() => new ExcelCalculator(document).Recalculate());
        Try(() => document.ExportText(new ArrayBufferWriter<byte>()));
        Try(() => document.ExportWks(new ArrayBufferWriter<byte>()));
        Try(() => document.ExportXlsx(new MemoryStream(), out _));
        Try(() => document.ExportXls(new MemoryStream(), out _));
        if (document.Windows.Count > 0)
        {
            var fonts = RenderTests.BoxFonts();
            Try(() => ExcelRenderer.Render(document, fonts));
            Try(() => ExcelRenderer.RenderColour(document, fonts));
            Try(() => ExcelPrintPreview.GetPages(document));
        }

        Try(() => document.CopyToClipboard(new ExcelRange(0, 0, 7, 2)).ToScrap());
    }

    [Fact]
    public void CorruptedCharts_OnlyThrowFormatExceptions()
    {
        var chart = ChartDocument.Create(ChartType.ColumnOrBar);
        chart.MainChart.Texts.Add(ChartText.Create(ChartTextKind.ChartTitle, "Title"));
        chart.Series.Add(ChartSeries.Create("S", [1, 2, 3], "Data", "R1C1:R1C3"));
        var original = chart.ToArray();
        var random = new Random(1234);
        for (int iteration = 0; iteration < 400; iteration++)
        {
            var bytes = (byte[])original.Clone();
            for (int i = 0; i < 1 + random.Next(3); i++)
            {
                bytes[random.Next(bytes.Length)] = (byte)random.Next(256);
            }

            try
            {
                var document = ChartDocument.Read(bytes);
                _ = document.ToArray();
            }
            catch (ExcelFormatException)
            {
            }
            catch (InvalidOperationException)
            {
                // A document that reads but cannot be written as-is (for example three charts).
            }
        }
    }

    private static void Exercise(byte[] bytes)
    {
        // Workspace ("Resume Excel") files start with a zero word.
        if (bytes.Length > 1 && bytes[0] == 0 && bytes[1] == 0)
        {
            try
            {
                _ = ExcelWorkspace.Read(bytes).ToArray();
            }
            catch (ExcelFormatException)
            {
            }
            catch (InvalidOperationException)
            {
            }

            return;
        }

        if (bytes.Length > 0 && bytes[0] == 0x01)
        {
            try
            {
                _ = ChartDocument.Read(bytes).ToArray();
            }
            catch (ExcelFormatException)
            {
            }
            catch (InvalidOperationException)
            {
                // A corrupted chart can read but not be writable as-is.
            }

            return;
        }

        try
        {
            // The SYLK export reads untouched cells from the file's bytes, so try it before any cell is created.
            ExcelDocument.Read(bytes).ExportSylk(new System.Buffers.ArrayBufferWriter<byte>());

            var document = ExcelDocument.Read(bytes);
            foreach (var entry in document.Cells.NonEmptyCells)
            {
                var cell = entry.GetCell();
                _ = cell.Value;
                if (cell.Formula is { } formula)
                {
                    _ = formula.ToText(document);
                }
            }

            foreach (var name in document.Names)
            {
                _ = name.GetDefinitionText(document);
            }

            _ = document.ToArray();
        }
        catch (ExcelFormatException)
        {
        }
        catch (InvalidOperationException ex) when (ex.Message.Contains("too long") || ex.Message.Contains("1 MB"))
        {
            // A corrupted document can read but exceed a limit when written.
        }
    }

    [Theory]
    [InlineData(1e4, 1e3)]
    [InlineData(1e60, 1e59)]
    public void HugeLogarithmicScale_StillDraws(double end, double unit)
    {
        // The minor ticks and gridlines were worked out decade by decade, without end once a decade no longer changed the
        // value.
        var chart = ChartDocument.Load(SampleFile("Excel 1.00/Draw Library Line"));
        var scale = chart.MainChart.ValueScale;
        scale.IsLogarithmic = true;
        (scale.Minimum, scale.Maximum, scale.MajorUnit) = (-end, end, unit);
        scale.AutomaticMinimum = scale.AutomaticMaximum = scale.AutomaticMajorUnit = false;
        chart.MainChart.ValueAxis.MinorTickMarks = TickMarkType.Cross;
        chart.MainChart.ValueAxis.MinorGridlines.Pattern = ChartPattern.Solid;

        Assert.True(ChartRenderer.Render(chart, RenderTests.BoxFonts()).Width > 0);
    }

    [Fact]
    public void TinyMajorUnit_DrawsFiveHundredTicks()
    {
        // Excel limits a unit to a 500th of the scale each time it draws the chart (docs/Display.md).
        MonoBitmap Draw(double unit)
        {
            var chart = ChartDocument.Load(SampleFile("Excel 1.00/Draw Library Line"));
            var scale = chart.MainChart.ValueScale;
            scale.AutomaticMinimum = scale.AutomaticMaximum = scale.AutomaticMajorUnit = false;
            (scale.Minimum, scale.Maximum, scale.MajorUnit) = (0, 5, unit);
            return ChartRenderer.Render(chart, RenderTests.BoxFonts());
        }

        Assert.Equal(Draw(5.0 / 500).ToPng(), Draw(0.0001).ToPng());
    }

    [Fact]
    public void OverlappingSeriesRecords_AreAFormatError()
    {
        // A record's length was not checked against what it holds, so records could share their bytes and a small file
        // hold any number of points.
        var chart = ChartDocument.Load(SampleFile("Excel 1.00/Draw Library Line"));
        var bytes = chart.ToArray();
        int seriesOffset = (bytes[26] << 8) | bytes[27];
        var damaged = new byte[seriesOffset + 100_000];
        bytes.AsSpan(0, seriesOffset).CopyTo(damaged);
        ReadOnlySpan<byte> pattern = [0x00, 0x05, 0x01, 0x00, 0xFF];
        for (int i = seriesOffset; i < damaged.Length; i++)
        {
            damaged[i] = pattern[(i - seriesOffset) % pattern.Length];
        }

        (damaged[24], damaged[25]) = (0, 200);
        Assert.Throws<ExcelFormatException>(() => ChartDocument.Read(damaged));
    }

    [Theory]
    [InlineData(4000, false)]
    [InlineData(5000, true)]
    [InlineData(9000, true)]
    [InlineData(70000, true)]
    public void SeriesTooLargeForAChartFile_IsRefused(int points, bool refused)
    {
        var chart = ChartDocument.Create(ChartType.Line);
        for (int i = 0; i < 2; i++)
        {
            chart.Series.Add(ChartSeries.Create("S" + i, Enumerable.Range(0, points).Select(n => (double)n), "Data", $"R1C{i + 1}:R{points}C{i + 1}"));
        }

        if (refused)
        {
            Assert.Throws<InvalidOperationException>(chart.ToArray);
        }
        else
        {
            Assert.Equal(["S0", "S1"], ChartDocument.Read(chart.ToArray()).Series.Select(s => s.Name));
        }
    }
}
