using MacExcelReader.Charts;
using MacExcelReader.Rendering;
using static MacExcelReader.Tests.TestData;

namespace MacExcelReader.Tests;

/// <summary>
/// Reading a document leaves no trace: what Save writes is the same whether or not anything was read first, and any
/// number of threads may read one document at once.
/// </summary>
public class ReadingTests
{
    public static TheoryData<string> Sheets => AllSheets();

    public static TheoryData<string> Charts => AllCharts();

    [Theory]
    [MemberData(nameof(Sheets))]
    public void ReadingEveryCell_LeavesTheSavedFileAsItWas(string sample)
    {
        // Every sample saves back byte for byte; reading all its cells, values, formulas and formats first, and the
        // extent Save works out, must not change that.
        byte[] file = File.ReadAllBytes(SampleFile(sample));
        var document = ExcelDocument.Read(file);
        _ = Describe(document);
        _ = document.GetReferencedExtent();
        Assert.Equal(file, document.ToArray());
        Assert.Equal(file, document.ToArray());
    }

    [Theory]
    [MemberData(nameof(Charts))]
    public void ReadingAChart_LeavesTheSavedFileAsItWas(string sample)
    {
        byte[] file = File.ReadAllBytes(SampleFile(sample));
        var document = ChartDocument.Read(file);
        foreach (var chart in document.Charts)
        {
            _ = (chart.ChartArea.Border.Pattern, chart.PlotArea.BackgroundPattern, chart.CategoryAxis.Line.Pattern, chart.ValueScale.Minimum, chart.XScale?.Maximum);
        }

        Assert.Equal(file, document.ToArray());
    }

    [Fact]
    public void ReadingOnManyThreads_GivesWhatOneThreadDoes()
    {
        // Eight threads read the same documents at once, each in its own order, decoding text and formulas, formatting
        // with the shared built-in number formats and rendering. Each sees what one thread alone sees, and the same
        // cell objects and formulas.
        string[] samples = ["Expenses", "BREAKEVEN", "LOAN1", "Functions 1.5 Edges", "Render Geneva 11"];
        var fonts = RenderTests.BoxFonts();
        foreach (string sample in samples)
        {
            byte[] file = File.ReadAllBytes(SamplePath(sample));
            string expected = Describe(ExcelDocument.Read(file));
            byte[] expectedPixels = ExcelRenderer.Render(ExcelDocument.Read(file), fonts).Bits;
            for (int round = 0; round < 4; round++)
            {
                var document = ExcelDocument.Read(file);
                var results = new string[8];
                var cells = new ExcelCell?[8];
                var pixels = new byte[8][];
                using var start = new Barrier(results.Length);
                Parallel.For(0, results.Length, new ParallelOptions { MaxDegreeOfParallelism = results.Length }, i =>
                {
                    start.SignalAndWait();
                    results[i] = Describe(document, reverse: i % 2 == 1);
                    cells[i] = document.Cells.Find(0, 0);
                    pixels[i] = ExcelRenderer.Render(document, fonts).Bits;
                });

                Assert.All(results, result => Assert.Equal(expected, result));
                Assert.All(cells, cell => Assert.Same(cells[0], cell));
                Assert.All(pixels, image => Assert.Equal(expectedPixels, image));
                Assert.Equal(file, document.ToArray());
            }
        }
    }

    [Fact]
    public void ChangingAFormulaReadFromAFile_IsSaved()
    {
        // A formula decoded from the file and given a new result through its own SetResult, with nothing else in the
        // cell changed, is written with that result, not copied from the file.
        var document = Load("BREAKEVEN");
        var (row, column) = FirstFormula(document);
        document.Cells.Find(row, column)!.Formula!.SetResult(1234.5);
        var saved = ExcelDocument.Read(document.ToArray());
        Assert.Equal(ExcelValue.FromNumber(1234.5), saved.Cells.Find(row, column)!.Value);
    }

    [Fact]
    public void ChangingACellsFormats_IsSaved()
    {
        // A cell found and only made bold is written bold, not copied from the file.
        var document = Load("BREAKEVEN");
        var (row, column) = FirstFormula(document);
        var cell = document.Cells.Find(row, column)!;
        bool bold = !cell.Bold;
        cell.Bold = bold;
        Assert.Equal(bold, ExcelDocument.Read(document.ToArray()).Cells.Find(row, column)!.Bold);
    }

    private static (int Row, int Column) FirstFormula(ExcelDocument document)
    {
        foreach (var cell in document.Cells.NonEmptyCells)
        {
            if (cell.Type is ExcelCellType.Formula or ExcelCellType.NumericFormula)
            {
                return (cell.Row, cell.Column);
            }
        }

        throw new InvalidOperationException("The sample has no formula.");
    }

    // Everything a reader asks of each cell, as text: its value, formula, display and the cell formatted.
    private static string Describe(ExcelDocument document, bool reverse = false)
    {
        var text = new System.Text.StringBuilder();
        int rows = document.Cells.RowCount, columns = document.Cells.ColumnCount;
        for (int i = 0; i < rows; i++)
        {
            int row = reverse ? rows - 1 - i : i;
            for (int column = 0; column < columns; column++)
            {
                if (document.Cells.Find(row, column) is not { HasValue: true } cell)
                {
                    continue;
                }

                var address = new ExcelCellAddress(row, column);
                text.Append(address).Append(' ').Append(cell.Type).Append(' ').Append(cell.Value).Append(' ')
                    .Append(cell.Formula?.ToText(document)).Append(' ').Append(cell.Formula?.ToDisplayText(document, address))
                    .Append(' ').Append(ExcelValueFormatter.FormatCell(cell, document)).Append('\n');
            }
        }

        // Lines in row order whichever way they were read.
        string[] lines = text.ToString().Split('\n', StringSplitOptions.RemoveEmptyEntries);
        Array.Sort(lines, StringComparer.Ordinal);
        return string.Join('\n', lines);
    }
}
