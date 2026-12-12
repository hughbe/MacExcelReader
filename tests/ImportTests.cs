namespace MacExcelReader.Tests;

/// <summary>
/// Checks the importers against the files Excel's Open read and saved in its own format (docs/Import.md): each input
/// in <c>Data/Imports/&lt;release&gt;</c> against Excel's save in <c>Samples/&lt;release&gt;/Imports</c>.
/// </summary>
public class ImportTests
{
    private static readonly string InputDirectory = Path.Combine(AppContext.BaseDirectory, "Data", "Imports");

    private const string SavedSuffix = " saved";

    public static TheoryData<string> Imports()
    {
        var data = new TheoryData<string>();
        foreach (string release in Directory.GetDirectories(InputDirectory).Order(StringComparer.Ordinal))
        {
            foreach (string input in Directory.GetFiles(release).Order(StringComparer.Ordinal))
            {
                if (File.Exists(TestData.SampleFile(Path.Combine(Path.GetFileName(release), "Imports", Path.GetFileName(input) + SavedSuffix))))
                {
                    data.Add(Path.Combine(Path.GetFileName(release), Path.GetFileName(input)));
                }
            }
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(Imports))]
    public void ImportMatchesExcel(string input)
    {
        string release = Path.GetDirectoryName(input)!;
        var excel = ExcelDocument.Read(File.ReadAllBytes(TestData.SampleFile(Path.Combine(release, "Imports", Path.GetFileName(input) + SavedSuffix))));
        var options = new ExcelImportOptions
        {
            Version = release == "Excel 1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100,
            TimeProvider = new FixedClock(),
        };
        byte[] data = File.ReadAllBytes(Path.Combine(InputDirectory, input));
        var imported = Path.GetExtension(input) switch
        {
            ".txt" => ExcelDocument.ImportText(data, options),
            var other => throw new NotSupportedException(other),
        };

        // Saved and read back, as Excel's save was, so both tables are sized as a file holds them.
        var ours = ExcelDocument.Read(imported.ToArray());
        Assert.Equal(excel.Kind, ours.Kind);
        Assert.Equal(excel.Windows[0].DisplayFormulas, ours.Windows[0].DisplayFormulas);
        Assert.Equal((excel.Cells.RowCount, excel.Cells.ColumnCount), (ours.Cells.RowCount, ours.Cells.ColumnCount));
        for (int row = 0; row < excel.Cells.RowCount; row++)
        {
            for (int column = 0; column < excel.Cells.ColumnCount; column++)
            {
                Assert.True(Describe(excel, row, column) == Describe(ours, row, column),
                    $"{new ExcelCellAddress(row, column)}: Excel {Describe(excel, row, column)}, ours {Describe(ours, row, column)}");
            }
        }
    }

    // A cell as Excel shows it: its type, value, number format, alignment and formula.
    private static string Describe(ExcelDocument document, int row, int column)
    {
        var cell = document.Cells.Find(row, column);
        if (cell is null || (cell.Type == ExcelCellType.Empty && cell.NumberFormat == 0))
        {
            return "";
        }

        return $"{cell.Type} {ExcelValueFormatter.FormatCell(cell, document)} {cell.NumberFormat} {cell.Alignment} {cell.Formula?.ToText(document)}";
    }

    private sealed class FixedClock : TimeProvider
    {
        public override DateTimeOffset GetUtcNow() => new(1986, 6, 1, 12, 0, 0, TimeSpan.Zero);
    }
}
