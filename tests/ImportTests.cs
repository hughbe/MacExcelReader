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

    [Fact]
    public void ImportSylk_RefusesAFileNotStartingWithId()
    {
        Assert.Throws<ExcelFormatException>(() => ExcelDocument.ImportSylk("C;Y1;X1;K1\rE\r"u8));
    }

    [Fact]
    public void ImportSylk_ReportsTheRecordsExcelCannotRead()
    {
        // A 256-character text is refused (`S Text Long`), and a file with no E record ends in an error with no cell.
        string text = "ID;PXL;N;E\rC;Y1;X1;K\"" + new string('y', 256) + "\"\rNN;N1bad;E1\rC;Y2;X1;K2\r";
        var document = ExcelDocument.ImportSylk(System.Text.Encoding.ASCII.GetBytes(text), out var errors);

        Assert.Equal(
            [new ExcelImportError(2, new ExcelCellAddress(0, 0), null), new ExcelImportError(3, null, "1bad"), new ExcelImportError(5, null, null)],
            errors);
        Assert.Equal(2, document.Cells.Find(1, 0)!.Value.Number);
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
            TimeProvider = new FixedClock(Clocks.GetValueOrDefault(Path.GetFileName(input), DefaultClock)),
        };
        byte[] data = File.ReadAllBytes(Path.Combine(InputDirectory, input));
        var imported = Path.GetExtension(input) switch
        {
            ".txt" => ExcelDocument.ImportText(data, options),
            ".slk" => ExcelDocument.ImportSylk(data, options),
            var other => throw new NotSupportedException(other),
        };

        // Saved and read back, as Excel's save was, so both tables are sized as a file holds them.
        var ours = ExcelDocument.Read(imported.ToArray());
        Assert.Equal(excel.Kind, ours.Kind);
        Assert.Equal(excel.Windows[0].DisplayFormulas, ours.Windows[0].DisplayFormulas);
        Assert.Equal((excel.Cells.RowCount, excel.Cells.ColumnCount), (ours.Cells.RowCount, ours.Cells.ColumnCount));
        Assert.Equal(Settings(excel), Settings(ours));
        Assert.Equal(Names(excel), Names(ours));
        for (int row = 0; row < excel.Cells.RowCount; row++)
        {
            for (int column = 0; column < excel.Cells.ColumnCount; column++)
            {
                if (KnownDifferences.Contains((Path.GetFileName(input), new ExcelCellAddress(row, column).ToString())))
                {
                    continue;
                }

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

        return $"{cell.Type} {ExcelValueFormatter.FormatCell(cell, document)} {cell.NumberFormat} {cell.Alignment} {cell.Formula?.ToText(document)}"
            + $" {(cell.Bold ? "B" : "")}{(cell.Italic ? "I" : "")}{(cell.LeftBorder ? "l" : "")}{(cell.RightBorder ? "r" : "")}"
            + $"{(cell.TopBorder ? "t" : "")}{(cell.BottomBorder ? "b" : "")} {(cell.IsLocked ? "locked" : "")} {(cell.IsHidden ? "hidden" : "")}";
    }

    // The document's settings an import gives: its window, standard font, column widths and protection. The workspace
    // settings (reference style, calculation, precision) are left out: the harness opens each file while its own
    // macro sheet is open, so Excel keeps its own (spec §6).
    private static string Settings(ExcelDocument document)
    {
        var state = document.State;
        var window = document.Windows[0];
        var widths = new System.Text.StringBuilder();
        for (int column = 0; column < ExcelCellGrid.MaxColumns; column++)
        {
            widths.Append(state.GetColumnWidth(column)).Append(',');
        }

        return $"gridlines {window.DisplayGridlines} headings {window.DisplayHeadings} font {state.StandardFont} {state.StandardFontSize}"
            + $" protected {state.IsProtected} widths {widths}";
    }

    // Each name with its definition, macro kind and a command's shortcut key (a function macro's key byte is left over
    // from memory, 6a.08).
    private static string Names(ExcelDocument document) => string.Join("\n", document.Names
        .Select(name => $"{name.Name} {name.GetDefinitionText(document)} {name.MacroKind} {(name.MacroKind == ExcelMacroKind.Command ? name.ShortcutKey : null)}")
        .Order(StringComparer.Ordinal));

    // The day the text imports take a date without a year in, and the times Excel imported the files with NOW in them.
    private static readonly DateTime DefaultClock = new(1986, 6, 1, 12, 0, 0);

    private static readonly Dictionary<string, DateTime> Clocks = new()
    {
        ["CLOCK.WS.slk"] = new(2026, 12, 12, 21, 10, 54),
        ["INVOICE TEMPLATE.slk"] = new(2026, 12, 12, 21, 12, 33),
    };

    // Cells whose import is not yet understood (docs/Import.md, "Open questions").
    private static readonly HashSet<(string File, string Cell)> KnownDifferences =
    [
        // Excel compiles R[-20]:R[+16363] as two whole rows and a range operator (1:1:16384:16384), where its absolute
        // R1:R16384 is one area.
        ("Formulas 1.5 Sheet 1.slk", "B21"),
        ("Recompiled.slk", "B21"),

        // Excel's own export wrote Other!A1 and !A1+1 in A1 style, which it compiles in R1C1 style.
        ("Links.slk", "D1"),
        ("Links.slk", "D2"),

        // A formula naming a name that a later NN record defines: Excel's formula then points at another name
        // (docs/ExcelBugs.md).
        ("S Names.slk", "A2"),
    ];

    private sealed class FixedClock(DateTime local) : TimeProvider
    {
        public override TimeZoneInfo LocalTimeZone => TimeZoneInfo.Utc;

        public override DateTimeOffset GetUtcNow() => new(DateTime.SpecifyKind(local, DateTimeKind.Utc));
    }
}
