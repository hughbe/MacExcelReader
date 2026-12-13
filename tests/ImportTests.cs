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

    [Fact]
    public void ImportWks_RefusesAFileNotStartingWithBof()
    {
        // An INTEGER record first, then a BOF whose length is 32,768 or more.
        Assert.Throws<ExcelFormatException>(() => ExcelDocument.ImportWks([0x0D, 0, 7, 0, 0xFF, 0, 0, 0, 0, 1, 0]));
        Assert.Throws<ExcelFormatException>(() => ExcelDocument.ImportWks([0, 0, 0, 0x80, 6, 4]));
    }

    [Fact]
    public void ImportWks_ReportsTheRecordsExcelCannotRead()
    {
        // A cell in column 300, a formula with a WK1 string constant (06), which keeps the 5 Lotus saved with it, and a
        // name with a space.
        byte[] data =
        [
            0x00, 0x00, 0x02, 0x00, 0x06, 0x04,
            0x0D, 0x00, 0x07, 0x00, 0xFF, 0x2C, 0x01, 0x00, 0x00, 0x01, 0x00,
            0x10, 0x00, 0x14, 0x00, 0xFF, 0x00, 0x00, 0x00, 0x00, 0, 0, 0, 0, 0, 0, 0x14, 0x40, 0x05, 0x00, 0x06, 0x61, 0x62, 0x00, 0x03,
            0x0B, 0x00, 0x18, 0x00, (byte)'b', (byte)'a', (byte)'d', (byte)' ', (byte)'n', 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
            0x01, 0x00, 0x00, 0x00,
        ];
        var document = ExcelDocument.ImportWks(data, out var errors);

        Assert.Equal(
            [new ExcelImportError(2, null, null), new ExcelImportError(3, new ExcelCellAddress(0, 0), null), new ExcelImportError(4, null, "bad n")],
            errors);
        Assert.Equal(5, document.Cells["A1"].Value.Number);
        Assert.Null(document.Cells["A1"].Formula);
    }

    [Fact]
    public void ImportMultiplan_RefusesAFileWithNeitherMagicWord()
    {
        // Neither 11AB at offset 0 nor 13E8 at offset 4 (`M Bad Magic`), and a file too short for its header.
        Assert.Throws<ExcelFormatException>(() => ExcelDocument.ImportMultiplan(new byte[1100]));
        Assert.Throws<ExcelFormatException>(() => ExcelDocument.ImportMultiplan([0x11, 0xAB]));
    }

    [Fact]
    public void ImportMultiplan_ReportsTheFormulasExcelCannotTranslate()
    {
        // A refused token (A1), functions 40 and 49 (A2, A3), calls nested nine deep (A4), twenty parentheses (A7) and a
        // formula over 256 bytes once translated (A9); eight deep, nineteen parentheses and a 251-byte formula are read.
        var document = ExcelDocument.ImportMultiplan(File.ReadAllBytes(Path.Combine(InputDirectory, "Excel 1.00", "M Refused.mp")), out var errors);

        Assert.Equal(["A1", "A2", "A3", "A4", "A7", "A9"], errors.Select(error => error.Cell.ToString()));
        Assert.All(errors, error => Assert.Equal((0, null), (error.Line, error.Name)));
        Assert.Equal("0.00", document.GetNumberFormat(document.Cells["A1"].NumberFormat)?.ToText());
        Assert.Equal(8, document.Cells.RowCount);
    }

    [Theory]
    [InlineData("M Name A1.mp")]
    [InlineData("M Name Digit.mp")]
    [InlineData("M Name Reference.mp")]
    [InlineData("M Name Space.mp")]
    [InlineData("M Name Undefined Digit.mp")]
    public void ImportMultiplan_RefusesANameExcelWouldAskToRename(string file)
    {
        // Excel stops in its "Name-reference conflict" dialog, asking for another name, and Cancel fails the Open.
        Assert.Throws<ExcelFormatException>(() => ExcelDocument.ImportMultiplan(File.ReadAllBytes(Path.Combine(InputDirectory, "Excel 1.00", file))));
    }

    [Fact]
    public void ImportWks_PutsBackTheParenthesisExcelLeavesOut()
    {
        // Lotus's ((A1+B1)*(C1+D1))^2: Excel shows =($A$1+$B$1)*($C$1+$D$1)^2, which its tokens still work out as
        // 441 but which reads as 147 (`W Lost Parentheses`, docs/ExcelBugs.md). The importer keeps the parenthesis, and
        // every formula that needs none added as Excel has it.
        var excel = ExcelDocument.Read(File.ReadAllBytes(TestData.SampleFile("Excel 1.00/Imports/W Lost Parentheses.wks" + SavedSuffix)));
        Assert.Equal("=($A$1+$B$1)*($C$1+$D$1)^2", excel.Cells["E1"].Formula!.ToText(excel));

        var document = ImportSample("W Lost Parentheses.wks");
        Assert.Equal("=(($A$1+$B$1)*($C$1+$D$1))^2", document.Cells["E1"].Formula!.ToText(document));
        Assert.Equal(441, document.Cells["E1"].Value.Number);
        Assert.Equal(excel.Cells["E2"].Formula!.ToText(excel), document.Cells["E2"].Formula!.ToText(document));
    }

    private static ExcelDocument ImportSample(string name)
        => ExcelDocument.ImportWks(File.ReadAllBytes(Path.Combine(InputDirectory, "Excel 1.00", name)));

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
            ".wks" => ExcelDocument.ImportWks(data, options),
            ".mp" => ExcelDocument.ImportMultiplan(data, options),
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
        ["WKS Mapping 02.wks"] = new(2026, 12, 12, 21, 15, 32),
        ["WKS Mapping 03.wks"] = new(2026, 12, 12, 21, 15, 43),
    };

    // Cells where the import differs from Excel's: Excel bugs the importer does not copy, values Excel left over from
    // memory, and RAND.
    private static readonly HashSet<(string File, string Cell)> KnownDifferences =
    [
        // A formula naming a name that a later NN record defines: Excel's formula then points at another name
        // (docs/ExcelBugs.md).
        ("S Names.slk", "A2"),

        // RAND.
        ("WKS Mapping 03.wks", "B77"),

        // Left over from memory: the error code of a formula longer than its record, and the text of a label with no
        // prefix and no NUL (docs/Import.md).
        ("W Formula Overrun.wks", "B1"),
        ("W Label Prefixes.wks", "A7"),

        // Excel leaves out a parenthesis its tokens need; the importer puts it back (docs/ExcelBugs.md).
        ("W Lost Parentheses.wks", "E1"),

        // Left over from memory: the operand a Multiplan formula lacks, read from below the calculation's stack
        // (`=ABS()`, `=?+1`; docs/Import.md).
        ("M Calls.mp", "B3"),
        ("M Parentheses.mp", "B8"),
    ];

    private sealed class FixedClock(DateTime local) : TimeProvider
    {
        public override TimeZoneInfo LocalTimeZone => TimeZoneInfo.Utc;

        public override DateTimeOffset GetUtcNow() => new(DateTime.SpecifyKind(local, DateTimeKind.Utc));
    }
}
