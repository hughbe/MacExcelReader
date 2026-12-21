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
        foreach (string release in Releases.Keys)
        {
            string samples = TestData.SampleFile(Path.Combine(release, "Imports"));
            if (!Directory.Exists(samples))
            {
                continue;
            }

            foreach (string saved in Directory.GetFiles(samples, "*" + SavedSuffix).Order(StringComparer.Ordinal))
            {
                string name = Path.GetFileName(saved)[..^SavedSuffix.Length];
                if (InputFile(release, name) is not null)
                {
                    data.Add(Path.Combine(release, name));
                }
            }
        }

        return data;
    }

    // The release each folder of samples was imported by.
    private static readonly Dictionary<string, ExcelVersion> Releases = new()
    {
        ["Excel 1.00"] = ExcelVersion.Excel100,
        ["Excel 1.01"] = ExcelVersion.Excel101,
        ["Excel 1.03"] = ExcelVersion.Excel103,
        ["Excel 1.04"] = ExcelVersion.Excel104,
        ["Excel 1.5"] = ExcelVersion.Excel150,
    };

    // An input is kept with the release that first imported it: a later release's saves of the same file find it in
    // Excel 1.00's folder.
    private static string? InputFile(string release, string name)
    {
        foreach (string folder in (string[])[release, "Excel 1.00"])
        {
            string path = Path.Combine(InputDirectory, folder, name);
            if (File.Exists(path))
            {
                return path;
            }
        }

        return null;
    }

    [Theory]
    [InlineData(new byte[] { (byte)'I', (byte)'D', (byte)';' }, null, ExcelImportFormat.Sylk)]
    [InlineData(new byte[] { 0, 0, 2, 0, 4, 6 }, null, ExcelImportFormat.Wks)]
    [InlineData(new byte[] { 0x11, 0xAB }, "MPBN", ExcelImportFormat.Multiplan)]
    [InlineData(new byte[] { (byte)'I', (byte)'D' }, "MPBN", ExcelImportFormat.Multiplan)]
    [InlineData(new byte[] { (byte)'1' }, null, ExcelImportFormat.Text)]
    [InlineData(new byte[] { 9, 0, 4, 0 }, null, ExcelImportFormat.Text)]
    public void ImportFormatOf_PicksTheReaderAsOpenDoes(byte[] data, string? finderType, ExcelImportFormat expected)
    {
        Assert.Equal(expected, ExcelDocument.ImportFormatOf(data, finderType));
    }

    [Fact]
    public void Import_RefusesAnExcel2FileInExcel15()
    {
        // Excel 1.00 reads `Bad BIFF2` as text; Excel 1.5 refuses it with an alert and saves nothing.
        byte[] data = File.ReadAllBytes(InputFile("Excel 1.00", "Bad BIFF2.txt")!);
        Assert.Equal(ExcelImportFormat.Excel2, ExcelDocument.ImportFormatOf(data, version: ExcelVersion.Excel150));
        Assert.Throws<ExcelFormatException>(() => ExcelDocument.Import(data, options: new ExcelImportOptions { Version = ExcelVersion.Excel150 }));
        Assert.Equal(ExcelDocumentKind.Worksheet, ExcelDocument.Import(data).Kind);
    }

    [Fact]
    public void ImportWks_RefusesAPasswordInExcel15()
    {
        // Excel 1.00 reads `W Password` and skips the password record.
        byte[] data = File.ReadAllBytes(InputFile("Excel 1.00", "W Password.wks")!);
        Assert.Throws<ExcelFormatException>(() => ExcelDocument.Import(data, options: new ExcelImportOptions { Version = ExcelVersion.Excel150 }));
        ExcelDocument.Import(data);
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100)]
    [InlineData(ExcelVersion.Excel103)]
    [InlineData(ExcelVersion.Excel150)]
    public void ImportSylk_StopsAtANameExcelAsksToChange(ExcelVersion version)
    {
        // In the R1C1 style Excel 1.00 skips `1abc` and `a b` but stops at `A1`, a reference in the other style; later
        // releases stop at `1abc` (`S Bad Name 1.5`, `S NN 01`–`10`). The importer takes the dialog as Cancel.
        byte[] data = File.ReadAllBytes(InputFile("Excel 1.00", "S Bad Name 1.5.slk")!);
        Assert.Throws<ExcelFormatException>(() => ExcelDocument.Import(data, options: new ExcelImportOptions { Version = version }));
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
        string name = Path.GetFileName(input);
        var excel = ExcelDocument.Read(File.ReadAllBytes(TestData.SampleFile(Path.Combine(release, "Imports", name + SavedSuffix))));
        var options = new ExcelImportOptions
        {
            Version = Releases[release],
            TimeProvider = new FixedClock(Clocks.GetValueOrDefault((release, name), DefaultClock)),
        };
        byte[] data = File.ReadAllBytes(InputFile(release, name)!);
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
        if (KnownFileDifferences.Contains(input))
        {
            return;
        }

        if (!KnownNameDifferences.Contains(input))
        {
            Assert.Equal(Names(excel), Names(ours));
        }

        for (int row = 0; row < excel.Cells.RowCount; row++)
        {
            for (int column = 0; column < excel.Cells.ColumnCount; column++)
            {
                string cell = new ExcelCellAddress(row, column).ToString();
                if (KnownDifferences.Contains((name, cell)) || KnownDifferences.Contains((input, cell)))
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

    private static readonly Dictionary<(string Release, string File), DateTime> Clocks = new()
    {
        [("Excel 1.00", "CLOCK.WS.slk")] = new(2026, 12, 12, 21, 10, 54),
        [("Excel 1.00", "INVOICE TEMPLATE.slk")] = new(2026, 12, 12, 21, 12, 33),
        [("Excel 1.00", "WKS Mapping 02.wks")] = new(2026, 12, 12, 21, 15, 32),
        [("Excel 1.00", "WKS Mapping 03.wks")] = new(2026, 12, 12, 21, 15, 43),
        [("Excel 1.01", "CLOCK.WS.slk")] = new(2026, 12, 13, 10, 23, 24),
        [("Excel 1.01", "INVOICE TEMPLATE.slk")] = new(2026, 12, 13, 10, 24, 9),
        [("Excel 1.03", "CLOCK.WS.slk")] = new(2026, 12, 13, 10, 3, 43),
        [("Excel 1.03", "INVOICE TEMPLATE.slk")] = new(2026, 12, 13, 10, 4, 46),
        [("Excel 1.01", "WKS Mapping 02.wks")] = new(2026, 12, 13, 19, 45, 18),
        [("Excel 1.01", "WKS Mapping 03.wks")] = new(2026, 12, 13, 19, 45, 24),
        [("Excel 1.03", "WKS Mapping 02.wks")] = new(2026, 12, 13, 10, 17, 46),
        [("Excel 1.03", "WKS Mapping 03.wks")] = new(2026, 12, 13, 10, 17, 54),
        [("Excel 1.04", "CLOCK.WS.slk")] = new(2026, 12, 13, 10, 14, 41),
        [("Excel 1.04", "INVOICE TEMPLATE.slk")] = new(2026, 12, 13, 10, 16, 4),
        [("Excel 1.04", "WKS Mapping 02.wks")] = new(2026, 12, 13, 10, 38, 32),
        [("Excel 1.04", "WKS Mapping 03.wks")] = new(2026, 12, 13, 10, 38, 43),
        [("Excel 1.5", "CLOCK.WS.slk")] = new(2026, 12, 13, 9, 53, 26),
        [("Excel 1.5", "INVOICE TEMPLATE.slk")] = new(2026, 12, 13, 9, 53, 55),
        [("Excel 1.5", "WKS Mapping 02.wks")] = new(2026, 12, 13, 10, 22, 45),
        [("Excel 1.5", "WKS Mapping 03.wks")] = new(2026, 12, 13, 10, 22, 49),
    };

    // Imports whose names differ from Excel's: Excel 1.5 resolves a relative path in an external reference against the
    // folder the file was opened from, which the importer does not have (docs/Import.md).
    private static readonly HashSet<string> KnownNameDifferences =
        [Path.Combine("Excel 1.5", "CORRECT MACROS.slk"), Path.Combine("Excel 1.5", "S Ext Paths.slk")];

    // Imports whose names and cells differ from Excel's throughout: a formula Excel cannot compile deletes the undefined
    // names that earlier formulas call, which then point at freed memory (docs/ExcelBugs.md). The French 1.01 cannot
    // compile Text Arrays' array constants, so it loses LOGEST, TREND and GROWTH, and their calls and three text cells
    // hold bytes left over from memory, different on each run.
    private static readonly HashSet<string> KnownFileDifferences =
    [
        Path.Combine("Excel 1.01", "Text Arrays.txt"),
        Path.Combine("Excel 1.00", "Name Lost Syntax.txt"),
        Path.Combine("Excel 1.01", "Name Lost Syntax.txt"),
        Path.Combine("Excel 1.03", "Name Lost Syntax.txt"),
        Path.Combine("Excel 1.04", "Name Lost Syntax.txt"),
        Path.Combine("Excel 1.5", "Name Lost Syntax.txt"),
        Path.Combine("Excel 1.5", "Name Lost Bar.txt"),
        Path.Combine("Excel 1.00", "S Name Lost Syntax.slk"),
        Path.Combine("Excel 1.03", "S Name Lost Syntax.slk"),
        Path.Combine("Excel 1.04", "S Name Lost Syntax.slk"),
        Path.Combine("Excel 1.01", "Name Lost.txt"),
        Path.Combine("Excel 1.01", "Name Lost Reuse.txt"),
    ];

    // Cells where the import differs from Excel's: Excel bugs the importer does not copy, values Excel left over from
    // memory, and RAND.
    private static readonly HashSet<(string File, string Cell)> KnownDifferences =
    [
        // A formula naming a name that a later NN record defines: Excel's formula then points at another name
        // (docs/ExcelBugs.md).
        ("S Names.slk", "A2"),
        ("SN 1 Abc.slk", "A2"),
        ("SN 2 Rel.slk", "A2"),
        ("SN 3 1bad.slk", "A2"),
        ("SN 4 Fn.slk", "A2"),
        ("SN 5 Later.slk", "A2"),
        ("SN 6 Abc Bcd.slk", "A2"),
        ("SN 7 Rel 1bad Fn.slk", "A2"),
        ("SN 8 Zed.slk", "A2"),
        ("SN Min.slk", "A1"),

        // A parenthesis Excel 1.03's WKS reader adds round a CHOOSE index, which no other release adds: its bookkeeping
        // reads a byte left over from memory (docs/Import.md).
        (Path.Combine("Excel 1.03", "WKS Mapping 02.wks"), "B33"),

        // Excel 1.5 resolves '::a b:DATA' and the like against the folder the file was opened from (docs/Import.md).
        (Path.Combine("Excel 1.5", "S Ext Paths.slk"), "A1"),
        (Path.Combine("Excel 1.5", "S Ext Paths.slk"), "A2"),
        (Path.Combine("Excel 1.5", "S Ext Paths.slk"), "A6"),
        (Path.Combine("Excel 1.5", "S Ext Paths.slk"), "A7"),
        (Path.Combine("Excel 1.5", "T Ext Paths.txt"), "A1"),
        (Path.Combine("Excel 1.5", "T Ext Paths.txt"), "A2"),
        (Path.Combine("Excel 1.5", "T Ext Paths.txt"), "A6"),
        (Path.Combine("Excel 1.5", "T Ext Paths.txt"), "A7"),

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

    [Fact]
    public void ImportSylk_CountsTheDefinedNamesAsExcelDoes()
    {
        int counted = 0;
        foreach (string saved in Directory.GetFiles(TestData.SampleFile("Excel 1.00/Imports"), "*.slk" + SavedSuffix))
        {
            var excel = ExcelDocument.Load(saved);
            string input = Path.Combine(InputDirectory, "Excel 1.00", Path.GetFileName(saved)[..^SavedSuffix.Length]);
            if (excel.State.DefinedNameCount == 0 || !File.Exists(input))
            {
                continue;
            }

            var ours = TestData.RoundTrip(ExcelDocument.ImportSylk(File.ReadAllBytes(input), out _));
            Assert.True(excel.State.DefinedNameCount == ours.State.DefinedNameCount, $"{Path.GetFileName(saved)}: {excel.State.DefinedNameCount}, {ours.State.DefinedNameCount}");
            counted++;
        }

        Assert.True(counted > 50, $"{counted} files");
    }

    [Fact]
    public void NameTooLongToStore_IsNotAFormula()
    {
        // A name is stored after a length byte.
        string name = new('A', 256);
        var text = ExcelDocument.ImportText(System.Text.Encoding.ASCII.GetBytes($"={name}\t=Other!{name}\t={name[1..]}\r"));
        Assert.Equal(["Text", "Text", "Formula"], new[] { "A1", "B1", "C1" }.Select(c => text.Cells[c].Formula is null ? "Text" : "Formula"));
        text.ToArray();

        foreach (string record in new[] { $"C;Y1;X1;K0;E{name}", $"NN;N{name};ER1C1", $"NN;NTotal;E{name}" })
        {
            var sylk = ExcelDocument.ImportSylk(System.Text.Encoding.ASCII.GetBytes($"ID;PMP\r{record}\rE\r"), out var errors);
            Assert.Single(errors);
            sylk.ToArray();
        }

        Assert.Throws<ExcelFormulaSyntaxException>(() => new ExcelDefinedName("Total").SetDefinition("=" + name));
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100)]
    [InlineData(ExcelVersion.Excel103)]
    [InlineData(ExcelVersion.Excel150)]
    public void ImportSylk_SkipsAnEmptyName(ExcelVersion version)
    {
        var document = ExcelDocument.ImportSylk("ID;PMP\rO;L\rNN;N;ER1C1\rC;Y1;X1;K5\rE\r"u8, out var errors, new ExcelImportOptions { Version = version });
        Assert.Single(errors);
        Assert.Equal(5, document.Cells["A1"].Value.Number);
    }

    [Theory]
    [InlineData("'R1C1'!R1C1", "=R1C1!$A$1", "R1C1")]
    [InlineData("'C3 notes'!R2C2", "='C3 notes'!$B$2", "C3 notes")]
    [InlineData("'It''s R2'!R[-1]C+R1C1", "='It''s R2'!E4+$A$1", "It's R2")]
    [InlineData("\"it's \"&R1C1", "=\"it's \"&$A$1", null)]
    public void ImportSylk_LeavesQuotedDocumentNames(string formula, string expected, string? name)
    {
        var document = ExcelDocument.ImportSylk(System.Text.Encoding.ASCII.GetBytes($"ID;PMP\rC;Y5;X5;K0;E{formula}\rE\r"), out var errors);
        Assert.Empty(errors);
        Assert.Equal(expected, document.Cells["E5"].Formula!.ToText(document));
        Assert.Equal(name is null ? [] : [name], document.ExternalDocuments.Select(external => external.Name));
    }
}
