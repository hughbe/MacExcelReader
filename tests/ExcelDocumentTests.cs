namespace MacExcelReader.Tests;

public class ExcelDocumentTests
{
    public static TheoryData<string> Samples => TestData.AllSheets();

    public static TheoryData<string> Charts => TestData.AllCharts();

    private static string SamplePath(string name) => name.Contains('/') ? TestData.SampleFile(name) : TestData.SamplePath(name);

    [Theory]
    [MemberData(nameof(Charts))]
    public void Read_Chart_RoundTripsByteForByte(string name)
    {
        var original = File.ReadAllBytes(SamplePath(name));
        Assert.Equal(original, MacExcelReader.Charts.ChartDocument.Read(original).ToArray());
    }

    [Theory]
    [MemberData(nameof(Samples))]
    public void Read_Sample_RoundTripsByteForByte(string name)
    {
        var original = File.ReadAllBytes(SamplePath(name));
        var document = ExcelDocument.Read(original);

        var written = document.ToArray();

        Assert.Equal(original, written);
    }

    private static List<string> CellTexts(ExcelDocument document)
    {
        var texts = new List<string>();
        foreach (var entry in document.Cells.NonEmptyCells)
        {
            var cell = entry.GetCell();
            texts.Add($"{entry.Address} {cell.Type} {cell.Formula?.ToText(document)} {cell.Value}");
        }

        return texts;
    }

    [Theory]
    [MemberData(nameof(Samples))]
    public void EverySample_HasPackedCellData(string name)
    {
        // Excel's Save writes each cell's record straight after the one before (spec §9).
        var document = ExcelDocument.Read(File.ReadAllBytes(TestData.SampleFile(name)));
        Assert.True(document.IsCellDataPacked);
        Assert.Equal(0, document.UnusedCellDataLength);
    }

    [Fact]
    public void Save_PacksCellDataWithBytesNoRecordCovers()
    {
        // Excel 1.00's save of Calc Types 04 as the harness's disk handling left it before December 11: one sector of
        // zeros, which wiped the cell table's entries for A17:B24 and left their 625 bytes of records behind
        // (docs/Testing.md). Excel cannot open it; the library reads the other cells and saves a file Excel opens.
        var original = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Calc Types 04 Lost Sector"));
        var document = ExcelDocument.Read(original);
        Assert.False(document.IsCellDataPacked);
        Assert.Equal(625, document.UnusedCellDataLength);

        var written = document.ToArray();
        var reread = ExcelDocument.Read(written);
        Assert.True(reread.IsCellDataPacked);
        Assert.Equal(0, reread.UnusedCellDataLength);
        Assert.Equal(original.Length - 625, written.Length);
        Assert.Equal(CellTexts(document), CellTexts(reread));
        Assert.Equal(written, reread.ToArray());
    }

    [Fact]
    public void IsCellDataPacked_IsTrueForANewDocument()
    {
        var document = ExcelDocument.CreateWorksheet();
        document.Cells["A1"].SetText("x");
        Assert.True(document.IsCellDataPacked);
        Assert.Equal(0, document.UnusedCellDataLength);
    }

    [Theory]
    [MemberData(nameof(Samples))]
    public void Read_Sample_DecompilesEveryFormula(string name)
    {
        var document = ExcelDocument.Load(SamplePath(name));
        foreach (var entry in document.Cells.NonEmptyCells)
        {
            var cell = entry.GetCell();
            if (cell.Formula is { } formula)
            {
                var text = formula.ToText(document);
                Assert.True(text.StartsWith('=') || text.StartsWith("{=", StringComparison.Ordinal), text);
                Assert.DoesNotContain("FUNCTION", text);
                Assert.DoesNotContain("{array", text);
            }
        }

        foreach (var definedName in document.Names)
        {
            _ = definedName.GetDefinitionText(document);
        }
    }

    [Fact]
    public void Read_Worksheet1_IsEmptyWorksheet()
    {
        var document = ExcelDocument.Load(SamplePath("Worksheet1.xls"));

        Assert.Equal(ExcelDocumentKind.Worksheet, document.Kind);
        Assert.Equal(0xAB27, document.Signature);
        Assert.Equal(208, document.FunctionCount);
        Assert.Equal(0, document.Cells.RowCount);
        Assert.Equal(["Criteria", "Database", "Print_Area", "Print_Titles", "Recorder"], document.Names.Select(n => n.Name));
        Assert.Equal(100, document.State.MaxIterations);
        Assert.Equal(0.001, document.State.MaxChange);
        Assert.Equal(75, document.State.GetColumnWidth(0));
        var window = Assert.Single(document.Windows);
        Assert.Equal(3, window.ActiveColumn);
        Assert.Equal(4, window.ActiveRow);
        Assert.Equal(ExcelRange.Parse("D5"), Assert.Single(window.Selection));
    }

    [Fact]
    public void Read_Expenses_ReadsValuesAndFormats()
    {
        var document = ExcelDocument.Load(SamplePath("Expenses.xls"));

        Assert.Equal(257, document.Cells.RowCount);
        Assert.Equal(5, document.Cells.ColumnCount);
        Assert.Equal("Date", document.Cells[9, 0].TextValue);
        Assert.Equal("Expense ", document.Cells[9, 1].TextValue);
        var date = document.Cells[10, 0];
        Assert.Equal(ExcelCellType.Integer, date.Type);
        Assert.Equal(10, date.NumberFormat);
        Assert.Equal(110, document.State.GetColumnWidth(3));
        Assert.Equal("$A$10:$D$256", document.Names.Single(n => n.Name == "Database").GetDefinitionText(document));
    }

    [Fact]
    public void Read_Replace_DecompilesMacroFormulas()
    {
        var document = ExcelDocument.Load(SamplePath("REPLACE.xlm"));

        Assert.Equal(ExcelDocumentKind.MacroSheet, document.Kind);
        Assert.StartsWith("This macro sheet contains", document.Cells[0, 1].TextValue);
        Assert.Equal("=ROW(ACTIVE.CELL())", document.Cells[27, 1].Formula!.ToText(document));

        var replace = document.Names.Single(n => n.Name == "REPLACE");
        Assert.Equal(ExcelMacroKind.Command, replace.MacroKind);
        Assert.Equal('r', replace.ShortcutKey);
        Assert.Equal("$B$19", replace.GetDefinitionText(document));
    }

    [Fact]
    public void Read_DbForm_HasExternalDocumentTableAndProtection()
    {
        var document = ExcelDocument.Load(SamplePath("DB.FORM.xlm"));

        Assert.True(document.HasExternalDocumentTable);
        Assert.Single(document.ExternalDocuments);
        Assert.Equal(["DATABASE", "FORM"], document.ExternalDocuments[0].Names);
        Assert.True(document.State.IsProtected);
    }

    [Fact]
    public void ToArray_KeepsABlankMarginRowAndColumn()
    {
        // Excel 1.03 hangs on a one-row table and ignores values in the table's last row and column, so the
        // writer always leaves them blank. Writing again does not grow the table further.
        var document = ExcelDocument.CreateMacroSheet();
        document.Cells[0, 0].SetText("A1");
        document.Cells[0, 5].SetText("F1");

        var reread = ExcelDocument.Read(document.ToArray());
        Assert.Equal(2, reread.Cells.RowCount);
        Assert.Equal(7, reread.Cells.ColumnCount);
        Assert.Equal("F1", reread.Cells[0, 5].TextValue);

        var again = ExcelDocument.Read(reread.ToArray());
        Assert.Equal(2, again.Cells.RowCount);
        Assert.Equal(7, again.Cells.ColumnCount);
    }

    [Fact]
    public void CreateWorksheet_WriteAndRead_PreservesCells()
    {
        var document = ExcelDocument.CreateWorksheet();
        document.Cells[0, 0].SetText("Hello");
        document.Cells[1, 0].SetValue(42);
        document.Cells[2, 0].SetValue(3.25);
        document.Cells[2, 0].Bold = true;
        document.Cells[2, 0].NumberFormat = 2;

        // =A2*2
        var formula = new ExcelFormula([0x44, 0x80 | 0x40, 0x01, 0x00, 0x1E, 0x00, 0x02, 0x05]);
        formula.SetResult(84);
        document.Cells[3, 1].SetFormula(formula);

        var bytes = document.ToArray();
        var reread = ExcelDocument.Read(bytes);

        // Four rows and two columns in use, plus Excel's blank margin row and column.
        Assert.Equal(5, reread.Cells.RowCount);
        Assert.Equal(3, reread.Cells.ColumnCount);
        Assert.Equal("Hello", reread.Cells[0, 0].TextValue);
        Assert.Equal(42, reread.Cells[1, 0].IntegerValue);
        Assert.Equal(3.25, reread.Cells[2, 0].NumberValue);
        Assert.True(reread.Cells[2, 0].Bold);
        Assert.Equal(2, reread.Cells[2, 0].NumberFormat);
        Assert.Equal("=A2*2", reread.Cells[3, 1].Formula!.ToText(reread));
        Assert.Equal(84.0, reread.Cells[3, 1].Value);
        Assert.Equal(bytes, reread.ToArray());
    }

    [Fact]
    public void CreateWorksheet_MatchesSizeOfExcelEmptySheet()
    {
        var created = ExcelDocument.CreateWorksheet().ToArray();
        var excel = ExcelDocument.Read(File.ReadAllBytes(SamplePath("Worksheet1.xls")));
        excel.CodeSegment1 = default;
        excel.CodeSegment2 = default;
        excel.Windows[0].ActiveColumn = 0;
        excel.Windows[0].ActiveRow = 0;
        excel.Windows[0].Selection[0] = new ExcelRange(0, 0, 0, 0);

        // Only the stale pointers in the state block differ.
        var expected = excel.ToArray();
        Assert.Equal(expected.Length, created.Length);
    }

    [Fact]
    public void Password_Hash_EmptyIsZero()
    {
        Assert.Equal(0, ExcelPassword.Hash(string.Empty));
        Assert.NotEqual(0, ExcelPassword.Hash("secret"));
    }

    [Fact]
    public void MacRoman_RoundTripsAllBytes()
    {
        var bytes = Enumerable.Range(0, 256).Select(i => (byte)i).ToArray();
        Assert.Equal(bytes, MacRoman.GetBytes(MacRoman.GetString(bytes)));
    }

    [Theory]
    [InlineData(0, "A")]
    [InlineData(25, "Z")]
    [InlineData(26, "AA")]
    [InlineData(255, "IV")]
    public void ColumnName_Formats(int column, string expected)
    {
        Assert.Equal(expected, ExcelCellAddress.ColumnName(column));
    }

    [Fact]
    public void Functions_TableMatchesExcel()
    {
        Assert.Equal(208, ExcelFunctions.Count);
        Assert.Equal("IF", ExcelFunctions.Get(1)!.Name);
        Assert.Equal("ACTIVE.CELL", ExcelFunctions.Get(169)!.Name);
        Assert.True(ExcelFunctions.TryFindNumber("sum", out int sum));
        Assert.Equal(4, sum);
    }

    [Theory]
    [MemberData(nameof(Samples))]
    public void EverySample_HasItsNamesInExcelsOrder(string name)
    {
        // Excel keeps the names sorted, ignoring case and accents (spec §11); only the experiment that wrote them out
        // of order has names elsewhere.
        var document = ExcelDocument.Read(File.ReadAllBytes(TestData.SampleFile(name)));
        var before = document.Names.ToList();
        bool unsorted = name.EndsWith("Names Unsorted", StringComparison.Ordinal);
        Assert.Equal(!unsorted, document.NamesAreSorted);
        document.SortNames();
        Assert.True(document.NamesAreSorted);
        if (unsorted)
        {
            Assert.NotEqual(before, document.Names);
        }
        else
        {
            Assert.Equal(before, document.Names);
        }
    }

    private static (int Rows, int Columns) SavedTable(ExcelDocument document)
    {
        var saved = ExcelDocument.Read(document.ToArray());
        return (saved.Cells.RowCount, saved.Cells.ColumnCount);
    }

    [Theory]
    [InlineData("=D20", 21, 5)]
    [InlineData("=SUM(C3:E9)", 10, 6)]
    [InlineData("=SUM(B2:B16384)", 2, 3)]
    [InlineData("=SUM(B2:IV2)", 3, 2)]
    [InlineData("=Other!K99", 2, 2)]
    public void Save_GrowsAWorksheetsTableToCoverItsFormulasReferences(string text, int rows, int columns)
    {
        // Spec §6.1: a worksheet's table covers every cell its formulas refer to, plus the blank margin, except an
        // area reaching the last row (for rows) or column (for columns) and other documents' cells.
        var document = ExcelDocument.CreateWorksheet();
        document.ExternalDocuments.Add(new ExcelExternalDocument("Other"));
        document.Cells[0, 0].SetFormula(ExcelFormula.Parse(text, document));
        Assert.Equal((rows, columns), SavedTable(document));
    }

    [Theory]
    [InlineData("C7", "E10", "E10", 11, 6)]
    [InlineData("A1", "A2", "A1", 16385, 2)]
    [InlineData("A1", "B1", "A1", 2, 257)]
    [InlineData("C7", "E10", "A1", 2, 2)]
    public void Save_FollowsARelativeNameFromTheCellThatUsesIt(string definition, string definedAt, string usedAt, int rows, int columns)
    {
        // A relative name refers to cells from the cell that uses it, wrapping round the sheet (spec §11): C7 defined
        // with E10 active is three rows up and two columns left, so from E10 the table covers E10 (11 x 6); A1
        // defined from A2 is one row up, which from A1 is A16384. From A1 the first name is IU16382, which would need a
        // table reaching the last row and column; Excel refuses that formula, and the library keeps the table small.
        var document = ExcelDocument.CreateWorksheet();
        var name = new ExcelDefinedName("Near");
        name.SetDefinition("=" + definition, ExcelCellAddress.Parse(definedAt), document);
        document.Names.Add(name);
        var at = ExcelCellAddress.Parse(usedAt);
        document.Cells[at.Row, at.Column].SetFormula(ExcelFormula.Parse("=Near", document));
        Assert.Equal((rows, columns), SavedTable(document));
    }

    [Fact]
    public void GetReferencedExtent_CountsTheCellsFormulasReferTo()
    {
        var document = ExcelDocument.CreateWorksheet();
        document.Cells[0, 0].SetFormula(ExcelFormula.Parse("=D20+SUM(B2:B16384)", document));
        Assert.Equal((20, 4), document.GetReferencedExtent());
    }

    [Fact]
    public void TryGetRawData_GivesAnUnchangedFormulasRecord()
    {
        var document = ExcelDocument.CreateWorksheet();
        var formula = ExcelFormula.Parse("=A1+1", document);
        document.Cells[2, 3].SetFormula(formula);
        var read = ExcelDocument.Read(document.ToArray());
        Assert.True(read.Cells.TryGetRawData(2, 3, out var record));
        Assert.Equal(Convert.ToHexString(formula.Expression), Convert.ToHexString(record.Slice(15, record[14])));
        Assert.False(read.Cells.TryGetRawData(0, 0, out _));
    }

    [Fact]
    public void Save_LeavesAMacroSheetsTableAtItsCells()
    {
        var document = ExcelDocument.CreateMacroSheet();
        document.Cells[0, 0].SetFormula(ExcelFormula.Parse("=D20", document));
        Assert.Equal((2, 2), SavedTable(document));
    }

    [Fact]
    public void SettingADefinition_RemovesItsArrayConstants()
    {
        // The reader takes one block of data after the names for each array constant, so a block left behind shifted
        // every cell of the saved file.
        var document = TestData.Load("MATRIX");
        var name = document.Names.First(n => n.ArrayConstants.Count > 0);
        var before = CellTexts(document);
        name.Definition = TestData.Reference(0, 0);
        Assert.Empty(name.ArrayConstants);

        var saved = TestData.RoundTrip(document);
        Assert.Equal(before.Count, saved.Cells.CountNonEmpty());
        Assert.Equal(document.Cells.NonEmptyCells.Select(c => c.Value), saved.Cells.NonEmptyCells.Select(c => c.Value));
    }

    [Fact]
    public void SetDefinition_TakesAParsedExpressionWithItsArrayConstants()
    {
        var document = ExcelDocument.CreateWorksheet();
        var source = new ExcelDefinedName("Source");
        source.SetDefinition("={1,\"two\";TRUE,4}", document);
        var copy = new ExcelDefinedName("Copy");
        copy.SetDefinition(source.Definition, source.ArrayConstants);
        document.Names.Add(copy);
        document.Cells["B3"].SetNumber(7);

        var saved = TestData.RoundTrip(document);
        Assert.Equal("{1,\"two\";TRUE,4}", saved.Names[0].GetDefinitionText(saved));
        Assert.Equal(7, saved.Cells["B3"].NumberValue);

        Assert.Throws<ArgumentException>(() => copy.SetDefinition(source.Definition, []));
        Assert.Throws<ArgumentException>(() => copy.SetDefinition(source.Definition, [source.ArrayConstants[0][..^1]]));

        // Without its data the array constant cannot be saved.
        document.Names.Add(new ExcelDefinedName("Bare", source.Definition.Span));
        Assert.Throws<InvalidOperationException>(document.ToArray);
    }

    [Fact]
    public void SortingNames_KeepsTheirArrayConstants()
    {
        var document = ExcelDocument.CreateWorksheet();
        foreach (var (name, text) in new[] { ("Zeta", "={1,2}"), ("Alpha", "=Zeta"), ("Mid", "={3,4}") })
        {
            var added = new ExcelDefinedName(name);
            document.Names.Add(added);
            added.SetDefinition(text, document);
        }

        document.Cells["A1"].SetFormula(ExcelFormula.Parse("=SUM(Zeta)", document));
        var saved = TestData.RoundTrip(document);
        Assert.Equal(["Alpha=Zeta", "Mid={3,4}", "Zeta={1,2}"], saved.Names.Where(n => !n.Definition.IsEmpty).Select(n => n.Name + "=" + n.GetDefinitionText(saved)));
        Assert.Equal("=SUM(Zeta)", saved.Cells["A1"].Formula!.ToText(saved));
    }

    [Fact]
    public void Save_SortsTheNamesUsedFromEachDocument()
    {
        // Excel finds a name used from another document by the list's order, so one out of place gives #NAME? (spec §10).
        var document = ExcelDocument.ImportText("=Other!Zeta\t=Other!Alpha\t=Third!B+Other!Mid\t=Third!A\r"u8.ToArray());
        var name = new ExcelDefinedName("Link");
        document.Names.Add(name);
        name.SetDefinition("=Other!Zeta", document);
        document.SetArrayFormula(ExcelRange.Parse("A3:B3"), "=Other!Zeta*{1,2}");

        var saved = TestData.RoundTrip(document);
        Assert.Equal(["Alpha", "Mid", "Zeta"], saved.ExternalDocuments.Single(d => d.Name == "Other").Names);
        Assert.Equal(["A", "B"], saved.ExternalDocuments.Single(d => d.Name == "Third").Names);
        Assert.Equal(["=Other!Zeta", "=Other!Alpha", "=Third!B+Other!Mid", "=Third!A"], new[] { "A1", "B1", "C1", "D1" }.Select(c => saved.Cells[c].Formula!.ToText(saved)));
        Assert.Equal("Other!Zeta", saved.FindName("Link")!.GetDefinitionText(saved));
        Assert.Contains("Other!Zeta*{1,2}", saved.Cells["A3"].Formula!.ToText(saved));
    }

    [Fact]
    public void Save_CountsTheDefinedNames()
    {
        // Excel counts the names with a definition at 0x022 and carries the count through Open and Save (spec §6).
        var document = ExcelDocument.CreateWorksheet();
        document.Names.Add(new ExcelDefinedName("Undefined"));
        var name = new ExcelDefinedName("Defined");
        name.SetDefinition("=$A$1", document);
        document.Names.Add(name);
        Assert.Equal(1, TestData.RoundTrip(document).State.DefinedNameCount);
    }

    [Fact]
    public void Save_MakesNoCellsForBlankPositions()
    {
        var document = ExcelDocument.CreateWorksheet();
        document.Cells["A1"].SetNumber(1);
        document.Cells["AX4000"].SetNumber(2);
        document.ToArray();
        long allocated = TestData.LeastAllocated(() => document.ToArray());
        document.Cells["A1"].SetNumber(3);

        // The file is 4000 rows of 50 six-byte entries, 1.2 MB; making a cell for each position took 14 MB.
        Assert.True(allocated < 5_000_000, $"{allocated} bytes");
        Assert.Equal(2, TestData.RoundTrip(document).Cells["AX4000"].NumberValue);
    }

    [Fact]
    public void SetTable_RefusesAnInputOutsideTheSheet()
    {
        var document = ExcelDocument.CreateWorksheet();
        Assert.Throws<ArgumentException>(() => document.SetTable(ExcelRange.Parse("B2:C3"), new ExcelCellAddress(20000, 5), null));
        Assert.Throws<ArgumentException>(() => document.SetTable(ExcelRange.Parse("B2:C3"), null, new ExcelCellAddress(0, 256)));
    }
}
