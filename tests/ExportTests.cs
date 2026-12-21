using System.Buffers.Binary;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

using static MacExcelReader.Tests.TestData;

namespace MacExcelReader.Tests;

public class ExportTests
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Theory]
    [MemberData(nameof(AllSheets), MemberType = typeof(TestData))]
    public void Xlsx_EveryValueReadsBack(string sample)
    {
        var document = ExcelDocument.Load(SampleFile(sample));
        using var stream = new MemoryStream();
        document.ExportXlsx(stream, out var issues);
        using var zip = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read);

        // Every part is well-formed XML.
        foreach (var entry in zip.Entries)
        {
            using var part = entry.Open();
            _ = XDocument.Load(part, LoadOptions.PreserveWhitespace);
        }

        var strings = new List<string>();
        if (zip.GetEntry("xl/sharedStrings.xml") is { } shared)
        {
            using var part = shared.Open();
            foreach (var si in XDocument.Load(part, LoadOptions.PreserveWhitespace).Descendants(Main + "si"))
            {
                strings.Add(string.Concat(si.Descendants(Main + "t").Select(t => t.Value)));
            }
        }

        string sheetPart = document.Kind == ExcelDocumentKind.MacroSheet ? "xl/macrosheets/sheet1.xml" : "xl/worksheets/sheet1.xml";
        using var sheetStream = zip.GetEntry(sheetPart)!.Open();
        var cells = XDocument.Load(sheetStream, LoadOptions.PreserveWhitespace).Descendants(Main + "c").ToDictionary(c => (string)c.Attribute("r")!);
        foreach (var cell in document.Cells.NonEmptyCells)
        {
            string reference = A1(cell.Row, cell.Column);
            Assert.True(cells.TryGetValue(reference, out var element), $"{sample} {reference} is missing");
            Assert.Equal(Describe(Exported(cell.Value)), Describe(ReadXlsxValue(element, strings)));
        }

        // The cells the export reports are ones it wrote as values.
        Assert.All(issues, issue => Assert.True(issue.Cell is null || cells.ContainsKey(A1(issue.Cell.Value.Row, issue.Cell.Value.Column))));
    }

    [Theory]
    [MemberData(nameof(AllSheets), MemberType = typeof(TestData))]
    public void Xls_EveryValueReadsBack(string sample)
    {
        var document = ExcelDocument.Load(SampleFile(sample));
        using var stream = new MemoryStream();
        document.ExportXls(stream);
        var workbook = Biff8File.Read(stream.ToArray());

        Assert.Equal(document.Kind == ExcelDocumentKind.MacroSheet, workbook.IsMacroSheet);
        foreach (var cell in document.Cells.NonEmptyCells)
        {
            // `Wide.txt` has cells past column IV, the last .xls has.
            bool written = workbook.Cells.TryGetValue((cell.Row, cell.Column), out var value);
            Assert.True(written == cell.Column < 256, $"{sample} {A1(cell.Row, cell.Column)}");
            if (!written)
            {
                continue;
            }

            Assert.Equal(Describe(Exported(cell.Value)), Describe(value));
        }
    }

    [Theory]
    [MemberData(nameof(AllSheets), MemberType = typeof(TestData))]
    public void Xls_FormulaTokensAreWellFormed(string sample)
    {
        // Each formula's tokens fill its token array exactly, and each IF or CHOOSE jump lands on a token boundary,
        // the skips after the call they belong to.
        var document = ExcelDocument.Load(SampleFile(sample));
        using var stream = new MemoryStream();
        document.ExportXls(stream);
        foreach (var tokens in Biff8File.Read(stream.ToArray()).Formulas)
        {
            Biff8File.CheckTokens(tokens);
        }
    }

    [Theory]
    [InlineData("=IF(A2>1,\"big\",\"small\")", "IF(A2>1,\"big\",\"small\")")]
    [InlineData("=CHOOSE(2,A1,B1:C1,3)", "CHOOSE(2,A1,B1:C1,3)")]
    [InlineData("=SUM($A$1:A3)*-B2%", "SUM($A$1:A3)*-B2%")]
    [InlineData("=SUM(A1:A3,(B1,C1))", "SUM(A1:A3,(B1,C1))")]
    [InlineData("=A:A", "A:A")]
    [InlineData("=1:1", "1:1")]
    [InlineData("=SUM($A$1:$IV$16384)", "SUM($1:$1048576)")]
    [InlineData("={1,2;\"a\",TRUE}", "{1,2;\"a\",TRUE}")]
    [InlineData("=\"say \"\"hi\"\"\"", "\"say \"\"hi\"\"\"")]
    [InlineData("=#DIV/0!", "#DIV/0!")]
    public void Xlsx_WritesFormulaText(string formula, string expected)
    {
        var document = ExcelDocument.CreateWorksheet();
        document.Cells["B5"].SetFormula(ExcelFormula.Parse(formula, document));
        Assert.Equal(expected, XlsxFormula(document, "B5"));
    }

    [Fact]
    public void Xlsx_CallToAnUndefinedNameIsAnUnknownFunction()
    {
        // Excel 1.00 has no CHAR, so the sample's ="a"&CHAR(9)&"b" calls a function macro named CHAR that is not
        // defined. Later Excel would read CHAR(9) as its own CHAR; Excel 1.5's copy of the sample has the function.
        Assert.Equal("\"a\"&_xludf.CHAR(9)&\"b\"", XlsxFormula(ExcelDocument.Load(SampleFile("Excel 1.00/Clipboard/Clip Source saved")), "A5"));
        Assert.Equal("\"a\"&CHAR(9)&\"b\"", XlsxFormula(ExcelDocument.Load(SampleFile("Excel 1.5/Clipboard/Clip Source saved")), "A5"));
    }

    [Fact]
    public void Xlsx_MacroSheetKeepsActiveSheetReferences()
    {
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        macros.Cells["A1"].SetFormula(ExcelFormula.Parse("=SELECT(!B2)", macros));
        Assert.Equal("SELECT(!B2)", XlsxFormula(macros, "A1"));
    }

    [Fact]
    public void Xls_MacroSheetKeepsActiveSheetReferences()
    {
        // =!B2 refers to the active sheet through a same-sheet supporting link ([MS-XLS] 2.4.271): a tRef3d whose
        // EXTERNSHEET entry has sheet -2.
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        macros.Cells["A1"].SetFormula(ExcelFormula.Parse("=SELECT(!B2)", macros));
        using var stream = new MemoryStream();
        Assert.True(macros.ExportXls(stream, out var issues));
        Assert.Empty(issues);
        var workbook = Biff8File.Read(stream.ToArray());
        var tokens = Assert.Single(workbook.Formulas);
        int at = Array.FindIndex(tokens, token => token is 0x3A or 0x5A or 0x7A);   // tRef3d, in any class
        Assert.True(at >= 0);
        int ixti = BinaryPrimitives.ReadUInt16LittleEndian(tokens.AsSpan(at + 1));
        Assert.Equal((-2, -2), workbook.ExternSheets[ixti].Sheets);
        Assert.True(workbook.SupBooks[workbook.ExternSheets[ixti].SupBook].IsSameSheet);
    }

    [Fact]
    public void Xls_MarksATablesDeletedInput()
    {
        // {=TABLE(#REF!,$X$5)}: the row input, Y7, was deleted. TABLE flags the first input deleted (0x10), with
        // row 65535 and column -1, beside the two-input flag (0x08); the column input stays X5 ([MS-XLS] 2.4.319).
        using var stream = new MemoryStream();
        ExcelDocument.Load(SampleFile("Excel 1.00/Table Deleted Input")).ExportXls(stream, out _);
        var table = Biff8File.Read(stream.ToArray()).Tables[(1, 1)];
        Assert.Equal((0x18, 0xFFFF, -1, 4, 23), table);
    }

    [Fact]
    public void Xlsx_MarksATablesDeletedInput()
    {
        using var stream = new MemoryStream();
        ExcelDocument.Load(SampleFile("Excel 1.00/Table Deleted Input")).ExportXlsx(stream);
        using var zip = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read);
        using var sheet = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        var formula = XDocument.Load(sheet).Descendants(Main + "c").Single(c => (string)c.Attribute("r")! == "B2").Element(Main + "f")!;
        Assert.Equal("1", (string?)formula.Attribute("del1"));
        Assert.Null(formula.Attribute("r1"));
        Assert.Null(formula.Attribute("del2"));
        Assert.Equal("X5", (string?)formula.Attribute("r2"));
    }

    [Fact]
    public void Xls_UsesBiffFunctionNumbers()
    {
        // Excel 1.x numbers PV 58, SEARCH 84 and CHOOSE 180 (spec Appendix A); BIFF numbers them 56, 82 and 100,
        // and the command ALERT, which Excel 1.x numbers 184, is BIFF command 118. CHOOSE is written apart from the
        // other calls, with its jump table.
        var macros = ExcelDocument.CreateMacroSheet();
        macros.Cells["A1"].SetFormula(ExcelFormula.Parse("=PV(0.1,10,100)", macros));
        macros.Cells["A2"].SetFormula(ExcelFormula.Parse("=SEARCH(\"a\",\"cat\")", macros));
        macros.Cells["A3"].SetFormula(ExcelFormula.Parse("=ALERT(\"Hi\",1)", macros));
        macros.Cells["A4"].SetFormula(ExcelFormula.Parse("=CHOOSE(2,\"a\",\"b\")", macros));
        using var stream = new MemoryStream();
        Assert.True(macros.ExportXls(stream));
        var formulas = Biff8File.Read(stream.ToArray()).Formulas;
        Assert.Equal(56, FunctionAtEnd(formulas[0]));
        Assert.Equal(82, FunctionAtEnd(formulas[1]));
        Assert.Equal(0x8000 | 118, FunctionAtEnd(formulas[2]));
        Assert.Equal(100, FunctionAtEnd(formulas[3]));

        static int FunctionAtEnd(byte[] tokens) => BinaryPrimitives.ReadUInt16LittleEndian(tokens.AsSpan(tokens.Length - 2));
    }

    [Fact]
    public void Xls_WholeColumnsAndTheWholeSheetRunToTheLastRow()
    {
        // Excel 1.x's last row is 16,384 and BIFF8's 65,536. A:B and the whole sheet keep covering every row; a
        // single cell in the last row keeps its row.
        var document = ExcelDocument.CreateWorksheet();
        document.Cells["B1"].SetFormula(ExcelFormula.Parse("=SUM(A:B)", document));
        document.Cells["B2"].SetFormula(ExcelFormula.Parse("=SUM($A$1:$IV$16384)", document));
        document.Cells["B3"].SetFormula(ExcelFormula.Parse("=$IV$16384", document));
        using var stream = new MemoryStream();
        Assert.True(document.ExportXls(stream));
        var formulas = Biff8File.Read(stream.ToArray()).Formulas;
        Assert.Equal(65_535, BinaryPrimitives.ReadUInt16LittleEndian(formulas[0].AsSpan(3)));
        Assert.Equal(65_535, BinaryPrimitives.ReadUInt16LittleEndian(formulas[1].AsSpan(3)));
        Assert.Equal(16_383, BinaryPrimitives.ReadUInt16LittleEndian(formulas[2].AsSpan(1)));
    }

    [Fact]
    public void Xls_KeepsEachOperandsClass()
    {
        // BIFF8 keeps a token's class in bits 6-5, as Excel 1.x does (spec §15.4), and Excel 2.2 writes the same
        // classes when it saves an Excel 1.x sheet as BIFF2: a cell formula's references in value class (0x44), SUM's
        // area in reference class (0x25), and the areas of an array formula's SUM in array class (0x65).
        var document = ExcelDocument.CreateWorksheet();
        document.Cells["B1"].SetFormula(ExcelFormula.Parse("=A1+1", document));
        document.Cells["B2"].SetFormula(ExcelFormula.Parse("=SUM(A1:A3)", document));
        document.SetArrayFormula(ExcelRange.Parse("B3"), "{=SUM(A1:A2*A3:A4)}");
        using var stream = new MemoryStream();
        Assert.True(document.ExportXls(stream));
        var file = Biff8File.Read(stream.ToArray());
        Assert.Equal(0x44, file.Formulas[0][0]);
        Assert.Equal(0x25, file.Formulas[1][0]);
        Assert.Equal([0x65, 0x65], file.ArrayFormulas.Values.Single().Where(t => t >= 0x20 && (t & 0x1F) == 0x05).ToArray());
    }

    [Theory]
    [InlineData("Array Formula Classes")]
    [InlineData("Array Formulas")]
    [InlineData("Calc 2")]
    public void Xls_OperandClassesMatchExcel22(string name)
    {
        // Excel 2.2 opened these Excel 1.00 samples and saved them as BIFF2, which keeps each operand's class as BIFF8
        // does. Every reference, area, name and array constant the export writes has the class Excel 2.2 wrote.
        using var stream = new MemoryStream();
        ExcelDocument.Load(SampleFile($"Excel 1.00/{name}")).ExportXls(stream);
        var ours = Biff8File.Read(stream.ToArray());
        var excel = Biff2File.Read(File.ReadAllBytes(SampleFile($"Excel 2.2/{name} saved")));
        int compared = 0;
        foreach (var (theirs, mine) in Pairs(excel.Formulas, ours.FormulaCells).Concat(Pairs(excel.ArrayFormulas, ours.ArrayFormulas)))
        {
            Assert.Equal(Biff2File.OperandClasses(theirs), Biff8File.OperandClasses(mine));
            compared++;
        }

        Assert.True(compared > 10);

        static IEnumerable<(byte[], byte[])> Pairs(Dictionary<(int, int), byte[]> excel, Dictionary<(int, int), byte[]> ours)
        {
            foreach (var (cell, tokens) in excel)
            {
                if (ours.TryGetValue(cell, out byte[]? mine))
                {
                    yield return (tokens, mine);
                }
            }
        }
    }

    [Fact]
    public void Xls_IsACompoundFileWithAWorkbookStream()
    {
        var document = ExcelDocument.CreateWorksheet();
        document.Cells["A1"].SetValue(ExcelValue.FromNumber(1));
        using var stream = new MemoryStream();
        document.ExportXls(stream);
        byte[] file = stream.ToArray();
        Assert.Equal([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1], file[..8]);
        Assert.Equal(1.0, Biff8File.Read(file).Cells[(0, 0)].Number);
    }

    [Fact]
    public void Xls_SharedStringsCrossRecordBoundaries()
    {
        // Enough text to fill several SST records, so strings are split into CONTINUE records.
        var document = ExcelDocument.CreateWorksheet();
        for (int row = 0; row < 400; row++)
        {
            document.Cells[row, 0].SetValue(ExcelValue.FromText(row + new string((char)('a' + row % 26), 200)));
        }

        using var stream = new MemoryStream();
        document.ExportXls(stream);
        var workbook = Biff8File.Read(stream.ToArray());
        foreach (var cell in document.Cells.NonEmptyCells)
        {
            Assert.Equal(cell.Value.Text, workbook.Cells[(cell.Row, cell.Column)].Text);
        }
    }

    private static string XlsxFormula(ExcelDocument document, string cell)
    {
        using var stream = new MemoryStream();
        document.ExportXlsx(stream);
        using var zip = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read);
        string part = document.Kind == ExcelDocumentKind.MacroSheet ? "xl/macrosheets/sheet1.xml" : "xl/worksheets/sheet1.xml";
        using var sheet = zip.GetEntry(part)!.Open();
        var element = XDocument.Load(sheet, LoadOptions.PreserveWhitespace).Descendants(Main + "c").Single(c => (string)c.Attribute("r")! == cell);
        return element.Element(Main + "f")!.Value;
    }

    private static ExcelValue ReadXlsxValue(XElement cell, List<string> strings)
    {
        string type = (string?)cell.Attribute("t") ?? "n";
        string? value = cell.Element(Main + "v")?.Value;
        return type switch
        {
            "s" => ExcelValue.FromText(Unescape(strings[int.Parse(value!, CultureInfo.InvariantCulture)])),
            "str" => ExcelValue.FromText(Unescape(value ?? "")),
            "b" => ExcelValue.FromBoolean(value == "1"),
            "e" => ExcelValue.FromError(ErrorFromText(value!)),
            _ => value is null ? ExcelValue.Empty : ExcelValue.FromNumber(double.Parse(value, CultureInfo.InvariantCulture)),
        };
    }

    // OOXML writes a character XML cannot hold as _xHHHH_ ([ISO/IEC 29500-1] 22.9.2.19).
    private static string Unescape(string text)
        => System.Text.RegularExpressions.Regex.Replace(text, "_x([0-9A-F]{4})_", m => ((char)Convert.ToInt32(m.Groups[1].Value, 16)).ToString());

    private static ExcelError ErrorFromText(string text) => text switch
    {
        "#NULL!" => ExcelError.Null,
        "#DIV/0!" => ExcelError.DivideByZero,
        "#VALUE!" => ExcelError.Value,
        "#REF!" => ExcelError.Reference,
        "#NAME?" => ExcelError.Name,
        "#NUM!" => ExcelError.Number,
        _ => ExcelError.NotAvailable,
    };

    // The value a cell is exported with: an error code Excel does not define becomes the text Excel shows for it.
    private static ExcelValue Exported(ExcelValue value)
        => value.Kind == ExcelValueKind.Error && !Enum.IsDefined(value.Error) ? ExcelValue.FromText(ExcelLanguage.English.ErrorText(value.Error)) : value;

    // A value as text, an empty text and an empty cell being the same in both formats.
    private static string Describe(ExcelValue value) => value.Kind switch
    {
        ExcelValueKind.Number => "n " + value.Number.ToString("R", CultureInfo.InvariantCulture),
        ExcelValueKind.Text when value.Text.Length > 0 => "s " + value.Text,
        ExcelValueKind.Boolean => "b " + value.Boolean,
        ExcelValueKind.Error => "e " + value.Error,
        _ => "",
    };

    private static string A1(int row, int column)
    {
        var name = new StringBuilder();
        for (int c = column + 1; c > 0; c = (c - 1) / 26)
        {
            name.Insert(0, (char)('A' + (c - 1) % 26));
        }

        return name.Append(row + 1).ToString();
    }

    // A reader for the parts of an Excel 97–2003 workbook the tests check: the compound file's Workbook stream, its
    // shared strings, links and the sheet's cells and formulas ([MS-CFB], [MS-XLS]).
    internal sealed class Biff8File
    {
        public bool IsMacroSheet { get; private set; }

        public Dictionary<(int Row, int Column), ExcelValue> Cells { get; } = [];

        public List<byte[]> Formulas { get; } = [];

        // Each FORMULA record's tokens, array-formula and table cells included, by cell.
        public Dictionary<(int Row, int Column), byte[]> FormulaCells { get; } = [];

        // The shared expression of each array formula (ARRAY records), by the first cell of its range.
        public Dictionary<(int Row, int Column), byte[]> ArrayFormulas { get; } = [];

        // Each table's flags and input cells (TABLE records), by the first cell of its range.
        public Dictionary<(int Row, int Column), (int Flags, int Row1, int Column1, int Row2, int Column2)> Tables { get; } = [];

        public List<(int SupBook, (int First, int Last) Sheets)> ExternSheets { get; } = [];

        public List<(bool IsSameSheet, int Count)> SupBooks { get; } = [];

        public static Biff8File Read(byte[] file)
        {
            var stream = WorkbookStream(file);
            var result = new Biff8File();
            var strings = new List<string>();
            int position = 0;
            int pendingRow = -1, pendingColumn = -1;
            while (position + 4 <= stream.Length)
            {
                int number = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(position));
                int length = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(position + 2));
                var data = stream.AsSpan(position + 4, length);
                switch (number)
                {
                    case 0x0809 when BinaryPrimitives.ReadUInt16LittleEndian(data[2..]) != 0x0005:
                        result.IsMacroSheet = BinaryPrimitives.ReadUInt16LittleEndian(data[2..]) == 0x0040;
                        break;
                    case 0x00FC:
                        strings = ReadSharedStrings(stream, position);
                        break;
                    case 0x01AE:
                        result.SupBooks.Add((length == 6 && data[2] == 1 && data[4] == 0 && data[5] == 0, BinaryPrimitives.ReadUInt16LittleEndian(data)));
                        break;
                    case 0x0017:
                        for (int i = 0; i < BinaryPrimitives.ReadUInt16LittleEndian(data); i++)
                        {
                            var entry = data.Slice(2 + 6 * i);
                            result.ExternSheets.Add((BinaryPrimitives.ReadUInt16LittleEndian(entry),
                                (BinaryPrimitives.ReadInt16LittleEndian(entry[2..]), BinaryPrimitives.ReadInt16LittleEndian(entry[4..]))));
                        }

                        break;
                    case 0x0203:
                        result.Cells[Cell(data)] = ExcelValue.FromNumber(BinaryPrimitives.ReadDoubleLittleEndian(data[6..]));
                        break;
                    case 0x00FD:
                        result.Cells[Cell(data)] = ExcelValue.FromText(strings[BinaryPrimitives.ReadInt32LittleEndian(data[6..])]);
                        break;
                    case 0x0205:
                        result.Cells[Cell(data)] = data[7] == 0 ? ExcelValue.FromBoolean(data[6] != 0) : ExcelValue.FromError((ExcelError)data[6]);
                        break;
                    case 0x0201:
                        result.Cells[Cell(data)] = ExcelValue.Empty;
                        break;
                    case 0x0006:
                    {
                        var cell = Cell(data);
                        var value = data.Slice(6, 8);
                        bool special = value[6] == 0xFF && value[7] == 0xFF;
                        result.Cells[cell] = !special ? ExcelValue.FromNumber(BinaryPrimitives.ReadDoubleLittleEndian(value)) : value[0] switch
                        {
                            1 => ExcelValue.FromBoolean(value[2] != 0),
                            2 => ExcelValue.FromError((ExcelError)value[2]),
                            3 => ExcelValue.FromText(""),
                            _ => ExcelValue.Empty,
                        };
                        (pendingRow, pendingColumn) = special && value[0] == 0 ? cell : (-1, -1);
                        int count = BinaryPrimitives.ReadUInt16LittleEndian(data[20..]);
                        byte[] tokens = data.Slice(22, count).ToArray();
                        result.FormulaCells[cell] = tokens;
                        if (tokens[0] is not 0x01 and not 0x02)
                        {
                            result.Formulas.Add(tokens);
                        }

                        break;
                    }

                    case 0x0221:
                        result.ArrayFormulas[(BinaryPrimitives.ReadUInt16LittleEndian(data), data[4])]
                            = data.Slice(14, BinaryPrimitives.ReadUInt16LittleEndian(data[12..])).ToArray();
                        break;
                    case 0x0236:
                        result.Tables[(BinaryPrimitives.ReadUInt16LittleEndian(data), data[4])] = (BinaryPrimitives.ReadUInt16LittleEndian(data[6..]),
                            BinaryPrimitives.ReadUInt16LittleEndian(data[8..]), BinaryPrimitives.ReadInt16LittleEndian(data[10..]),
                            BinaryPrimitives.ReadUInt16LittleEndian(data[12..]), BinaryPrimitives.ReadInt16LittleEndian(data[14..]));
                        break;
                    case 0x0207 when pendingRow >= 0:
                        result.Cells[(pendingRow, pendingColumn)] = ExcelValue.FromText(ReadString(data, wordLength: true, out _));
                        pendingRow = -1;
                        break;
                }

                position += 4 + length;
            }

            return result;
        }

        private static (int, int) Cell(ReadOnlySpan<byte> data)
            => (BinaryPrimitives.ReadUInt16LittleEndian(data), BinaryPrimitives.ReadUInt16LittleEndian(data[2..]));

        // The shared strings, which run on into CONTINUE records; a string split between records repeats its flags
        // byte at the start of the next record.
        private static List<string> ReadSharedStrings(byte[] stream, int position)
        {
            var records = new List<byte[]>();
            int at = position;
            do
            {
                int length = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at + 2));
                records.Add(stream.AsSpan(at + 4, length).ToArray());
                at += 4 + length;
            }
            while (at + 4 <= stream.Length && BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at)) == 0x003C);

            var strings = new List<string>();
            int record = 0, offset = 8;
            int count = BinaryPrimitives.ReadInt32LittleEndian(records[0].AsSpan(4));
            for (int i = 0; i < count; i++)
            {
                if (offset >= records[record].Length)
                {
                    record++;
                    offset = 0;
                }

                int characters = BinaryPrimitives.ReadUInt16LittleEndian(records[record].AsSpan(offset));
                bool wide = (records[record][offset + 2] & 1) != 0;
                offset += 3;
                var text = new StringBuilder(characters);
                while (text.Length < characters)
                {
                    if (offset >= records[record].Length)
                    {
                        record++;
                        wide = (records[record][0] & 1) != 0;
                        offset = 1;
                    }

                    text.Append(wide ? (char)BinaryPrimitives.ReadUInt16LittleEndian(records[record].AsSpan(offset)) : (char)records[record][offset]);
                    offset += wide ? 2 : 1;
                }

                strings.Add(text.ToString());
            }

            return strings;
        }

        private static string ReadString(ReadOnlySpan<byte> data, bool wordLength, out int size)
        {
            int characters = wordLength ? BinaryPrimitives.ReadUInt16LittleEndian(data) : data[0];
            int start = wordLength ? 2 : 1;
            bool wide = (data[start] & 1) != 0;
            var text = new StringBuilder(characters);
            for (int i = 0; i < characters; i++)
            {
                text.Append(wide ? (char)BinaryPrimitives.ReadUInt16LittleEndian(data[(start + 1 + 2 * i)..]) : (char)data[start + 1 + i]);
            }

            size = start + 1 + characters * (wide ? 2 : 1);
            return text.ToString();
        }

        // The Workbook stream of a version 3 compound file: follow its chain of 512-byte sectors through the
        // allocation table, whose sectors the header and the DIFAT sectors list.
        internal static byte[] WorkbookStream(byte[] file)
        {
            const int sector = 512;
            Assert.Equal(3, BinaryPrimitives.ReadUInt16LittleEndian(file.AsSpan(0x1A)));
            int fatCount = BinaryPrimitives.ReadInt32LittleEndian(file.AsSpan(0x2C));
            var fatSectors = new List<int>();
            for (int i = 0; i < Math.Min(fatCount, 109); i++)
            {
                fatSectors.Add(BinaryPrimitives.ReadInt32LittleEndian(file.AsSpan(0x4C + 4 * i)));
            }

            for (int difat = BinaryPrimitives.ReadInt32LittleEndian(file.AsSpan(0x44)); difat >= 0 && fatSectors.Count < fatCount;)
            {
                int start = sector + difat * sector;
                for (int i = 0; i < 127 && fatSectors.Count < fatCount; i++)
                {
                    fatSectors.Add(BinaryPrimitives.ReadInt32LittleEndian(file.AsSpan(start + 4 * i)));
                }

                difat = BinaryPrimitives.ReadInt32LittleEndian(file.AsSpan(start + 508));
            }

            var fat = new List<int>();
            foreach (int s in fatSectors)
            {
                for (int i = 0; i < 128; i++)
                {
                    fat.Add(BinaryPrimitives.ReadInt32LittleEndian(file.AsSpan(sector + s * sector + 4 * i)));
                }
            }

            byte[] Chain(int first)
            {
                var data = new List<byte>();
                for (int s = first; s >= 0; s = fat[s])
                {
                    data.AddRange(file.AsSpan(sector + s * sector, sector).ToArray());
                }

                return [.. data];
            }

            var directory = Chain(BinaryPrimitives.ReadInt32LittleEndian(file.AsSpan(0x30)));
            for (int entry = 0; entry < directory.Length; entry += 128)
            {
                int nameLength = BinaryPrimitives.ReadUInt16LittleEndian(directory.AsSpan(entry + 0x40));
                string name = nameLength > 2 ? Encoding.Unicode.GetString(directory, entry, nameLength - 2) : "";
                if (name == "Workbook" && directory[entry + 0x42] == 2)
                {
                    int size = BinaryPrimitives.ReadInt32LittleEndian(directory.AsSpan(entry + 0x78));
                    Assert.True(size >= 4096);
                    return Chain(BinaryPrimitives.ReadInt32LittleEndian(directory.AsSpan(entry + 0x74)))[..size];
                }
            }

            throw new InvalidDataException("No Workbook stream.");
        }

        // Walks a formula's tokens ([MS-XLS] 2.5.198) and checks the IF, skip and CHOOSE jumps.
        public static void CheckTokens(byte[] tokens)
        {
            var starts = new HashSet<int>();
            var functionVarEnds = new HashSet<int>();
            var jumps = new List<(int Target, bool AfterCall)>();
            int p = 0;
            while (p < tokens.Length)
            {
                starts.Add(p);
                int baseCode = BaseCode(tokens[p]);
                int size = TokenSize(tokens, p);
                if (baseCode == 0x19)
                {
                    int offset = BinaryPrimitives.ReadUInt16LittleEndian(tokens.AsSpan(p + 2));
                    switch (tokens[p + 1])
                    {
                        case 0x02:
                            jumps.Add((p + 4 + offset, false));
                            break;
                        case 0x08:
                            jumps.Add((p + 4 + offset + 1, true));
                            break;
                        case 0x04:
                            for (int i = 0; i <= offset; i++)
                            {
                                int entry = BinaryPrimitives.ReadUInt16LittleEndian(tokens.AsSpan(p + 4 + 2 * i));
                                jumps.Add((p + 4 + entry, false));
                            }

                            break;
                    }
                }

                p += size;
                if (baseCode == 0x22)
                {
                    functionVarEnds.Add(p);
                }
            }

            Assert.Equal(tokens.Length, p);
            foreach (var (target, afterCall) in jumps)
            {
                Assert.True(afterCall ? functionVarEnds.Contains(target) : starts.Contains(target), $"A jump to {target} misses a token");
            }
        }

        // The class of each reference, area, name and array constant, in order: bits 6-5 of the token.
        public static List<(int Token, int Class)> OperandClasses(byte[] tokens)
        {
            var classes = new List<(int, int)>();
            for (int p = 0; p < tokens.Length; p += TokenSize(tokens, p))
            {
                int baseCode = BaseCode(tokens[p]);
                if (baseCode is 0x20 or 0x23 or 0x24 or 0x25 or 0x2A or 0x2B)
                {
                    classes.Add((baseCode, tokens[p] >> 5 & 3));
                }
            }

            return classes;
        }

        private static int BaseCode(byte code) => code >= 0x20 ? (code & 0x1F) | 0x20 : code;

        private static int TokenSize(byte[] tokens, int p) => BaseCode(tokens[p]) switch
        {
            >= 0x03 and <= 0x16 => 1,
            0x01 or 0x02 => 5,
            0x17 => 3 + tokens[p + 1] * ((tokens[p + 2] & 1) != 0 ? 2 : 1),
            0x19 => AttributeSize(tokens, p),
            0x1C or 0x1D => 2,
            0x1E => 3,
            0x1F => 9,
            0x20 => 8,
            0x21 => 3,
            0x22 => 4,
            0x23 or 0x24 or 0x2A => 5,
            0x25 or 0x2B => 9,
            0x39 => 7,
            0x3A or 0x3C => 7,
            0x3B or 0x3D => 11,
            _ => throw new Xunit.Sdk.XunitException($"Unknown token {tokens[p]:X2} at {p}"),
        };

        private static int AttributeSize(byte[] tokens, int p) => tokens[p + 1] == 0x04
            ? 4 + 2 * (BinaryPrimitives.ReadUInt16LittleEndian(tokens.AsSpan(p + 2)) + 1)
            : 4;
    }

    [Theory]
    [InlineData("Expenses", "Expenses")]
    [InlineData("Disk:Budget:Sales 1/2", "Sales 1_2")]
    [InlineData("What? \"Q1\" <a|b>*\\", "What_ _Q1_ _a_b___")]
    [InlineData("Notes. .", "Notes___")]
    [InlineData("aux", "_aux")]
    [InlineData("Com1.WS", "_Com1.WS")]
    [InlineData("Console", "Console")]
    [InlineData("", "_")]
    public void GetFileName_GivesANameEverySystemAccepts(string document, string expected)
        => Assert.Equal(expected, ExcelExportOptions.GetFileName(document));

    [Fact]
    public void LinksNameTheFileTheDocumentWasExportedTo()
    {
        var document = ExcelDocument.CreateWorksheet();
        document.ExternalDocuments.Add(new ExcelExternalDocument("Data:Sales 1/2"));
        document.Cells["A1"].SetFormula(ExcelFormula.Parse("='Data:Sales 1/2'!$A$1", document));
        Assert.Contains("Target=\"Sales%201_2.xlsx\"", Part(document, "xl/externalLinks/_rels/externalLink1.xml.rels").Replace("Sales 1_2", "Sales%201_2", StringComparison.Ordinal), StringComparison.Ordinal);
    }

    [Fact]
    public void NamesTheFormatsCannotHold_AreRenamed()
    {
        // From Excel 1.01 a SYLK file can define any name (docs/Import.md).
        var document = ExcelDocument.CreateWorksheet();
        foreach (string name in new[] { "a b", "a_b", "1bad", "A20000", "TAX1", "Good.Name" })
        {
            var defined = new ExcelDefinedName(name);
            document.Names.Add(defined);
            defined.SetDefinition("=$A$1", document);
        }

        document.ToArray();   // sorts the names
        string workbook = Part(document, "xl/workbook.xml");
        foreach (string name in new[] { "_a_b", "a_b", "_1bad", "_A20000", "_TAX1", "Good.Name" })
        {
            Assert.Contains($"name=\"{name}\"", workbook, StringComparison.Ordinal);
        }

        document.ExportXlsx(new MemoryStream(), out var issues);
        Assert.Equal(["1bad", "A20000", "TAX1", "a b"], issues.Where(i => i.Kind == ExcelExportIssueKind.NameRenamed).Select(i => i.Name!).Order(StringComparer.Ordinal));

        // The .xls grid ends at column IV, so TAX1 is a name there.
        document.ExportXls(new MemoryStream(), out issues);
        Assert.Equal(["1bad", "A20000", "a b"], issues.Where(i => i.Kind == ExcelExportIssueKind.NameRenamed).Select(i => i.Name!).Order(StringComparer.Ordinal));
    }

    [Theory]
    [InlineData("Page &p", null, "&CPage &P")]
    [InlineData("&lLeft&&right&", null, "&LLeft&&right&&")]
    [InlineData("&Sales &14 &N&Kof", null, "&Cales 4 of")]
    [InlineData("&gPage &p&dle &j", "French", "&LPage &P&Rle &D")]
    public void HeaderCodes_AreTheOnesExcelReads(string header, string? language, string expected)
    {
        // Excel 1.x drops & and a character it has no code for, which later releases may have one for.
        var document = ExcelDocument.CreateWorksheet();
        (document.PrintSetup ??= ExcelPrintSetup.CreateDefault()).Header = header;
        var options = new ExcelExportOptions { Language = language is null ? null : ExcelLanguage.French };
        Assert.Contains($"<oddHeader>{expected.Replace("&", "&amp;", StringComparison.Ordinal)}</oddHeader>", Part(document, "xl/worksheets/sheet1.xml", options), StringComparison.Ordinal);
    }

    [Fact]
    public void CellsPastTheFormatsLastColumn_AreLeftOutAndReported()
    {
        var document = ExcelDocument.ImportText(System.Text.Encoding.ASCII.GetBytes(string.Join('\t', Enumerable.Range(1, 300)) + "\r"));
        document.ExportXlsx(new MemoryStream(), out var issues);
        Assert.Empty(issues);
        document.ExportXls(new MemoryStream(), out issues);
        Assert.Equal(44, issues.Count(i => i.Kind == ExcelExportIssueKind.CellLeftOut));
        Assert.Equal(new ExcelCellAddress(0, 256), issues[0].Cell);
    }

    private static string Part(ExcelDocument document, string part, ExcelExportOptions? options = null)
    {
        var stream = new MemoryStream();
        document.ExportXlsx(stream, options);
        using var zip = new System.IO.Compression.ZipArchive(stream);
        using var reader = new StreamReader(zip.GetEntry(part)!.Open());
        return reader.ReadToEnd();
    }
}
