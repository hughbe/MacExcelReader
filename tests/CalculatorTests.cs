namespace MacExcelReader.Tests;

public class CalculatorTests
{
    private static string DifferencesFile => Path.Combine(AppContext.BaseDirectory, "Data", "calc-differences.txt");

    // The release whose rules a sample's folder stands for.
    private static ExcelVersion VersionOf(string folder) => folder["Excel ".Length..] switch
    {
        "1.01" => ExcelVersion.Excel101,
        "1.03" => ExcelVersion.Excel103,
        "1.04" or "1.06" => ExcelVersion.Excel104,
        "1.5" => ExcelVersion.Excel150,
        _ => ExcelVersion.Excel100,
    };

    [Fact]
    public void EveryFormulaExcelCalculated_ComesOutBitForBitOrIsAKnownDifference()
    {
        // Every worksheet formula in the samples that Excel calculated (its link word 00 00, or FF FE for one taken off
        // the recalculation list; spec §12.3) is worked out again from the cells it refers to and compared with the
        // result Excel saved: a number to the bit. tests/Data/calc-differences.txt lists the ones that still differ.
        var known = File.ReadLines(DifferencesFile).Where(l => !l.StartsWith('#')).Select(l => string.Join('\t', l.Split('\t')[..2])).ToHashSet();
        var differ = new List<string>();
        int same = 0;
        foreach (string path in TestData.AllSamples().Order(StringComparer.Ordinal))
        {
            byte[] bytes = File.ReadAllBytes(TestData.SampleFile(path));
            if (bytes[0] == 0x01)
            {
                continue;
            }

            ExcelDocument document;
            try
            {
                document = ExcelDocument.Read(bytes);
            }
            catch (ExcelFormatException)
            {
                // A workspace or another kind of file.
                continue;
            }

            if (document.Kind != ExcelDocumentKind.Worksheet)
            {
                continue;
            }

            string folder = path[..path.IndexOfAny(['/', '\\'])];
            var calculator = new ExcelCalculator(document, VersionOf(folder));
            foreach (var cell in document.Cells.NonEmptyCells)
            {
                if (document.Cells[cell.Row, cell.Column].Formula is not { } formula
                    || formula.Reserved[..2] is not ([0, 0] or [0xFF, 0xFE]))
                {
                    continue;
                }

                var address = new ExcelCellAddress(cell.Row, cell.Column);
                if (!calculator.TryEvaluate(address, out var value))
                {
                    continue;
                }

                if (Same(value, formula.Result))
                {
                    same++;
                }
                else
                {
                    differ.Add($"{folder}/{Path.GetFileName(path)}\t{address}");
                }
            }
        }

        Assert.Empty(differ.Except(known));
        Assert.Empty(known.Except(differ));
        Assert.True(same > 2700, $"{same} formulas match");
    }

    private static bool Same(ExcelValue a, ExcelValue b) => a.Kind == b.Kind && (a.Kind == ExcelValueKind.Number
        ? BitConverter.DoubleToInt64Bits(a.Number) == BitConverter.DoubleToInt64Bits(b.Number)
        : a.Equals(b));

    private static ExcelValue Evaluate(string text)
    {
        var document = ExcelDocument.CreateWorksheet();
        var calculator = new ExcelCalculator(document);
        Assert.True(calculator.TryEvaluate(ExcelFormula.Parse(text), new ExcelCellAddress(0, 0), out var value));
        return value;
    }

    [Theory]
    [InlineData("=2^0.5*2^0.5", 0x3FFFFFFFFFFFFFFEL)] // a half power is the square root, squared one low
    [InlineData("=(-2)^2", 0x4010000000000000L)]      // a whole power is multiplied out, so a negative base works
    [InlineData("=2^3^2", 0x4050000000000000L)]       // left to right
    [InlineData("=-2^2", 0x4010000000000000L)]        // the minus binds first
    [InlineData("=2^-1074", 0L)]                      // the positive power overflowed, so the reciprocal is 0
    [InlineData("=0.1+0.2", 0x3FD3333333333334L)]
    [InlineData("=1E-300/1E+300", 0L)]                // no denormals
    [InlineData("=SIGN(-0)", unchecked((long)0xBFF0000000000000UL))] // SIGN goes by the sign bit
    public void Arithmetic_GivesExcelsDoubles(string formula, long bits)
    {
        // Excel 1.00's power operator (4a.00) and its floating point (docs/Calculation.md).
        var value = Evaluate(formula);
        Assert.Equal(ExcelValueKind.Number, value.Kind);
        Assert.Equal(bits, BitConverter.DoubleToInt64Bits(value.Number));
    }

    [Theory]
    [InlineData("=0^0", ExcelError.Number)]
    [InlineData("=(-8)^(1/3)", ExcelError.Number)]
    [InlineData("=2^1023*2", ExcelError.Number)]
    [InlineData("=1/0", ExcelError.DivideByZero)]
    [InlineData("=1/0+NA()", ExcelError.DivideByZero)]
    [InlineData("=NA()+1/0", ExcelError.NotAvailable)]
    public void Errors_AreExcels(string formula, ExcelError error)
    {
        var value = Evaluate(formula);
        Assert.Equal(ExcelValueKind.Error, value.Kind);
        Assert.Equal(error, value.Error);
    }

    [Theory]
    [InlineData("=\"a\"=\"A\"", true)]
    [InlineData("=\"10\"<\"9\"", true)]
    [InlineData("=1<\"a\"", true)]
    [InlineData("=\"a\"<TRUE", true)]
    [InlineData("=COUNT(1,\"a\",TRUE,1/0)=2", true)]
    public void Comparisons_OrderNumbersTextAndLogicals(string formula, bool expected)
        => Assert.Equal(ExcelValue.FromBoolean(expected), Evaluate(formula));

    [Fact]
    public void Recalculate_FollowsTheDependencies()
    {
        // Recalculation Order: chains written against the order Excel scans the sheet (A1 = A2+1 … A10 = 1, C1 = D1*2
        // = E1*2*2) and a SUM of formulas all come out in one recalculation (docs/Calculation.md). With every result
        // cleared, recalculating gives back what Excel saved.
        var document = TestData.Load("Recalculation Order");
        var saved = new Dictionary<ExcelCellAddress, ExcelValue>();
        foreach (var cell in document.Cells.NonEmptyCells)
        {
            var full = document.Cells[cell.Row, cell.Column];
            if (full.Formula is { } formula)
            {
                saved[new ExcelCellAddress(cell.Row, cell.Column)] = formula.Result;
                formula.SetResult(0);
                full.SetFormula(formula);
            }
        }

        int recalculated = new ExcelCalculator(document).Recalculate();
        Assert.Equal(saved.Count, recalculated);
        foreach (var (address, value) in saved)
        {
            Assert.Equal(value, document.Cells[address].Value);
        }
    }
}
