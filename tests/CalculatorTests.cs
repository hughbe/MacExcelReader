using System.Globalization;

namespace MacExcelReader.Tests;

public class CalculatorTests
{
    private static string DifferencesFile => Path.Combine(AppContext.BaseDirectory, "Data", "calc-differences.txt");

    // The release whose rules a sample's folder stands for.
    // A linked document's name (a file name, or a path ending in one after the last ':') as a sample beside the one
    // linking to it.
    private static ExcelDocument? LinkedSample(string sample, string name)
    {
        string file = Path.Combine(Path.GetDirectoryName(TestData.SampleFile(sample))!, name[(name.LastIndexOf(':') + 1)..]);
        return File.Exists(file) ? ExcelDocument.Read(File.ReadAllBytes(file)) : null;
    }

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
        var details = new Dictionary<string, string>();
        int same = 0;
        foreach (string path in TestData.AllSamples().Order(StringComparer.Ordinal))
        {
            // The Recalculation and Open Recalc samples keep results Excel left wrong on purpose, which ExperimentTests
            // checks against the macro runner's recalculation of what each change touched and against what Excel
            // recalculates when it opens a document. A formula of the Circular References samples does not give its saved
            // result from the values the loop ended with, so ExperimentTests runs their iterations instead, as it runs the
            // commands of Precision Clear and Precision Format, which changed formats after results were rounded to them.
            byte[] bytes = File.ReadAllBytes(TestData.SampleFile(path));
            string slashed = path.Replace('\\', '/');
            if (bytes[0] == 0x01 || slashed.StartsWith("Excel 1.00/Recalculation/", StringComparison.Ordinal) || slashed.Contains("/Open Recalc/", StringComparison.Ordinal)
                || slashed.Contains("/Circular References/", StringComparison.Ordinal)
                || slashed.EndsWith("/Precision Clear", StringComparison.Ordinal) || slashed.EndsWith("/Precision Format", StringComparison.Ordinal))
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

            // Linked documents are the samples of the same name in the same folder (Microsoft's samples link to each
            // other: QUARTER TEMPLATE to GREAT BRITAIN and the rest, BREAKEVEN to CASHBUDGET, INVOICE TEMPLATE to
            // INVENTORY).
            // The clock reads the day the Excel 1.5 samples were saved, for DATEVALUE of a date with no year.
            // Each sample is worked out on the System it was saved on, in its release's language.
            var version = VersionOf(folder);
            var calculator = new ExcelCalculator(document, version, ExcelLanguage.For(version).WithSystem(TestData.SystemOf(path), version))
            {
                DocumentResolver = name => LinkedSample(path, name),
                TimeProvider = new SampleDay(),
            };
            foreach (var cell in document.Cells.NonEmptyCells)
            {
                if (cell.GetCell().Formula is not { } formula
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
                    string key = $"{path.Replace('\\', '/')}\t{address}";
                    differ.Add(key);
                    details[key] = $"{key}\t{formula.ToText(document)}\tExcel {Show(formula.Result)}, calculated {Show(value)}";
                }
            }
        }

        Assert.True(!differ.Except(known).Any(), string.Join('\n', differ.Except(known).Select(k => details[k])));
        Assert.Empty(known.Except(differ));
        Assert.True(same > 2700, $"{same} formulas match");
    }

    private sealed class SampleDay : TimeProvider
    {
        public override DateTimeOffset GetUtcNow() => new(2026, 11, 29, 12, 0, 0, TimeSpan.Zero);

        public override TimeZoneInfo LocalTimeZone => TimeZoneInfo.Utc;
    }

    private static string Show(ExcelValue value) => value.Kind == ExcelValueKind.Number
        ? $"{BitConverter.DoubleToInt64Bits(value.Number):X16} {value.Number:R}"
        : value.ToString();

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

    // What Excel 1.00 and 1.5 gave in the Calc Types samples, as text: a value as the formula's result shows it.
    [Theory]
    [InlineData("=LOOKUP(\"c\",{\"a\",1,\"b\"})", "b", "b")]          // other types are passed over
    [InlineData("=LOOKUP(TRUE,{1,2,3})", "#N/A", "#N/A")]
    [InlineData("=VLOOKUP(0,{1,2;3,4},3)", "#N/A", "#N/A")]                // the search before the index
    [InlineData("=VLOOKUP(2,{1,2;3,4},3)", "#REF!", "#REF!")]
    [InlineData("=MATCH(2,{1,2;3,4})", "#N/A", "#N/A")]                    // a table is no vector
    [InlineData("=MATCH(\"x\",{1,2,\"x\"},0)", "1", "3")]               // Excel 1.00's wrong place
    [InlineData("=OR({1,2,3})", "#VALUE!", "#VALUE!")]                     // only logical values count in an array
    [InlineData("=OR({FALSE,1})", "FALSE", "FALSE")]
    [InlineData("=AND(TRUE,{1,0})", "TRUE", "TRUE")]
    [InlineData("=TEXT(\"abc\",\"0\")", "#VALUE!", "abc")]
    [InlineData("=TEXT(TRUE,\"0\")", "1", "TRUE")]
    [InlineData("=TEXT(1,5)", "#VALUE!", "5")]
    [InlineData("=NPV(0.1,{\"a\",\"b\"})", "0", "0")]                  // no numbers is 0
    [InlineData("=ISERROR(2^1023*2)", "TRUE", "TRUE")]                     // an overflow is the operator's result
    [InlineData("=#N/A&NPER(0.01,0,0)", "#N/A", "#N/A")]
    public void TypedArguments_AreWhatExcelGave(string formula, string excel100, string excel15)
    {
        foreach (var (version, expected) in new[] { (ExcelVersion.Excel100, excel100), (ExcelVersion.Excel150, excel15) })
        {
            var document = ExcelDocument.CreateWorksheet();
            var calculator = new ExcelCalculator(document, version);
            Assert.True(calculator.TryEvaluate(ExcelFormula.Parse(formula), new ExcelCellAddress(0, 0), out var value));
            Assert.Equal(expected, value.Kind switch
            {
                ExcelValueKind.Number => value.Number.ToString(System.Globalization.CultureInfo.InvariantCulture),
                ExcelValueKind.Boolean => value.Boolean ? "TRUE" : "FALSE",
                _ => value.ToString(),
            });
        }
    }

    // A branch IF skips passes over its array constants, so the array after it reads its own elements (Calc Random
    // 1.01 S7): LOOKUP(1,{2,4,8,16}) is #N/A, where reading {1;2;3} would give 1.
    [Theory]
    [InlineData("=LOOKUP(IF(FALSE,COLUMNS({1;2;3}),1),{2,4,8,16})", "#N/A")]
    [InlineData("=SUM(IF(TRUE,1,SUM({5,6})),{10,20})", "31")]
    [InlineData("=IF(FALSE,{1,2},{3,4})", "3")]
    public void SkippedBranches_PassOverTheirArrays(string formula, string expected)
        => Assert.Equal(expected, Evaluate(formula).ToString());

    // The French Excel 1.01 writes logical values with its own names and DOLLAR with its own currency format.
    [Theory]
    [InlineData("=\"a\"&TRUE", "aVRAI")]
    [InlineData("=LEN(FALSE)", "4")]
    [InlineData("=DOLLAR(-1234.5)", "-1,234.50 $")]
    [InlineData("=DOLLAR(5,0)", "5 $")]
    public void French101_TextIsItsOwn(string formula, string expected)
    {
        var calculator = new ExcelCalculator(ExcelDocument.CreateWorksheet(), ExcelVersion.Excel101);
        Assert.True(calculator.TryEvaluate(ExcelFormula.Parse(formula), new ExcelCellAddress(0, 0), out var value));
        Assert.Equal(expected, value.Kind == ExcelValueKind.Number ? value.Number.ToString(System.Globalization.CultureInfo.InvariantCulture) : value.ToString());
    }

    // Excel's results as calc-1.00.txt records them: a double's bits, or an error.
    public static TheoryData<string, string> MeasuredFormulas()
    {
        var data = new TheoryData<string, string>();
        foreach (string line in File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "calc-1.00.txt")))
        {
            if (line.StartsWith('=') && line.Split('\t') is [var formula, var result, ..])
            {
                data.Add(formula, result.Split("  ")[0]);
            }
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(MeasuredFormulas))]
    public void MeasuredFormulas_GiveExcelsResults(string text, string expected)
    {
        // Each formula of calc-1.00.txt worked out on an empty sheet, against the result Excel 1.00 saved for it. A few
        // were written from tokens no text compiles to (constants below 1E-307, docs/Calculation.md), and
        // =123456789012350000 is GET.FORMULA's 14 digits of a longer constant written from tokens.
        ExcelFormula formula;
        try
        {
            formula = ExcelFormula.Parse(text);
        }
        catch (ExcelFormulaSyntaxException)
        {
            return;
        }

        if (text == "=123456789012350000" || !new ExcelCalculator(ExcelDocument.CreateWorksheet()).TryEvaluate(formula, default, out var value))
        {
            return;
        }

        string actual = value.Kind switch
        {
            ExcelValueKind.Number => BitConverter.DoubleToInt64Bits(value.Number).ToString("X16"),
            ExcelValueKind.Text => $"\"{value.Text}\"",
            _ => value.ToString(),
        };
        Assert.Equal(expected, actual);
    }

    [Theory]
    [InlineData("=SQRT(3)", "3FFBB67AE8584CAA")]          // 49.00: one Newton step from a 32-bit estimate
    [InlineData("=LN(2)", "3FE62E42FEFA39EF")]            // 49.01: Cody and Waite with split constants
    [InlineData("=LOG10(2)", "3FD34413509F79FF")]         // LN times log10 e
    [InlineData("=EXP(1)", "4005BF0A8B14576A")]           // 49.02: a unit high
    [InlineData("=SIN(PI())", "3CA1A62000000000")]        // π/2 in two parts
    [InlineData("=COS(PI()/2)", "3CB0000000000000")]      // 2^-52
    [InlineData("=TAN(PI()/2)", "434D02A0ACEDA9C7")]
    [InlineData("=ATAN(1)", "3FE921FB54442D1A")]          // 49.06: two high
    [InlineData("=ATAN2(1,1)", "3FE921FB54442D1A")]
    [InlineData("=ASIN(0.5)", "3FE0C152382D7366")]
    [InlineData("=ACOS(0.5)", "3FF0C152382D7365")]
    [InlineData("=MOD(100,0.000001)", "3CF4613000000000")] // 2f.05: the divisor split so f·yh is exact
    [InlineData("=NPV(0.1,1,2,3)", "4013438298B71ABC")]   // (v1 + v2/g + v3/g²)/g
    [InlineData("=VAR({0.1,0.2,0.3})", "3F847AE147AE1474")] // one-pass sums
    [InlineData("=STDEV({0.1,0.2,0.3})", "3FB9999999999996")]
    [InlineData("=PV(0.05,10,100)", "C0882163504157B8")]  // -(k·pmt + fv)/g
    [InlineData("=FV(0.05,10,-100)", "4093A728321579E6")] // -(pv·g + k·pmt)
    [InlineData("=PMT(0.01,12,1000)", "C05636528DBFAC53")] // -(pv·g + fv)/k
    [InlineData("=NPER(0.01,-100,1000)", "40252D62CE7C6385")]
    [InlineData("=DATE(1904,1,0)", "40CEE85D7CC6BB5B")]   // day 0 is 65,535 days on in Date2Secs's 16 bits
    [InlineData("=DATE(2040,12,31)", "40748BAF98D76B55")] // 1 December plus 30 days, past 2^32 seconds
    [InlineData("=DATE(1984,0,1)", "40DD014000000000")]   // month 0 in Date2Secs's month arithmetic
    [InlineData("=DATE(1984,1,-1)", "40DC890000000000")]  // -1 converts as 1: 1 January 1984
    [InlineData("=DATE(1904,1,65535)", "40CEE7DD7CC6BB5B")] // 65535 converts as the word -1
    [InlineData("=DATE(84,1,1)", "40DC890000000000")]     // a year below 1904 has 1900 added
    [InlineData("=TIME(100000,0,0)", "3FD2AAAAAAAAAAAB")] // held at 32767 hours, 7 o'clock
    [InlineData("=TIME(0,0,86399)", "3FD84598153D0F8D")]  // held at 32767 seconds
    [InlineData("=DAY(-1)", "3FF0000000000000")]          // -1 day converts as 1: 1 January 1904
    [InlineData("=WEEKDAY(0)", "4018000000000000")]       // 1 January 1904 was a Friday
    [InlineData("=RATE(10,-100,1000)", "3E3E01FFF4DDA400")] // the secant search stops once |FV - fv| <= 0.0001
    [InlineData("=RATE(10,-100,1000,0,0,0)", "0000000000000000")] // -(+0) is +0 in Excel's negation
    [InlineData("=RATE(10,,-100,200)", "3FB25FBF01F6C873")] // a missing pmt is 0
    [InlineData("=RATE(1,0,-100,110)", "3FB9999999999990")]
    [InlineData("=RATE(12,-1000,10000,0,0,5)", "3F9DEE162ADB5B09")]
    [InlineData("=IRR({-100,\"a\",40,50})", "BFB0ADDF207B6185")] // text in an array is left out
    [InlineData("=MIRR({-100,-200},0.1,0.1)", "BFF0000000000000")] // nothing above 0: -1
    [InlineData("=MIRR({-100,200},-1,0.1)", "3FF0000000000000")]
    [InlineData("=MIRR({-100,-0,50},0.1,0.1)", "BFD2BEC333018864")] // -0 is discounted at the finance rate
    public void ExcelsRules_GiveItsDoubles(string formula, string bits)
    {
        var value = Evaluate(formula);
        Assert.Equal(ExcelValueKind.Number, value.Kind);
        Assert.Equal(bits, BitConverter.DoubleToInt64Bits(value.Number).ToString("X16"));
    }

    [Theory]
    [InlineData("=EXP(710)", ExcelError.Number)]          // overflow
    [InlineData("=TAN(100000000)", ExcelError.Number)]    // the tangent's argument past 2^26
    [InlineData("=SIN(1000000000)", ExcelError.Number)]   // half of it past 2^26
    [InlineData("=MOD(134217728,1)", ExcelError.Number)]  // a quotient of 2^27
    [InlineData("=MOD(1,0)", ExcelError.DivideByZero)]
    [InlineData("=TIME(-0.5,0,0)", ExcelError.Number)]    // any negative part
    [InlineData("=TIME(0,32767,32767)", ExcelError.Number)] // the minutes' carry wraps negative in 16 bits
    [InlineData("=DATE(2041,1,1)", ExcelError.Number)]
    [InlineData("=VAR(1)", ExcelError.DivideByZero)]
    [InlineData("=ASIN(1.5)", ExcelError.Number)]
    [InlineData("=ATAN2(0,0)", ExcelError.DivideByZero)]
    [InlineData("=LN(0)", ExcelError.Number)]
    [InlineData("=RATE(10,100,1000)", ExcelError.Number)] // no rate: 20 rounds without |f| <= 0.0001
    [InlineData("=RATE(10,-100,1000,0,0,-1)", ExcelError.Value)] // a guess of -1 or less
    [InlineData("=IRR({-100,30,40,50},-1)", ExcelError.Value)]
    [InlineData("=IRR({-100,30,40,50},10)", ExcelError.Number)]
    [InlineData("=IRR({-5000,1000,0,-50},0.2)", ExcelError.Number)] // the undivided sum tends to -5000, not 0
    [InlineData("=IRR({0,0,0})", ExcelError.Number)]       // f the same at both points, even after a nudge
    [InlineData("=MIRR({100,200},0.1,0.1)", ExcelError.DivideByZero)] // nothing at or below 0
    [InlineData("=MIRR({-100},0.1,0.1)", ExcelError.DivideByZero)] // the power 1/(n - 1)
    public void ExcelsRules_GiveItsErrors(string formula, ExcelError error)
    {
        var value = Evaluate(formula);
        Assert.Equal(ExcelValueKind.Error, value.Kind);
        Assert.Equal(error, value.Error);
    }

    [Theory]
    [InlineData("=EXP(-710)", 0)]                         // underflow is 0
    [InlineData("=SIN(1E-10)", 1E-10)]                    // below 2^-28 the sine is its argument
    [InlineData("=COS(1E-10)", 1)]
    [InlineData("=EXP(1E-17)", 1)]                        // below 2^-54 e^x is 1
    [InlineData("=SIGN(0)", 0)]
    [InlineData("=MOD(-7,3)", 2)]                         // the divisor's sign
    [InlineData("=MOD(7,-3)", -2)]
    [InlineData("=ACOS(-1)", Math.PI)]
    public void ExcelsRules_GiveItsNumbers(string formula, double expected)
        => Assert.Equal(ExcelValue.FromNumber(expected), Evaluate(formula));

    [Theory]
    [InlineData("=IRR(F1:F6)", "3FC93AEF9D472324")]
    [InlineData("=IRR(G1:G6)", "3FBDD3EF9D00A64A")]       // text, a blank and TRUE in the range are left out
    [InlineData("=IRR(H1:H4)", "#VALUE!")]                // any error among the values
    [InlineData("=IRR(J1)", "#NUM!")]
    [InlineData("=MIRR(F1:F6,0.1,0.12)", "3FC533AEDD374ED0")]
    [InlineData("=MIRR(G1:G6,0.1,0.12)", "3FBDFCD5B81E55D0")]
    [InlineData("=MIRR(H1:H4,0.1,0.1)", "#DIV/0!")]       // MIRR keeps the error
    public void Finance_OverRanges_IsExcels(string formula, string expected)
    {
        // Calc Finance: cash flows in F1:F6, text, a blank and TRUE in G1:G6, an error in H3, one value in J1.
        var document = ExcelDocument.CreateWorksheet();
        double[] flows = [-1000, 250, 300, 350, 400, 450];
        for (int i = 0; i < flows.Length; i++)
        {
            document.Cells[$"F{i + 1}"].SetNumber(flows[i]);
        }

        document.Cells["G1"].SetNumber(-500);
        document.Cells["G2"].SetText("x");
        document.Cells["G4"].SetNumber(200);
        document.Cells["G5"].SetBoolean(true);
        document.Cells["G6"].SetNumber(400);
        document.Cells["H1"].SetNumber(-100);
        document.Cells["H2"].SetNumber(50);
        document.Cells["H3"].SetFormula(ExcelFormula.Parse("=1/0"));
        document.Cells["H4"].SetNumber(70);
        document.Cells["J1"].SetNumber(-100);
        var calculator = new ExcelCalculator(document);
        calculator.Recalculate();
        Assert.True(calculator.TryEvaluate(ExcelFormula.Parse(formula, document), ExcelCellAddress.Parse("B1"), out var value));
        string shown = value.Kind == ExcelValueKind.Number ? BitConverter.DoubleToInt64Bits(value.Number).ToString("X16") : value.ToString();
        Assert.Equal(expected, shown);
    }

    [Theory]
    [InlineData("apple", "2")]           // text with no operator matches the start, without regard to case
    [InlineData("=apple", "1")]
    [InlineData("a*", "3")]              // * and ? are wildcards, and the pattern need only match the start
    [InlineData("*e", "4")]
    [InlineData("?pple", "2")]
    [InlineData(">a*", "5")]             // after <, >, <= or >= they are only characters
    [InlineData("<>apple", "4")]         // an empty record matches no text criterion
    [InlineData("=", "1")]               // "=" alone matches the empty record, "<>" alone the others
    [InlineData("<>", "5")]
    [InlineData(">", "0")]
    public void Database_TextCriteria_AreExcels(string criterion, string expected)
        => Assert.Equal(expected, DatabaseResult("=DCOUNT(A1:B7,,D1:D2)", "Name", criterion));

    [Theory]
    [InlineData("=DCOUNT(A1:B7,,D1:D2)", "Qty", ">5", "3")]
    [InlineData("=DCOUNT(A1:B7,,D1:D2)", "Qty", "> -1", "5")]     // the rest reads as a typed number does
    [InlineData("=DCOUNT(A1:B7,,D1:D2)", "Qty", ">$1,000", "1")]
    [InlineData("=DCOUNT(A1:B7,,D1:D2)", "Qty", ">5%", "4")]
    [InlineData("=DSUM(A1:B7,\"Qty\",D1:D2)", "Qty", ">5", "5017")]
    [InlineData("=DSUM(A1:B7,2,D1:D2)", "Qty", "<=5", "1.5")]
    [InlineData("=DSUM(A1:B7,2.9,D1:D2)", "Qty", "<=5", "1.5")]   // a field number is truncated
    [InlineData("=DSUM(A1:B7,0,D1:D2)", "Qty", "<=5", "#VALUE!")]
    [InlineData("=DSUM(A1:B7,\"Nope\",D1:D2)", "Qty", "<=5", "#VALUE!")]
    [InlineData("=DSUM(A1:B7,,D1:D2)", "Qty", "<=5", "#VALUE!")] // only DCOUNT counts records with no field
    [InlineData("=DMIN(A1:B7,2,D1:D2)", "Qty", ">99999", "0")]  // no numbers: as MIN of none
    [InlineData("=DAVERAGE(A1:B7,2,D1:D2)", "Qty", ">99999", "#DIV/0!")]
    [InlineData("=DSUM(A1:B7,2,D1:D2)", "Nope", "=B2>5", "5017")] // a computed criterion, written for the first record
    [InlineData("=DSUM(A1:B7,2,D1:D2)", "Nope", "=B3>5", "5005")] // moved down by each record's distance from it
    [InlineData("=DCOUNT(A1:B7,,D1:D2)", "Nope", "=B$2>5", "0")]
    [InlineData("=DCOUNT(A1:B7,,D1:D1)", "Qty", ">5", "#VALUE!")] // criteria with no row under the names
    public void Database_Criteria_AreExcels(string formula, string header, string criterion, string expected)
        => Assert.Equal(expected, DatabaseResult(formula, header, criterion));

    // A database in A1:B7 (Name, Qty) with an empty name in row 7, and one criterion under a header in D1:D2.
    private static string DatabaseResult(string formula, string header, string criterion)
    {
        var document = ExcelDocument.CreateWorksheet();
        document.Cells["A1"].SetText("Name");
        document.Cells["B1"].SetText("Qty");
        string[] names = ["apple", "APPLE pie", "Apricot", "cherry", "zebra"];
        double[] quantities = [5, 10, -3.5, 0, 5000, 7];
        for (int i = 0; i < quantities.Length; i++)
        {
            if (i < names.Length)
            {
                document.Cells[$"A{i + 2}"].SetText(names[i]);
            }

            document.Cells[$"B{i + 2}"].SetNumber(quantities[i]);
        }

        document.Cells["D1"].SetText(header);
        if (criterion.StartsWith("=B", StringComparison.Ordinal))
        {
            document.Cells["D2"].SetFormula(ExcelFormula.Parse(criterion));
        }
        else
        {
            document.Cells["D2"].SetText(criterion);
        }

        Assert.True(new ExcelCalculator(document).TryEvaluate(ExcelFormula.Parse(formula), ExcelCellAddress.Parse("F1"), out var value));
        return value.ToString();
    }

    [Theory]
    [InlineData("{=A1:A3*2}", "C1:C4", "2,4,6,#N/A")]              // each cell its element; past the end #N/A
    [InlineData("{=A1:A3*2}", "C1:D2", "2,2,4,4")]                 // a dimension of one repeats
    [InlineData("{=A1:A3+B1:B2}", "C1:C3", "11,22,#N/A")]
    [InlineData("{=SUM(A1:A3*B1:B3)}", "C1", "140")]               // array-class operands are worked out whole
    [InlineData("{=IF(A1:A3>1,\"y\",\"n\")}", "C1:C3", "n,y,y")]
    [InlineData("{=ROW(A1:A3)}", "C1:C3", "1,2,3")]
    [InlineData("{=TRANSPOSE(A1:A3)}", "C1:E1", "1,2,3")]
    [InlineData("{=LINEST(E1:E5)}", "C1:D2", "2.9,-0.7,2.9,-0.7")]
    [InlineData("{=TREND(E1:E5,,A1:A2)}", "C1", "#VALUE!")]
    [InlineData("{=TREND(E1:E5,E1:E5,D7:D8)}", "C1:C2", "#VALUE!,#VALUE!")] // one text x: the whole result in an array formula
    [InlineData("=TREND(E1:E5,E1:E5,D7:D8)", "C1", "#VALUE!")]
    [InlineData("=TREND(E1:E5,{1,2,3,4,5})", "C1", "#REF!")]        // x values of another shape
    [InlineData("=TREND(E1:E5,E1:E5,{8,\"a\"})", "C1", "8")]         // a normal formula works out only its first element
    [InlineData("=LINEST(E1:E5)", "C1", "2.9")]
    [InlineData("=INDEX(LINEST(E1:E5),2)", "C1", "-0.7")]
    [InlineData("=LINEST(5)", "C1", "#VALUE!")]
    [InlineData("=LINEST({5})", "C1", "#NUM!")]                     // one value: D is 0
    [InlineData("=LOGEST({1,-2,3})", "C1", "#NUM!")]
    [InlineData("=TRANSPOSE(A1:A3)", "C9", "#VALUE!")]              // a value-class range beside neither row nor column
    public void Arrays_AreExcels(string formula, string range, string expected)
    {
        // A1:A3 1, 2, 3; B1:B3 10, 20, 30; E1:E5 3, 5, 7, 10, 15 (m 2.9, b -0.7); D7 text.
        var document = ExcelDocument.CreateWorksheet();
        for (int i = 0; i < 3; i++)
        {
            document.Cells[$"A{i + 1}"].SetNumber(i + 1);
            document.Cells[$"B{i + 1}"].SetNumber(10 * (i + 1));
        }

        double[] ys = [3, 5, 7, 10, 15];
        for (int i = 0; i < ys.Length; i++)
        {
            document.Cells[$"E{i + 1}"].SetNumber(ys[i]);
        }

        document.Cells["D7"].SetText("a");
        document.Cells["D8"].SetNumber(8);
        var area = ExcelRange.Parse(range);
        if (formula.StartsWith('{'))
        {
            document.SetArrayFormula(area, formula[1..^1]);
        }
        else
        {
            document.Cells[area.FirstRow, area.FirstColumn].SetFormula(ExcelFormula.Parse(formula, document));
        }

        var calculator = new ExcelCalculator(document);
        var results = new List<string>();
        for (int r = area.FirstRow; r <= area.LastRow; r++)
        {
            for (int c = area.FirstColumn; c <= area.LastColumn; c++)
            {
                Assert.True(calculator.TryEvaluate(new ExcelCellAddress(r, c), out var value));
                results.Add(value.ToString());
            }
        }

        Assert.Equal(expected, string.Join(",", results));
    }

    [Theory]
    [InlineData("=Budget!A1*2", "10")]
    [InlineData("=SUM(Budget!A1:A3)", "15")]
    [InlineData("=Budget!Total+1", "8")]                            // a name looked up in the linked document
    [InlineData("=VLOOKUP(2,Budget!B1:C2,2)", "two")]
    [InlineData("=INDEX(Budget!A1:A3,3)", "3")]
    public void Links_ReadTheLinkedDocument(string formula, string expected)
    {
        // Budget: A1:A3 5, 7, 3; B1:C2 a lookup table; Total = $A$2. The calculator finds it through DocumentResolver.
        var budget = ExcelDocument.CreateWorksheet();
        budget.Cells["A1"].SetNumber(5);
        budget.Cells["A2"].SetNumber(7);
        budget.Cells["A3"].SetNumber(3);
        budget.Cells["B1"].SetNumber(1);
        budget.Cells["C1"].SetText("one");
        budget.Cells["B2"].SetNumber(2);
        budget.Cells["C2"].SetText("two");
        var total = new ExcelDefinedName("Total");
        total.SetDefinition("=$A$2", default, budget);
        budget.Names.Add(total);

        var document = ExcelDocument.CreateWorksheet();
        document.ExternalDocuments.Add(new ExcelExternalDocument("Budget") { Names = { "Total" } });
        var calculator = new ExcelCalculator(document) { DocumentResolver = name => name == "Budget" ? budget : null };
        Assert.True(calculator.TryEvaluate(ExcelFormula.Parse(formula, document), ExcelCellAddress.Parse("A1"), out var value));
        Assert.Equal(expected, value.ToString());

        // Without the document the formula keeps its saved result.
        Assert.False(new ExcelCalculator(document).TryEvaluate(ExcelFormula.Parse(formula, document), ExcelCellAddress.Parse("A1"), out _));
    }

    [Fact]
    public void FunctionMacros_RunAsExcelRunsThem()
    {
        // Macros: Sq at A1 (ARGUMENT x, x*x, RETURN), Typed at B1 (ARGUMENT n of type 1, RESULT 2, RETURN n+1), and
        // NoReturn at C1, which runs off the end.
        var macros = ExcelDocument.CreateMacroSheet();
        foreach (string argument in new[] { "x", "n" })
        {
            var name = new ExcelDefinedName(argument);
            name.SetDefinition("=#N/A", default, macros);
            macros.Names.Add(name);
        }

        foreach (var (name, cell) in new[] { ("Sq", "$A$1"), ("Typed", "$B$1"), ("NoReturn", "$C$1") })
        {
            var macro = new ExcelDefinedName(name) { MacroKind = ExcelMacroKind.Function };
            macro.SetDefinition("=" + cell, default, macros);
            macros.Names.Add(macro);
        }

        void Put(string address, string formula) => macros.Cells[address].SetFormula(ExcelFormula.Parse(formula, macros));
        Put("A1", "=ARGUMENT(\"x\")");
        Put("A2", "=x*x");
        Put("A4", "=RETURN(A2)");                                   // A3 is blank: passed over
        Put("B1", "=ARGUMENT(\"n\",1)");
        Put("B2", "=RESULT(2)");
        Put("B3", "=RETURN(n+1)");
        Put("C1", "=ARGUMENT(\"x\")");

        var sheet = ExcelDocument.CreateWorksheet();
        sheet.ExternalDocuments.Add(new ExcelExternalDocument("Macros") { Names = { "NoReturn", "Sq", "Typed" } });
        var calculator = new ExcelCalculator(sheet) { DocumentResolver = name => name == "Macros" ? macros : null };
        string Evaluate(string formula)
        {
            Assert.True(calculator.TryEvaluate(ExcelFormula.Parse(formula, sheet), ExcelCellAddress.Parse("D1"), out var value));
            return value.ToString();
        }

        Assert.Equal("16", Evaluate("=Macros!Sq(4)"));
        Assert.Equal("16", Evaluate("=Macros!$A$2"));                 // the macro's cells keep their values
        Assert.Equal("#N/A", Evaluate("=Macros!Sq()"));              // a missing argument is #N/A
        Assert.Equal("6", Evaluate("=Macros!Typed(\"5\")"));         // type 1 turns "5" into 5; RESULT 2 makes 6 text
        Assert.Equal("#VALUE!", Evaluate("=Macros!Typed(\"abc\")"));
        Assert.Equal("#N/A", Evaluate("=Macros!NoReturn(1)"));        // no RETURN before the last row
        Assert.Equal(ExcelValueKind.Text, calculator.TryEvaluate(ExcelFormula.Parse("=Macros!Typed(1)", sheet), default, out var text) ? text.Kind : default);
    }

    [Theory]
    [InlineData("=SUM(OFFSET(Z1:Z2,v,0))", "2", "7")]               // OFFSET moves a range
    [InlineData("=SUM(OFFSET(Z1:Z2,v,0))", "-1", "#REF!")]           // past the sheet's edge
    [InlineData("=SUM(ABSREF(\"R[1]C:R[2]C\",Z1))", "0", "5")]
    [InlineData("=RELREF(Z3:Z4,Z1)", "0", "R[2]C:R[3]C")]
    [InlineData("=DEREF(Z2)+v", "1", "3")]
    [InlineData("=GET.FORMULA(Z6)", "0", "=R[-5]C+R2C26")]           // R1C1, relative to the cell
    [InlineData("=GET.FORMULA(Z7)", "0", "hello")]
    [InlineData("=GET.NAME(\"v\")", "7", "=7")]                       // the value ARGUMENT bound
    [InlineData("=ROW(CALLER())*1000+COLUMN(CALLER())", "0", "4005")] // the calling cell, E4
    public void MacroFunctions_InFunctionMacros_AreExcels(string body, string argument, string expected)
    {
        // A macro sheet with Z1:Z5 1–5, Z6 =Z1+$Z$2 and Z7 hello; Fn at C1 is ARGUMENT("v") then RETURN(body).
        var macros = ExcelDocument.CreateMacroSheet();
        var v = new ExcelDefinedName("v");
        v.SetDefinition("=#N/A", default, macros);
        macros.Names.Add(v);
        var fn = new ExcelDefinedName("Fn") { MacroKind = ExcelMacroKind.Function };
        fn.SetDefinition("=$C$1", default, macros);
        macros.Names.Add(fn);
        for (int i = 0; i < 5; i++)
        {
            macros.Cells[$"Z{i + 1}"].SetNumber(i + 1);
        }

        macros.Cells["Z6"].SetFormula(ExcelFormula.Parse("=Z1+$Z$2", macros));
        macros.Cells["Z7"].SetText("hello");
        macros.Cells["C1"].SetFormula(ExcelFormula.Parse("=ARGUMENT(\"v\")", macros));
        macros.Cells["C2"].SetFormula(ExcelFormula.Parse("=RETURN(" + body[1..] + ")", macros));

        var sheet = ExcelDocument.CreateWorksheet();
        sheet.ExternalDocuments.Add(new ExcelExternalDocument("Macros") { Names = { "Fn" } });
        var calculator = new ExcelCalculator(sheet) { DocumentResolver = name => name == "Macros" ? macros : null };
        Assert.True(calculator.TryEvaluate(ExcelFormula.Parse($"=Macros!Fn({argument})", sheet), ExcelCellAddress.Parse("E4"), out var value));
        Assert.Equal(expected, value.ToString());
    }

    [Fact]
    public void SetValue_KeepsTheValueForLaterCalls()
    {
        // Set: SET.VALUE(Y1,v*10) then RETURN(Y1); Peek: RETURN(Y1). Excel's cells keep a set value between calls.
        var macros = ExcelDocument.CreateMacroSheet();
        var v = new ExcelDefinedName("v");
        v.SetDefinition("=#N/A", default, macros);
        macros.Names.Add(v);
        foreach (var (name, cell) in new[] { ("Peek", "$D$1"), ("Set", "$C$1") })
        {
            var macro = new ExcelDefinedName(name) { MacroKind = ExcelMacroKind.Function };
            macro.SetDefinition("=" + cell, default, macros);
            macros.Names.Add(macro);
        }

        macros.Cells["Y1"].SetNumber(100);
        macros.Cells["C1"].SetFormula(ExcelFormula.Parse("=ARGUMENT(\"v\")", macros));
        macros.Cells["C2"].SetFormula(ExcelFormula.Parse("=SET.VALUE(Y1,v*10)", macros));
        macros.Cells["C3"].SetFormula(ExcelFormula.Parse("=RETURN(Y1+0)", macros));
        macros.Cells["D1"].SetFormula(ExcelFormula.Parse("=RETURN(Y1)", macros));

        var sheet = ExcelDocument.CreateWorksheet();
        sheet.ExternalDocuments.Add(new ExcelExternalDocument("Macros") { Names = { "Peek", "Set" } });
        var calculator = new ExcelCalculator(sheet) { DocumentResolver = name => name == "Macros" ? macros : null };
        string Evaluate(string formula)
        {
            Assert.True(calculator.TryEvaluate(ExcelFormula.Parse(formula, sheet), default, out var value));
            return value.ToString();
        }

        Assert.Equal("100", Evaluate("=Macros!Peek()"));
        Assert.Equal("40", Evaluate("=Macros!Set(4)"));
        Assert.Equal("40", Evaluate("=Macros!Peek()"));
        Assert.Equal(ExcelValue.FromNumber(100), macros.Cells["Y1"].Value);          // the document itself is not changed
    }

    [Theory]
    [InlineData("=IF(TRUE,1,RAND())", "1")]
    [InlineData("=IF(FALSE,RAND(),2)", "2")]
    [InlineData("=IF(FALSE,RAND())", "FALSE")]
    [InlineData("=IF(1=1,IF(FALSE,RAND(),3),RAND())", "3")]
    public void If_WorksOutOnlyTheBranchItTakes(string formula, string expected)
    {
        // Excel's IF jumps past the branch it does not take (spec §15.2), so a RAND there does not move the generator.
        var calculator = new ExcelCalculator(ExcelDocument.CreateWorksheet());
        Assert.True(calculator.TryEvaluate(ExcelFormula.Parse(formula), default, out var value));
        Assert.Equal(expected, value.ToString());
        Assert.Equal(1, calculator.RandomSeed);
    }

    [Theory]
    [InlineData("=A2+1", "7FF0000000000000")]          // +inf + 1 is +inf: the addition returns it unpacked
    [InlineData("=A1+1", "FFF8000000000000")]          // a NaN + 1 is the same NaN
    [InlineData("=A3-1", "FFF0000000000000")]
    [InlineData("=A2-A2", "0000000000000000")]         // inf - inf is 0
    [InlineData("=A2*0.5", "7FE0000000000000")]        // inf * 0.5 is 2^1023
    [InlineData("=A2*0", "0000000000000000")]          // a zero operand gives 0
    [InlineData("=A2*1", "#NUM!")]                     // the product's exponent field is 0x7FF
    [InlineData("=A1*1", "#NUM!")]
    [InlineData("=A2+1E300", "#NUM!")]                 // not dwarfed: added and packed
    [InlineData("=1/A2", "0000000000000000")]          // 2^-1024 is below the range: 0
    [InlineData("=A2/A2", "3FF0000000000000")]
    [InlineData("=A2/0", "#DIV/0!")]
    public void Arithmetic_OnInfinitiesAndNaNs_ReadsTheExponentAsANumber(string formula, string expected)
    {
        // Excel's floating point (CODE 1 in 1.00) reads an exponent field of 0x7FF as a number and checks the range only
        // when it packs a result. NaN Cells holds a NaN in A1 and A4 and +inf and -inf in A2 and A3.
        var document = TestData.Load("Excel 1.00/NaN Cells");
        Assert.True(new ExcelCalculator(document).TryEvaluate(ExcelFormula.Parse(formula, document), ExcelCellAddress.Parse("H1"), out var value));
        Assert.Equal(expected, value.Kind == ExcelValueKind.Error ? value.ToString() : BitConverter.DoubleToInt64Bits(value.Number).ToString("X16"));
    }

    [Theory]
    [InlineData("0", "0000000000000000")]
    [InlineData("-0", "0000000000000000")]                         // as text: xUnit takes 0.0 and -0.0 as the same
    [InlineData("1.5", "BFF8000000000000")]
    [InlineData("-2", "4000000000000000")]
    public void UnaryMinus_NeverGivesNegativeZero(string text, string bits)
    {
        double operand = double.Parse(text, System.Globalization.CultureInfo.InvariantCulture);
        // Excel's negation flips the sign only when the top 16 bits are not 0 (CODE 1 0x22fe in 1.00).
        var document = ExcelDocument.CreateWorksheet();
        document.Cells["A1"].SetNumber(operand);
        Assert.True(new ExcelCalculator(document).TryEvaluate(ExcelFormula.Parse("=-A1"), ExcelCellAddress.Parse("B1"), out var value));
        Assert.Equal(bits, BitConverter.DoubleToInt64Bits(value.Number).ToString("X16"));
    }

    [Theory]
    [InlineData("=D1 E1", "#NULL!")]                      // the compiler's memory error (27) for no cells
    [InlineData("=SUM(D1:E2 D2:E3)", "9")]                // the shared cells, D2 and E2
    [InlineData("=D1:E2 D2:E3", "#VALUE!")]               // two cells beside neither the formula's row nor column
    [InlineData("=ISERROR(D1 E1)", "TRUE")]
    [InlineData("=SUM(D1:E1 E1:E2)", "7")]
    public void Intersections_AreExcels(string formula, string expected)
    {
        // Calc Intersections: D1 5, E1 7, D2 9, the formulas in column B (Excel 1.00 and 1.03 agree).
        var document = ExcelDocument.CreateWorksheet();
        document.Cells["D1"].SetNumber(5);
        document.Cells["E1"].SetNumber(7);
        document.Cells["D2"].SetNumber(9);
        var cell = ExcelCellAddress.Parse("B4");
        Assert.True(new ExcelCalculator(document).TryEvaluate(ExcelFormula.Parse(formula, document), cell, out var value));
        Assert.Equal(expected, value.ToString());
    }

    [Theory]
    [InlineData("=TEXT(1,\"General\")", "#VALUE!")]               // TEXT compiles without General (07.09 with g0826 set)
    [InlineData("=TEXT(1,\"General;\")", "#VALUE!")]
    [InlineData("=TEXT(1,\"0*-\")", "#VALUE!")]                    // nor a fill
    [InlineData("=TEXT(50039,\"m/d/yy\")", "#VALUE!")]             // past 2^32 seconds, a date Excel cannot show
    [InlineData("=TEXT(49710,\"m/d/yy h:mm:ss\")", "2/6/40 0:00:00")]
    [InlineData("=TEXT(-49709,\"m/d/yy h:mm:ss\")", "-2/5/40 0:00:00")] // a negative date is its magnitude, signed
    [InlineData("=TEXT(1E+300,\"0\")", "#VALUE!")]                // past 255 characters
    [InlineData("=TEXT(1234.567,\"#,##0.00\")", "1,234.57")]
    [InlineData("=TEXT(-1,\"\")", "-")]                            // the sign before an empty section
    public void Text_FollowsExcelsRules(string formula, string expected)
    {
        // TEXT (43.00 in Excel 1.00), as the TEXT samples recorded it (docs/Calculation.md).
        var value = Evaluate(formula);
        Assert.Equal(expected, value.Kind == ExcelValueKind.Text ? value.Text : value.ToString());
    }

    [Fact]
    public void MemoryArea_IsTakenFromItsStoredAreas()
    {
        // Recalculated: =A1 B1 saved with a memory-area token (26) whose stored list is empty. Excel 1.03 recalculated it
        // from that list, not from the intersection after it, and an empty list as a value is #VALUE! (spec §15.2).
        var document = TestData.Load("Recalculated");
        Assert.True(new ExcelCalculator(document, ExcelVersion.Excel103).TryEvaluate(ExcelCellAddress.Parse("B7"), out var value));
        Assert.Equal(ExcelValue.FromError(ExcelError.Value), value);
    }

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

    // A long lookup vector is searched by halves, which must find what Excel's pass over every cell finds: the last
    // value of the looked-up type not greater than it, before the first greater one, whether or not the vector is
    // sorted, with other types and empty cells passed over; and the search must see a cell changed since the last.
    [Fact]
    public void LongLookups_FindWhatAPassOverEveryCellFinds()
    {
        const int Length = 200;
        var random = new Random(31);
        var document = ExcelDocument.CreateWorksheet();
        var calculator = new ExcelCalculator(document);
        string[] texts = ["apple", "Banana", "cherry", "DATE", "elder", "fig", "grape", "Kiwi", "lime", "mango", "café"];
        var values = new object?[Length];
        void Put(int i, object? value)
        {
            values[i] = value;
            var cell = document.Cells[i, 0];
            switch (value)
            {
                case double number: cell.SetNumber(number); break;
                case string text: cell.SetText(text); break;
                case bool logical: cell.SetBoolean(logical); break;
                default: cell.Clear(); break;
            }

            document.Cells[Length + 2, i].SetNumber(i + 1);
            switch (value)
            {
                case double number: document.Cells[Length + 1, i].SetNumber(number); break;
                case string text: document.Cells[Length + 1, i].SetText(text); break;
                case bool logical: document.Cells[Length + 1, i].SetBoolean(logical); break;
                default: document.Cells[Length + 1, i].Clear(); break;
            }
        }

        object? RandomValue(int i) => random.Next(10) switch
        {
            < 5 => i * 0.5 + random.Next(-20, 20),      // mostly rising, with dips
            < 7 => texts[random.Next(texts.Length - 1)], // ASCII text, so the halves can be searched
            8 => random.Next(2) == 0,
            _ => null,
        };

        for (int i = 0; i < Length; i++)
        {
            Put(i, RandomValue(i));
            document.Cells[i, 1].SetNumber(i + 1);
        }

        for (int round = 0; round < 3; round++)
        {
            foreach (object lookup in new object[] { -30.0, 0.0, 12.5, 49.0, 120.0, "a", "c", "Fig", "zzz", false, true })
            {
                string literal = lookup switch
                {
                    double number => number.ToString(CultureInfo.InvariantCulture),
                    string text => $"\"{text}\"",
                    _ => (bool)lookup ? "TRUE" : "FALSE",
                };

                int expected = -1;
                for (int i = 0; i < Length; i++)
                {
                    if (values[i] is not { } candidate || candidate.GetType() != lookup.GetType())
                    {
                        continue;
                    }

                    int order = candidate switch
                    {
                        double number => number.CompareTo((double)lookup),
                        string text => string.Compare(text.ToUpperInvariant(), ((string)lookup).ToUpperInvariant(), StringComparison.Ordinal),
                        _ => ((bool)candidate).CompareTo((bool)lookup),
                    };

                    if (order > 0)
                    {
                        break;
                    }

                    expected = i;
                }

                var want = expected < 0 ? ExcelValue.FromError(ExcelError.NotAvailable) : ExcelValue.FromNumber(expected + 1);
                foreach (string formula in new[]
                {
                    $"=VLOOKUP({literal},$A$1:$B${Length},2)",
                    $"=LOOKUP({literal},$A$1:$A${Length},$B$1:$B${Length})",
                    $"=HLOOKUP({literal},$A${Length + 2}:$GR${Length + 3},2)",
                })
                {
                    Assert.True(calculator.TryEvaluate(ExcelFormula.Parse(formula), new ExcelCellAddress(0, 5), out var value), formula);
                    Assert.True(want.Equals(value), $"round {round}: {formula} gave {value}, Excel {want}");
                }
            }

            // Change some cells, so the next round searches what they hold now.
            for (int k = 0; k < 20; k++)
            {
                int i = random.Next(Length);
                Put(i, RandomValue(i));
            }
        }
    }

    // A function reading its arguments can meet a formula not yet worked out, and work it out first; that formula's own
    // functions must not disturb the numbers the first has collected (C1 read 93 when A2's SUM shared its lists).
    [Theory]
    [InlineData("=SUM(A1:A3)", 34)]
    [InlineData("=SUM(A1,A2,A3)", 34)]
    [InlineData("=MAX(A1:A3)+COUNT(A1:A3)", 33)]
    [InlineData("=AVERAGE(A1:A3)*3", 34)]
    [InlineData("=MIN(A1:A3)+3", 4)]
    [InlineData("=NPV(0,A1:A3)", 34)]
    public void Functions_ReadingAFormulaNotYetWorkedOut_KeepTheirValues(string formula, double expected)
    {
        var document = ExcelDocument.CreateWorksheet();
        document.Cells["A1"].SetNumber(1);
        document.Cells["A2"].SetFormula(ExcelFormula.Parse("=SUM(B1:B2)+COUNT(B1:B2)-2"));
        document.Cells["A3"].SetNumber(3);
        document.Cells["B1"].SetNumber(10);
        document.Cells["B2"].SetNumber(20);
        document.Cells["C1"].SetFormula(ExcelFormula.Parse(formula));
        new ExcelCalculator(document).Recalculate();
        Assert.Equal(ExcelValue.FromNumber(expected), document.Cells["C1"].Value);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Recalculate_FollowsALongChain(bool changed)
    {
        // Each formula refers to the one below it, so working out A1 goes as deep as the column is long.
        const int Rows = 12_000;
        var document = ExcelDocument.CreateWorksheet();
        for (int row = 0; row < Rows; row++)
        {
            document.Cells[row, 0].SetFormula(ExcelFormula.Parse($"=A{row + 2}+1", document));
        }

        document.Cells[Rows, 0].SetNumber(1);
        document.Cells["C1"].SetNumber(5);
        document.Cells["B2"].SetNumber(3);
        document.Cells["C1"].SetFormula(ExcelFormula.Parse("=A1", document));
        document.SetTable(ExcelRange.Parse("C2:C2"), null, new ExcelCellAddress(Rows, 0));

        Exception? error = null;
        var thread = new Thread(
            () => error = Record.Exception(() =>
            {
                var calculator = new ExcelCalculator(document);
                _ = changed ? calculator.Recalculate([new ExcelCellAddress(Rows, 0)]) : calculator.Recalculate();
            }),
            1024 * 1024);
        thread.Start();
        thread.Join();
        Assert.Null(error);
        Assert.Equal(Rows + 1, document.Cells["A1"].Value.Number);

        // The table works the chain out afresh with 3 in the last cell.
        Assert.Equal(Rows + 3, document.Cells["C2"].Value.Number);
    }

    [Fact]
    public void NaNRounding_MatchesExcel()
    {
        // Excel 1.00 rounded infinities and NaNs a file holds, whose decimal form reads the exponent field 0x7FF as a
        // number, and gave #VALUE! for their text in a format.
        var document = TestData.Load("Excel 1.00/NaN Rounding");
        var calculator = new ExcelCalculator(document);
        int compared = 0;
        for (int row = 10; row < 14; row++)
        {
            for (int column = 0; column < 15; column++)
            {
                var cell = document.Cells[row, column];
                Assert.True(calculator.TryEvaluate(new ExcelCellAddress(row, column), out var value));
                string formula = cell.Formula!.ToText(document);
                Assert.True(Bits(cell.Value) == Bits(value), $"{formula}: {Bits(cell.Value)}, {Bits(value)}");
                compared++;
            }
        }

        Assert.Equal(60, compared);

        static string Bits(ExcelValue value)
            => value.Kind == ExcelValueKind.Number ? BitConverter.DoubleToInt64Bits(value.Number).ToString("X16") : value.ToString();
    }

    [Fact]
    public void AreasPastTheLastCell_TakeNoMemory()
    {
        var document = ExcelDocument.CreateWorksheet();
        document.Cells["A1"].SetNumber(2);
        document.Cells["B1"].SetFormula(ExcelFormula.Parse("=SUM(A1:A16384,D1:IV16384)", document));
        var calculator = new ExcelCalculator(document);
        var address = new ExcelCellAddress(0, 1);
        Assert.True(calculator.TryEvaluate(address, out var value));
        Assert.Equal(2, value.Number);
        Assert.True(TestData.LeastAllocated(() => calculator.TryEvaluate(address, out _)) < 10_000);
    }
}
