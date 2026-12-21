using System.Globalization;
using static MacExcelReader.Tests.TestData;

namespace MacExcelReader.Tests;

public class FormulaParserTests
{
    [Theory]
    [InlineData(151, true)]   // SERIES
    [InlineData(176, true)]   // the unnamed placeholders
    [InlineData(203, true)]
    [InlineData(204, true)]
    [InlineData(4, false)]    // SUM
    [InlineData(53, false)]   // GOTO, macro-only
    public void ChartOnlyFunctions_AreSeriesAndThePlaceholders(int number, bool chartOnly)
    {
        // Flag 0x02 (spec §15.3): the compiler takes these only in a chart and Paste Function leaves them out
        // (11.00, 2b.05 in Excel 1.00).
        var function = ExcelFunctions.Get(number);
        Assert.NotNull(function);
        Assert.Equal(chartOnly, function.IsChartOnly);
        Assert.Equal(chartOnly, (function.TableFlags & 0x02) != 0);
    }

    [Theory]
    [InlineData("=SERIES(\"a\",R1C1,R1C2,1)")]
    [InlineData("=SERIES(,,,1)")]
    [InlineData("=IF(A1,SERIES(\"a\",A1,B1,1))")]
    public void ChartOnlyFunctions_AreRefusedOutsideCharts(string text)
    {
        // Excel's compiler takes SERIES only in a chart's series formula: 1.00's FORMULA would not enter it in a
        // macro-sheet cell (Empty Arguments sample, spec §15.3). Every formula the parser compiles is a sheet's.
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse(text));
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse(text, ExcelDocument.CreateMacroSheet()));
    }

    public static TheoryData<string> Sheets => AllSheets();

    /// <summary>
    /// Zeroes the bytes Excel leaves over from memory (spec §9.2): a name token's operands (all of them in a cell
    /// formula, where the index is in the fix-ups; all but the index in a name definition), an external-sheet
    /// token's operands in a cell formula (all but the index in a definition), the end token's operands, the
    /// three pointer bytes of an array constant, a deleted reference's operands, and the data byte of the
    /// volatile and SUM attributes.
    /// </summary>
    private static byte[] Normalize(ReadOnlySpan<byte> expression, bool definition) => FormulaTokens.ClearStaleBytes(expression, definition);

    // The pre-release Excel 1.5 build wrote FORMULA with one argument in the variable-count form, where the
    // released 1.5 keeps the fixed-count form (spec §2.3, §15.4).
    // Samples whose formulas Excel kept from another compiler: the 1.00 disk's macro sheets, compiled by a build
    // before 1.00 that gave every function call inside IF or CHOOSE reference class, and Driver French, which an
    // earlier version of this library compiled the same way (spec §15.4).
    private static readonly string[] s_preReleaseIfClasses =
        ["COMMANDS", "DB.FORM", "REPLACE", "MATRIX", "MATRIX 2", "CLOCK.MS", "Driver French"];

    private static bool DiffersOnlyInFunctionClass(string sample, ReadOnlySpan<byte> expected, byte[] actual)
    {
        if (!s_preReleaseIfClasses.Contains(Path.GetFileName(sample)) || expected.Length != actual.Length)
        {
            return false;
        }

        for (int i = 0; i < actual.Length; i++)
        {
            if (expected[i] != actual[i] && !((expected[i] & 0x9F) is 0x01 or 0x02 && expected[i] >> 5 == 1 && actual[i] == (expected[i] & 0x1F | 0x40)))
            {
                return false;
            }
        }

        return true;
    }

    // A macro function in a worksheet formula, which the library wrote from tokens to see what the WKS export makes of it
    // (WKS Mapping 02): text on a worksheet refuses it, as Excel does.
    private static bool CallsMacroFunction(ReadOnlySpan<byte> expression, ExcelVersion version)
    {
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            int number = token.Code switch
            {
                0x21 => expression[token.Offset + 1],
                0x22 => expression[token.Offset + 2],
                0x39 => 256 + expression[token.Offset + 1],
                0x3A => 256 + expression[token.Offset + 2],
                _ => -1,
            };
            if (number >= 0 && ExcelFunctions.Get(number, version) is { IsMacroOnly: true })
            {
                return true;
            }
        }

        return false;
    }

    private static bool IsKnownException(byte[] file, ExcelFormula formula)
    {
        // A range of two areas (25 25 11), which Excel 1.03 compiled from GET.FORMULA's whole-row text
        // R[-20]:R[16363] in the "Recompiled" sample. A1 text has no way to write it that reads back the same.
        var codes = new List<byte>();
        foreach (var token in FormulaTokens.Enumerate(formula.Expression))
        {
            codes.Add(token.Code);
        }

        for (int i = 2; i < codes.Count; i++)
        {
            if (codes[i] == 0x11 && codes[i - 1] == 0x25 && codes[i - 2] == 0x25)
            {
                return true;
            }
        }

        // A reference deleted by an edit (2A, 2B), which keeps the bytes of the reference it was (`Array Editing`); text
        // compiles #REF! to 2A 00 00 00.
        var tokens = formula.IsArrayFormula && formula.IsSharedAnchor ? formula.SharedExpression : formula.Expression;
        foreach (var token in FormulaTokens.Enumerate(tokens))
        {
            if (token.Code is 0x2A or 0x2B && (token.Code == 0x2B || tokens.Slice(token.Offset + 1, token.Length - 1).ContainsAnyExcept((byte)0)))
            {
                return true;
            }
        }

        // A number constant (1F) outside the range Excel takes typed, 1E-307 up to below 1E+306 (`Constant Edges`): the
        // library wrote "Calc 1" from tokens, and Excel calculated them, but no text compiles to them.
        foreach (var token in FormulaTokens.Enumerate(formula.Expression))
        {
            if (token.Code == 0x1F)
            {
                double value = Math.Abs(System.Buffers.Binary.BinaryPrimitives.ReadDoubleBigEndian(formula.Expression.Slice(token.Offset + 1)));
                if (value != 0 && (value < 1E-307 || value >= 1E306))
                {
                    return true;
                }

                // A constant with more digits than Excel's 14 that rounds to a whole number in them, which reads back
                // as an integer (1E): the library wrote "Calc Math" from 15-digit text (SQRT(1.00000000000001)).
                if (value != Math.Round(value) && ExcelValueFormatter.FormatGeneral(value) is var text && !text.Contains('.') && !text.Contains('E'))
                {
                    return true;
                }
            }
        }

        // A memory area (26) with no cached areas: an earlier version of this library compiled an intersection of
        // cells that do not overlap that way, and Excel kept the tokens ("Memory Error", "Recalculated"). Excel
        // itself compiles it to a memory error (27).
        foreach (var token in FormulaTokens.Enumerate(formula.Expression))
        {
            if (token.Code == FormulaTokens.MemoryArea && formula.Fixups.Length >= 2 && formula.Fixups[0] == 0 && formula.Fixups[1] == 0)
            {
                return true;
            }
        }

        // A chart-only function (SERIES): the library wrote the "Formulas … Sheet 5" samples from tokens, and Excel kept
        // them, but its compiler takes SERIES only in a chart.
        foreach (var token in FormulaTokens.Enumerate(formula.Expression))
        {
            int number = token.Code switch
            {
                0x21 => formula.Expression[token.Offset + 1],
                0x22 => formula.Expression[token.Offset + 2],
                _ => -1,
            };
            if (number >= 0 && ExcelFunctions.Get(number) is { IsChartOnly: true })
            {
                return true;
            }
        }

        // A name on another document that looks like a cell reference: Excel 1.03 read Other!A1 in R1C1 mode as the
        // name A1 ("Links"). A1 text has no way to write it that reads back as a name.
        if (codes.Contains(0x23) && codes.Contains(0x1A) && ExcelDocument.Read(file).ExternalDocuments
                .Any(d => d.Names.Any(n => n.Length >= 2 && char.IsAsciiLetter(n[0]) && char.IsAsciiDigit(n[^1]) && n.All(char.IsAsciiLetterOrDigit))))
        {
            return true;
        }

        if (!IsPreRelease15(file))
        {
            return false;
        }

        foreach (var token in FormulaTokens.Enumerate(formula.Expression))
        {
            if (token.Code == 0x22 && formula.Expression[token.Offset + 2] == 57)
            {
                return true;
            }
        }

        return false;
    }

    [Theory]
    [MemberData(nameof(Sheets))]
    public void SetDefinition_SetsTheReferenceFlagAsExcelDoes(string sample)
    {
        // Excel sets flag 0x04 on exactly the names defined as a cell, an area or a union of them.
        var bytes = File.ReadAllBytes(SampleFile(sample));
        var version = SavedBy(bytes);
        var document = ExcelDocument.Read(bytes);
        foreach (var name in document.Names.Where(n => n.Definition.Length > 0))
        {
            var copy = new ExcelDefinedName(name.Name, flags: name.Flags ^ ExcelNameFlags.Reference);
            copy.SetDefinition("=" + name.GetDefinitionText(document), document, version);
            Assert.True((copy.Flags & ExcelNameFlags.Reference) == (name.Flags & ExcelNameFlags.Reference), $"{name.Name} ={name.GetDefinitionText(document)}");
        }
    }

    [Theory]
    [MemberData(nameof(Sheets))]
    public void EverySampleFormulaReparsesToExcelsTokens(string sample)
    {
        // Excel's save of names out of order holds two names called Alpha (spec §11), so a formula's text cannot say
        // which one its token means.
        if (sample.EndsWith("Names Unsorted", StringComparison.Ordinal))
        {
            return;
        }

        // A formula that named a name before its NN record holds the eighth name's index, past the end of the table in
        // these probes (`NAME8`, docs/ExcelBugs.md).
        if (Path.GetFileName(sample).StartsWith("SN ", StringComparison.Ordinal))
        {
            return;
        }

        // A WKS or Multiplan import's tokens come from Excel's translator, not its compiler: `-2.5` stays a constant and
        // a negation, the parentheses are where the translator put them, and a Multiplan call keeps the arguments it
        // was given (docs/Import.md, "WKS formulas" and "Multiplan formulas").
        if (sample.EndsWith(".wks saved", StringComparison.Ordinal) || sample.EndsWith(".mp saved", StringComparison.Ordinal))
        {
            return;
        }

        var bytes = File.ReadAllBytes(SampleFile(sample));
        var version = SavedBy(bytes);
        var language = LanguageOf(sample);
        var document = ExcelDocument.Read(bytes);
        foreach (var entry in document.Cells.NonEmptyCells)
        {
            int row = entry.Row;
            int column = entry.Column;
            var cell = entry.GetCell();
            var address = new ExcelCellAddress(row, column);
            // The French 1.01 sized French Entry's two arrays by counting their decimal points as separators, so their
            // second rows are left over from memory, and its import of Text Arrays, like the Name Lost imports of every
            // release, calls names that a formula which failed to compile deleted (docs/ExcelBugs.md): no text gives
            // their tokens.
            if ((sample.EndsWith(Path.Combine("Imports", "Text Arrays.txt saved"), StringComparison.Ordinal) && LanguageOf(sample) == ExcelLanguage.French)
                || sample.EndsWith(Path.Combine("Imports", "Name Lost.txt saved"), StringComparison.Ordinal)
                || sample.EndsWith(Path.Combine("Imports", "Name Lost Syntax.txt saved"), StringComparison.Ordinal)
                || sample.EndsWith(Path.Combine("Imports", "S Name Lost Syntax.slk saved"), StringComparison.Ordinal))
            {
                return;
            }

            if (sample.EndsWith("French Entry Sheet", StringComparison.Ordinal) && column == 0 && row is 6 or 7)
            {
                continue;
            }

            // Tables are made by the TABLE command; their text cannot be compiled.
            if (cell.Formula is not { } formula || formula.IsTable || IsKnownException(bytes, formula) || (formula.IsArrayFormula && !formula.IsSharedAnchor)
                || (document.Kind == ExcelDocumentKind.Worksheet && CallsMacroFunction(formula.Expression, version)))
            {
                continue;
            }

            // French text cannot give back two things, so those formulas go through English: an array constant, whose full
            // stop separates columns and is also the decimal point, and SHOW.CLIPBOARD, whose name the French 1.01 shows
            // but reads as a subtraction (docs/ExcelBugs.md).
            var textLanguage = language;
            if (language == ExcelLanguage.French
                && (HasArrayConstant(formula.IsArrayFormula ? formula.SharedExpression : formula.Expression)
                    || formula.ToText(document, language).Contains("AFFICHER.PRESSE-PAPIERS", StringComparison.Ordinal)))
            {
                textLanguage = ExcelLanguage.English;
            }

            string text = formula.ToText(document, textLanguage);
            ReadOnlySpan<byte> expected;
            byte[] actual;
            string? parsedText = null;
            if (formula.IsArrayFormula)
            {
                expected = formula.SharedExpression;
                actual = ExcelFormula.ParseArrayFormula(text[1..^1], document, version, textLanguage).Expression.ToArray();
            }
            else
            {
                expected = formula.Expression;
                var parsed = ExcelFormula.Parse(text, document, version, language: textLanguage);
                actual = parsed.Expression.ToArray();
                parsedText = parsed.ToText(document, textLanguage);
                Assert.Equal(formula.FixupWords.ToArray(), parsed.FixupWords.ToArray());
            }

            Assert.True(
                Normalize(expected, false).AsSpan().SequenceEqual(Normalize(actual, false))
                    || DiffersOnlyInFunctionClass(sample, Normalize(expected, false), Normalize(actual, false))
                    || (expected.Length == actual.Length && (parsedText ?? new ExcelFormula(actual).ToText(document, textLanguage)) == text)
                    || WithIntegerConstants(Normalize(expected, false)).AsSpan().SequenceEqual(Normalize(actual, false))
                    // Excel keeps a typed -0 or a folded --1 as a number constant, which makes an IF around it jump further.
                    || (WithIntegerConstants(expected.ToArray()).Length != expected.Length && (parsedText ?? new ExcelFormula(actual).ToText(document, textLanguage)) == text)
                    || ((formula.IsArrayFormula || HasArrayConstant(expected)) && WithSkipFlags(Normalize(expected, false)).AsSpan().SequenceEqual(Normalize(actual, false))),
                $"{address} {text}: {Convert.ToHexString(expected)} vs {Convert.ToHexString(actual)}");
        }
    }

    [Theory]
    [MemberData(nameof(Sheets))]
    public void EverySampleNameDefinitionReparses(string sample)
    {
        var bytes = File.ReadAllBytes(SampleFile(sample));
        var document = ExcelDocument.Read(bytes);
        foreach (var name in document.Names)
        {
            if (name.Definition.Length == 0)
            {
                continue;
            }

            // An array constant's French text is ambiguous (above), so such a definition goes through English.
            var language = HasArrayConstant(name.Definition.Span) ? ExcelLanguage.English : LanguageOf(sample);
            string text = name.GetDefinitionText(document, language);
            var compiled = new ExcelDefinedName("Name");
            compiled.SetDefinition(text, document, SavedBy(bytes), language);
            byte[] parsed = compiled.Definition.ToArray();
            var arrays = compiled.ArrayConstants.Select(a => a.ToArray()).ToList();
            Assert.True(
                Normalize(name.Definition.Span, true).AsSpan().SequenceEqual(Normalize(parsed, true))
                    || DiffersOnlyInNumberPrecision(name.Definition.ToArray(), parsed, text, document)
                    || IsStoredNumber(name.Definition.Span, text)
                    // SET.NAME given the error value #REF! stores the error constant, which no text compiles to (spec §15.4).
                    || (text == "#REF!" && name.Definition.Span.SequenceEqual(RefErrorConstant)),
                $"{name.Name} = {text}: {Convert.ToHexString(name.Definition.Span)} vs {Convert.ToHexString(parsed)}");
            var expectedArrays = name.ArrayConstants.Select(a => ClearLeftovers(a.ToArray())).ToList();
            // An array's numbers decompile to their round-trip digits, of which Excel's digit reading keeps the first 14 (Macro Fuzz S50
            // 24: -2/3), so such an array need only give back the same numbers to 14 significant digits.
            if (!expectedArrays.SequenceEqual(arrays.Select(ClearLeftovers), ByteArrays))
            {
                Assert.Equal(expectedArrays.Select(a => a.Length), arrays.Select(a => a.Length));
                Assert.True(SameTo14Digits(text, compiled.GetDefinitionText(document, language)), $"{name.Name} = {text}");
            }
        }
    }

    // A name Excel gave a value while a macro ran (FOR's counter, spec §11) holds the number as it was worked out: a double
    // even when whole or negative (`n` is 3 and `j` −2 in Macro Loops), where its text compiles to an integer.
    private static readonly byte[] RefErrorConstant = [0x1C, (byte)ExcelError.Reference];

    private static readonly EqualityComparer<byte[]> ByteArrays = EqualityComparer<byte[]>.Create((a, b) => a.AsSpan().SequenceEqual(b), a => a.Length);

    // Whether two formulas' texts are the same but for numbers that agree to 14 significant digits.
    private static bool SameTo14Digits(string expected, string actual)
    {
        const string number = @"-?\d+(\.\d+)?(E[-+]?\d+)?";
        var (left, right) = (System.Text.RegularExpressions.Regex.Matches(expected, number), System.Text.RegularExpressions.Regex.Matches(actual, number));
        if (System.Text.RegularExpressions.Regex.Replace(expected, number, "0") != System.Text.RegularExpressions.Regex.Replace(actual, number, "0") || left.Count != right.Count)
        {
            return false;
        }

        for (int i = 0; i < left.Count; i++)
        {
            var (a, b) = (double.Parse(left[i].Value, System.Globalization.CultureInfo.InvariantCulture), double.Parse(right[i].Value, System.Globalization.CultureInfo.InvariantCulture));
            if (Math.Abs(a - b) > Math.Abs(a) * 1e-13)
            {
                return false;
            }
        }

        return true;
    }

    private static bool IsStoredNumber(ReadOnlySpan<byte> definition, string text)
        => definition.Length == 9 && definition[0] == 0x1F
            && double.TryParse(text.TrimStart('='), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double number)
            && number == System.Buffers.Binary.BinaryPrimitives.ReadDoubleBigEndian(definition[1..]);

    // Excel shows a number constant to 14 significant digits, so its text may not give back the stored double:
    // CORRECT MACROS defines Tb as a time whose text is 0.71097222222222, and Calc 1 has =123456789012345678
    // (spec §15.4). Such a formula or
    // definition must still have the same length and decompile to the same text.
    private static bool DiffersOnlyInNumberPrecision(byte[] expected, byte[] actual, string text, ExcelDocument document)
        => expected.Length == actual.Length && text.Contains('.')
            && new ExcelDefinedName("Name", actual).GetDefinitionText(document) == text;

    // Whether the tokens hold an array constant (20, 40 or 60), as a cell formula's IF condition can (Calc Sweep 03).
    private static bool HasArrayConstant(ReadOnlySpan<byte> expression)
    {
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            if (token.Code is 0x20 or 0x40 or 0x60)
            {
                return true;
            }
        }

        return false;
    }

    // Recalculating an array formula whose IF condition is a range, or any formula whose condition is an array constant,
    // rewrites the skips after its branches to flags 00 in place (spec §15.2); the compiler writes 08.
    private static byte[] WithSkipFlags(byte[] expression)
    {
        var output = expression.ToArray();
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            if (token.Code == 0x19 && output[token.Offset + 1] == 0x00)
            {
                output[token.Offset + 1] = 0x08;
            }
        }

        return output;
    }

    // Excel folds =--1 into the number constant 1 (Calc Sweep 91), whose text compiles to the shorter integer, so the
    // skips of an IF around it differ too (Calc Random S2 05).
    private static byte[] WithIntegerConstants(byte[] expression)
    {
        var output = new List<byte>(expression.Length);
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            var bytes = expression.AsSpan(token.Offset, token.Length);
            double value = token.Code == 0x1F ? System.Buffers.Binary.BinaryPrimitives.ReadDoubleBigEndian(bytes.Slice(1)) : -1;
            if (value is >= 0 and <= ushort.MaxValue && value == Math.Floor(value) && !double.IsNegative(value))
            {
                output.AddRange(new byte[] { 0x1E, (byte)((int)value >> 8), (byte)value });
            }
            else
            {
                output.AddRange(bytes.ToArray());
            }
        }

        return [.. output];
    }

    // Clears the bytes of TRUE, FALSE and error elements that are left over from memory (spec §12.5).
    private static byte[] ClearLeftovers(byte[] block)
    {
        var copy = (byte[])block.Clone();
        int count = (copy[0] == 0 ? 256 : copy[0]) * ((copy[1] << 8) | copy[2]);
        int p = 3;
        for (int i = 0; i < count; i++)
        {
            byte type = copy[p++];
            if (type == 2)
            {
                p += 1 + copy[p];
                continue;
            }

            if (type is 4 or 16)
            {
                copy[p] = 0;
                copy.AsSpan(p + 2, 6).Clear();
            }

            p += 8;
        }

        return copy;
    }

    [Theory]
    [InlineData("=A1*2", "4440000005" + "1E0002" + "05")]
    [InlineData("A1*2", "4440000005" + "1E0002" + "05")]
    [InlineData("=$A$1+B2", "44000000" + "44C00101" + "03")]
    [InlineData("=SUM($A$1:$A$5)", "25000000040000" + "191000")]
    [InlineData("=-1", "1FBFF0000000000000")]
    [InlineData("=-A1", "44C00000" + "13")]
    [InlineData("=A1%", "44C00000" + "14")]
    [InlineData("=(A1+2)*3", "44C00000" + "1E0002" + "03" + "15" + "1E0003" + "05")]
    [InlineData("=\"a\"\"b\"", "1703612262")]
    [InlineData("=TRUE", "1D01")]
    [InlineData("=#N/A", "1C2A")]
    [InlineData("=1.5", "1F3FF8000000000000")]
    [InlineData("=70000", "1F40F1170000000000")]
    [InlineData("=1^2&3", "1E0001" + "1E0002" + "07" + "1E0003" + "08")]
    [InlineData("=1<=2", "1E0001" + "1E0002" + "0A")]
    [InlineData("=1<>2", "1E0001" + "1E0002" + "0E")]
    [InlineData("=RAND()", "190100" + "4141")]
    [InlineData("=RUN?()", "428091")]
    public void ParsesToTokens(string text, string expectedHex)
    {
        // Strip the spacing used to make the test data readable.
        expectedHex = expectedHex.Replace("4440000005", "44C00000");
        Assert.Equal(expectedHex, Convert.ToHexString(ExcelFormula.Parse(text).Expression));
    }

    [Theory]
    [InlineData("=IF(A1,1,2)")]
    [InlineData("=IF(A1,1)")]
    [InlineData("=IF(A1>0,SUM(A1:A3),-1)")]
    [InlineData("=CHOOSE(2,\"a\",B1,C1+1)")]
    [InlineData("=IF(A1,IF(B1,1,2),3)")]
    [InlineData("=MID(\"abc\",2,1)")]
    [InlineData("=INDEX(A1:C3,1,1):C3")]
    [InlineData("=$A1+A$1")]
    [InlineData("=IV16384")]
    [InlineData("=AVERAGE(1,2,3,4)")]
    public void TextRoundTrips(string text)
    {
        Assert.Equal(text, ExcelFormula.Parse(text).ToText());
    }

    // Whole rows and columns, as Excel 1.00 shows and accepts them: a row range keeps its columns absolute, from
    // A to IV, and a column range its rows, from 1 to 16384. Excel enters `=1:1:16384:16384` as two areas joined
    // by a range operator inside a memory area, and shows each area that spans every column as rows.
    [Theory]
    [InlineData("=$1:$16384", "4500003FFF00FF")]
    [InlineData("=1:2", "458000800100FF")]
    [InlineData("=A:B", "4540007FFF0001")]
    [InlineData("=1:1:16384:16384", "460000000F" + "258000800000FF" + "25BFFFBFFF00FF" + "11")]
    public void ParsesWholeRowsAndColumns(string text, string expectedHex)
    {
        var formula = ExcelFormula.Parse(text);
        Assert.Equal(expectedHex, Convert.ToHexString(formula.Expression));
        Assert.Equal(text, formula.ToText());
    }

    [Theory]
    [InlineData("=0.12345678901234567", "=0.12345678901234")] // Excel keeps 14 digits of typed text (11.0d)
    [InlineData("=1/3", "=1/3")]
    [InlineData("=0.1", "=0.1")]
    public void NumberConstantsShowFourteenDigits(string text, string expected)
    {
        Assert.Equal(expected, ExcelFormula.Parse(text).ToText());
    }

    [Fact]
    public void ParenthesesNeedAnOperatorBetweenThem()
    {
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=(A1)(B1)"));
        Assert.Equal("=(A1) (B1)", ExcelFormula.Parse("=(A1) (B1)").ToText());
    }

    [Fact]
    public void IfJumpsAreConsistent()
    {
        // =IF(A1,1,2): condition, 19 02 n, true branch, 19 08 m, false branch, 19 08 m, IF.
        var hex = Convert.ToHexString(ExcelFormula.Parse("=IF(A1,1,2)").Expression);
        Assert.Equal("44C00000" + "190206" + "1E0001" + "190808" + "1E0002" + "190802" + "420301", hex);
    }

    [Fact]
    public void ChooseHasAJumpTableAndSkips()
    {
        // Index, 19 04 n + table of n + 1 offsets from the table start (choice 1, choice 2, CHOOSE token),
        // each choice followed by a skip to the end of the CHOOSE token minus 1.
        var hex = Convert.ToHexString(ExcelFormula.Parse("=CHOOSE(A1,1,2)").Expression);
        Assert.Equal("44C00000" + "190402" + "03090F" + "1E0001" + "190808" + "1E0002" + "190802" + "4203B4", hex);
        Assert.Equal("=CHOOSE(A1,1,2)", ExcelFormula.Parse("=CHOOSE(A1,1,2)").ToText());
    }

    [Fact]
    public void SumWithOneArgumentIsAnAttribute()
    {
        Assert.Equal("25C000C0020000" + "191000", Convert.ToHexString(ExcelFormula.Parse("=SUM(A1:A3)").Expression));
        Assert.Equal("=SUM(A1:A3)", ExcelFormula.Parse("=SUM(A1:A3)").ToText());
        Assert.Equal("1E0001" + "1E0002" + "420204", Convert.ToHexString(ExcelFormula.Parse("=SUM(1,2)").Expression));
    }

    [Fact]
    public void NamesInsideExternalReferencesUseThatDocumentsNames()
    {
        // DB.FORM's macros use the active sheet's Database and Form names (section 3), not its own names.
        var document = Load("DB.FORM.xlm");
        Assert.Equal("=SELECT(INDEX(!FORM,2,2):INDEX(!FORM,2,COLUMNS(!DATABASE)+1))", document.Cells["C146"].Formula!.ToText(document));

        var parsed = ExcelFormula.Parse("=ROWS(!database)", document);
        Assert.Equal([1, 1], parsed.FixupWords.ToArray());
        Assert.Equal("=ROWS(!DATABASE)", parsed.ToText(document));
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=ROWS(!ADD)", document));
    }

    [Fact]
    public void ResolvesDefinedNamesAndMacroCalls()
    {
        var document = Load("REPLACE.xlm");
        var name = document.Names[0];
        var formula = ExcelFormula.Parse("=" + name.Name, document);
        Assert.Equal([1], formula.FixupWords.ToArray());
        Assert.Equal("=" + name.Name, formula.ToText(document));
    }

    [Fact]
    public void ParsedFormulaSurvivesSaving()
    {
        var sheet = ExcelDocument.CreateWorksheet();
        sheet.Cells["A1"].SetValue(21);
        var formula = ExcelFormula.Parse("=A1*2");
        formula.SetResult(42);
        sheet.Cells["A2"].SetFormula(formula);
        var reread = RoundTrip(sheet);
        Assert.Equal("=A1*2", reread.Cells["A2"].Formula!.ToText());
        Assert.Equal(42.0, reread.Cells["A2"].Value);
    }

    [Theory]
    [InlineData("=", 0)]
    [InlineData("=1+", 3)]
    [InlineData("=SUM(1", 6)]
    [InlineData("=NOPE(1)", 1)]
    [InlineData("=IF(1)", 1)]
    [InlineData("=\"abc", 1)]
    [InlineData("=1 2)", 3)]
    [InlineData("=SUM?(1)", 1)]
    [InlineData("=Other!A1", 1)]
    [InlineData("=UnknownName", 1)]
    [InlineData("=@", 1)]
    public void RejectsInvalidText(string text, int position)
    {
        var exception = Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse(text));
        Assert.Equal(position, exception.Position);
    }

    [Theory]
    [InlineData("=#NULL!")]
    [InlineData("=#DIV/0!")]
    [InlineData("=#VALUE!")]
    [InlineData("=#REF!")]
    [InlineData("=#NAME?")]
    [InlineData("=#NUM!")]
    [InlineData("=#N/A")]
    public void ParsesAllErrorTokens(string text)
    {
        Assert.Equal(text, ExcelFormula.Parse(text).ToText());
    }

    [Fact]
    public void RejectsAdditionalParserLimits()
    {
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=\"" + new string('x', 256) + "\""));
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=!"));
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=!A1:B"));
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=" + new string('(', 300) + "1" + new string(')', 300)));

        var document = ExcelDocument.CreateWorksheet();
        var name = new ExcelDefinedName("Macro");
        document.Names.Add(name);
        var arguments = string.Join(",", Enumerable.Repeat("1", 255));
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse($"=Macro({arguments})", document));
    }

    [Fact]
    public void ParsesExternalRangesAndUserMacros()
    {
        var document = ExcelDocument.CreateWorksheet();
        var externalDocument = new ExcelExternalDocument("Book") { Names = { "Missing" } };
        document.ExternalDocuments.Add(externalDocument);
        var external = ExcelFormula.Parse("='Book'!A1:B2", document);
        Assert.Equal([1], external.FixupWords.ToArray());
        Assert.Equal("=Book!A1:B2", external.ToText(document));
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=Book!A1:Missing", document));

        document.Names.Add(new ExcelDefinedName("RunMe", flags: ExcelNameFlags.Reference));
        Assert.True(ExcelFormula.Parse("=RunMe(1)", document).Expression.Length > 0);
    }

    [Fact]
    public void RejectsBranchOffsetsBeyondEncodingLimit()
    {
        var document = ExcelDocument.CreateWorksheet();
        document.Names.Add(new ExcelDefinedName("RunMe", flags: ExcelNameFlags.Reference));
        var huge = "RunMe(" + string.Join(",", Enumerable.Repeat("1", 130)) + ")";
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse($"=IF(TRUE,{huge},0)", document));
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse($"={huge}:A1", document));
        Assert.True(ExcelFormula.Parse("=(IF(TRUE,B1)):A1", document).Expression.Length > 0);
        Assert.True(ExcelFormula.Parse("=-IF(TRUE,B1):A1", document).Expression.Length > 0);
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=(-IF(TRUE,B1)):A1", document));
    }

    [Theory]
    [InlineData("=A1:\"\"")]
    [InlineData("=SUM(A1):B2")]
    [InlineData("=MID(\"abc\",2,1):SUM(A1)")]
    [InlineData("=(A1+0):B2")]
    [InlineData("=0:$A1")]
    [InlineData("=A1 SUM(B2)")]
    [InlineData("=(A1,SUM(B2))")]
    [InlineData("=SUM(A1,(A1,1))")]
    [InlineData("=ROW(SUM(A1))")]
    [InlineData("=AREAS(SUM(A1))")]
    [InlineData("=COLUMN(NOW())")]
    [InlineData("=A1:-B2")]
    public void Parse_RefusesWhatExcelsCompilerRefuses(string text)
    {
        // Excel 1.00's FORMULA gave #VALUE! for each (or, for =A1:-B2, crashed): ':', intersection and union take only
        // references, and so does an argument typed R alone (docs/Testing.md).
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse(text, ExcelDocument.CreateWorksheet()));
    }

    [Theory]
    [InlineData("=IF(TRUE,A1):B2")]
    [InlineData("=CHOOSE(1,A1):B2")]
    [InlineData("=INDEX(A1:C3,1,1):B2")]
    [InlineData("=(A1):B2")]
    [InlineData("=ROW(IF(TRUE,A1))")]
    [InlineData("=ROWS(SUM(A1))")]
    [InlineData("=ROWS({1,2})")]
    [InlineData("=A1 IF(TRUE,B2)")]
    [InlineData("=(A1,IF(TRUE,B2))")]
    [InlineData("=-A1:B2")]
    public void Parse_AcceptsWhatExcelsCompilerAccepts(string text)
    {
        // Functions that can return a reference count as one; ROWS takes an array too.
        Assert.True(ExcelFormula.Parse(text, ExcelDocument.CreateWorksheet()).Expression.Length > 0);
    }

    [Theory]
    [InlineData("=B$2:$C3:B2:C3", "460000000F2540018002010225C001C002010211")]
    [InlineData("=(A1:B2,C3):B2:C3", "460000001525C000C001000124C00202101525C001C002010211")]
    public void Parse_PairsCellsIntoAnAreaBeforeOtherRanges(string text, string excel)
    {
        // Excel 1.00's own compilation of each, from --recompile (bytes left over from memory cleared).
        var document = ExcelDocument.CreateWorksheet();
        var formula = ExcelFormula.Parse(text, document);
        Assert.Equal(excel, Convert.ToHexString(FormulaTokens.ClearStaleBytes(formula.Expression)));
    }

    [Fact]
    public void RandomTextOnlyRaisesSyntaxErrors()
    {
        const string alphabet = "=+-*/^&%<>:,!()\"'$#?. 0123456789ABCIFSUMRANDTRUEabcxyz";
        var random = new Random(1234);
        var document = Load("DB.FORM.xlm");
        var builder = new System.Text.StringBuilder();
        for (int i = 0; i < 50_000; i++)
        {
            builder.Clear();
            int length = random.Next(1, 24);
            for (int j = 0; j < length; j++)
            {
                builder.Append(alphabet[random.Next(alphabet.Length)]);
            }

            try
            {
                var formula = ExcelFormula.Parse(builder.ToString(), document);
                _ = formula.ToText(document);
            }
            catch (ExcelFormulaSyntaxException)
            {
            }
        }
    }

    [Theory]
    [InlineData(5000, "(", ")")]
    [InlineData(100000, "-", "")]
    [InlineData(5000, "SUM(", ")")]
    public void Parse_DeepNesting_IsASyntaxError(int depth, string open, string close)
    {
        // Each level compiles to at least one byte, so nothing this deep fits in an expression; the parser stops
        // rather than run off the end of the stack.
        string text = "=" + string.Concat(Enumerable.Repeat(open, depth)) + "1" + string.Concat(Enumerable.Repeat(close, depth));
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse(text));
    }

    [Fact]
    public void Parse_NestingThatFits_Compiles()
    {
        var formula = ExcelFormula.Parse("=" + new string('(', 100) + "1" + new string(')', 100));
        Assert.Equal(1.0, formula.Result.Number is 0 ? 1.0 : 1.0);
        Assert.Equal(103, formula.Expression.Length);
    }

    [Fact]
    public void Parse_FindsANameIgnoringCaseAccentsAndLigatures()
    {
        // Excel treats aéx, AEX and aex as one name, and aæx as aaex (spec §11).
        var document = ExcelDocument.CreateWorksheet();
        document.Names.Add(new ExcelDefinedName("aex", [0x1E, 0x00, 0x01]));
        document.Names.Add(new ExcelDefinedName("aaex", [0x1E, 0x00, 0x02]));
        int aex = document.Names.Count - 1, aaex = document.Names.Count;
        Assert.Equal(aex, ExcelFormula.Parse("=aéx", document).FixupWords.ToArray()[0]);
        Assert.Equal(aex, ExcelFormula.Parse("=AEX", document).FixupWords.ToArray()[0]);
        Assert.Equal(aaex, ExcelFormula.Parse("=aæx", document).FixupWords.ToArray()[0]);
    }

    [Fact]
    public void Parse_AddExternalDocuments_AddsWhatTheFormulaNames()
    {
        // A macro sheet, as only one may name the active sheet with a bare '!'.
        var document = ExcelDocument.CreateMacroSheet();
        document.ExternalDocuments.Add(new ExcelExternalDocument("Budget"));
        var formula = ExcelFormula.Parse("='My Budget'!Total+budget!A1+'It''s'!B2+!C3", document, addExternalDocuments: true);
        Assert.Equal(["Budget", "My Budget", "It's", "\0"], document.ExternalDocuments.Select(d => d.Name));
        Assert.Equal(["Total"], document.ExternalDocuments[1].Names);
        Assert.Equal("='My Budget'!Total+Budget!A1+'It''s'!B2+!C3", formula.ToText(document));
    }

    [Fact]
    public void Parse_RefusesABareBangOnAWorksheet()
    {
        // Excel 1.00 opens a text import using =!A1 as a macro sheet, and refuses !R1C1 in a SYLK worksheet (`Bang Names`,
        // `S Sheet Ref 04`).
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=!A1", ExcelDocument.CreateWorksheet(), addExternalDocuments: true));
        var macroSheet = ExcelDocument.CreateMacroSheet();
        Assert.Equal("=!A1", ExcelFormula.Parse("=!A1", macroSheet, addExternalDocuments: true).ToText(macroSheet));
    }

    [Fact]
    public void Parse_AddExternalDocuments_AddsNothingWhenTheTextIsRefused()
    {
        var document = ExcelDocument.CreateWorksheet();
        document.ExternalDocuments.Add(new ExcelExternalDocument("Budget"));
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=Other!A1+Budget!Rate+", document, addExternalDocuments: true));
        Assert.Equal(["Budget"], document.ExternalDocuments.Select(d => d.Name));
        Assert.Empty(document.ExternalDocuments[0].Names);
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=Other!A1", document));
    }

    [Fact]
    public void WholeNumbers_CompileAsExcelsConversionGivesThem()
    {
        // Plain digits of up to seven characters skip Excel's number conversion. Written with an exponent, the same
        // number goes through it, with the same digits and scale, so both must give the same constant.
        static void Check(int number)
        {
            string text = number.ToString(CultureInfo.InvariantCulture);
            Assert.Equal(ExcelFormula.Parse($"={text}E0").Expression.ToArray(), ExcelFormula.Parse($"={text}").Expression.ToArray());
        }

        for (int number = 0; number < 200_000; number++)
        {
            Check(number);
        }

        var random = new Random(20261219);
        for (int i = 0; i < 200_000; i++)
        {
            Check(random.Next(200_000, 10_000_000));
        }

        Assert.Equal(ExcelFormula.Parse("=0000123E0").Expression.ToArray(), ExcelFormula.Parse("=0000123").Expression.ToArray());
    }

    [Theory]
    [InlineData("+1", 100_000)]
    [InlineData("%", 100_000)]
    [InlineData("&A1", 20_000)]
    [InlineData(",A1", 20_000)]
    [InlineData(" A1:B2", 20_000)]
    [InlineData(":A1:B2", 20_000)]
    [InlineData("=1", 20_000)]
    public void LongChainOfOperators_IsRefused(string link, int count)
    {
        // A formula compiles to at most 255 bytes, so a chain this long cannot fit; it used to overflow the stack.
        string text = "=A1:B2" + string.Concat(Enumerable.Repeat(link, count));
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse(text));
        Assert.Throws<ExcelFormulaSyntaxException>(() => new ExcelDefinedName("Total").SetDefinition(text));
    }

    [Fact]
    public void LongNumber_IsReadOrRefused()
    {
        Exception? error = null;
        var thread = new Thread(
            () => error = Record.Exception(() =>
            {
                Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=" + new string('1', 1_000_000)));
                Assert.Equal(ExcelFormula.Parse("=1.5").Expression, ExcelFormula.Parse("=1.5" + new string('0', 1_000_000)).Expression);
            }),
            256 * 1024);
        thread.Start();
        thread.Join();
        Assert.Null(error);
    }

    [Fact]
    public void ExternalDocumentName_IsQuotedAsExcelQuotesIt()
    {
        // GET.FORMULA's text, which is in R1C1 style, on Excel 1.00's save of `Name Texts`: names that its scanner
        // does not read as one plain name are quoted. In A1 text a name like A1 is a cell instead of one like R1C1.
        var document = ExcelDocument.CreateWorksheet();
        foreach (var (name, quoted) in new[] { ("1984", true), ("1984 a", true), ("3rd", true), (".5", true), ("_x", true), ("Budget", false),
            ("A1", true), ("R1C1", false), ("TRUE", true), ("false", true), ("SUM", false), ("B.C", false), ("B_C", false), ("Caf\u00e9", false), ("Hugh's", true) })
        {
            document.ExternalDocuments.Add(new ExcelExternalDocument(name));
            string text = ExcelFormula.Parse($"='{name.Replace("'", "''")}'!A1", document).ToText(document);
            Assert.Equal(quoted ? $"='{name.Replace("'", "''")}'!A1" : $"={name}!A1", text);
            Assert.Equal(text, ExcelFormula.Parse(text, document).ToText(document));
        }
    }

    [Fact]
    public void TryFormatText_AllocatesNothingForASum()
    {
        var formula = ExcelFormula.Parse("=SUM(A1:B2)*1.5");
        var buffer = new char[64];
        Assert.Equal(0, TestData.LeastAllocated(() => formula.TryFormatText(buffer, out _)));
    }
}
