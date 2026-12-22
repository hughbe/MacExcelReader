using System.Buffers.Binary;

using MacExcelReader.Charts;
using MacExcelReader.Rendering;
using static MacExcelReader.Tests.TestData;

namespace MacExcelReader.Tests;

/// <summary>
/// Files Excel itself saved while running experiments in the test harness (docs/Testing.md): each was built by the
/// library or copied from a sample, changed by Excel through macro commands, and saved by Excel. Each test pins down
/// what the experiment showed about the format.
/// </summary>
public class ExperimentTests
{
    [Theory]
    [InlineData("C2", "#DIV/0!", 0x07)]
    [InlineData("C3", "#NUM!", 0x24)]
    [InlineData("C4", "#N/A", 0x2A)]
    [InlineData("C5", "#REF!", 0x17)]
    [InlineData("C6", "#VALUE!", 0x0F)]
    [InlineData("C7", "#NULL!", 0x00)]
    [InlineData("C8", "#NAME?", 0x1D)]
    public void Errors_UseTheErrorCodes(string address, string text, int code)
    {
        // Each formula entered with FORMULA and calculated by Excel 1.03 (spec §12.4).
        var result = Load("Errors").Cells[address].Formula!.Result;
        Assert.Equal(ExcelValueKind.Error, result.Kind);
        Assert.Equal((ExcelError)code, result.Error);
        Assert.Equal(text, result.Error.ToText());
        Assert.Equal(text, result.ToString());
    }

    [Fact]
    public void Errors_EmptyIntersectionCompilesToMemoryErrorNull()
    {
        // FORMULA("=R1C1 R1C2"): two cells that do not overlap. Excel writes a memory error (27) holding #NULL!.
        var document = Load("Errors");
        var formula = document.Cells["C7"].Formula!;
        Assert.Equal(0x47, formula.Expression[0]);
        Assert.Equal(0x00, formula.Expression[2]);
        Assert.Equal(
            FormulaTokens.ClearStaleBytes(formula.Expression),
            FormulaTokens.ClearStaleBytes(ExcelFormula.Parse("=$A$1 $B$1", document).Expression));
    }

    [Fact]
    public void MemoryError_UnionNeedingOneValueCompilesToMemoryErrorValue()
    {
        // FORMULA("=(R1C1,R2C2)"): a union where a single value is needed. Excel writes a memory error (27) holding
        // #VALUE!, and no cached areas (spec §15.2).
        var document = Load("Memory Error");
        var formula = document.Cells["B13"].Formula!;
        Assert.Equal(0x47, formula.Expression[0]);
        Assert.Equal(0x0F, formula.Expression[2]);
        Assert.Empty(formula.Fixups.ToArray());
        var parsed = ExcelFormula.Parse("=($A$1,$B$2)", document);
        Assert.Equal(FormulaTokens.ClearStaleBytes(formula.Expression), FormulaTokens.ClearStaleBytes(parsed.Expression));
        Assert.Empty(parsed.Fixups.ToArray());
    }

    [Fact]
    public void Recalculated_StateWordMakesOpenRecalculate()
    {
        // Written by the library with every result 0 and state word 0x018 = 1; Excel 1.03 recalculated it on Open.
        // The same sheet with 0x018 = 0 kept its zeros even after CALCULATE.NOW (spec §6).
        var document = Load("Recalculated");
        Assert.Equal(ExcelError.DivideByZero, document.Cells["B2"].Formula!.Result.Error);
        Assert.Equal(ExcelError.Number, document.Cells["B3"].Value.Error);
        Assert.Equal(ExcelError.NotAvailable, document.Cells["B4"].Value.Error);
    }

    [Theory]
    [InlineData("C", 1, 12)]
    [InlineData("D", 10, 75)]
    [InlineData("E", 20, 145)]
    [InlineData("F", 0, 0)]
    [InlineData("G", 2.5, 23)]
    public void ColumnWidths_ArePixels(string column, double characters, int pixels)
    {
        // COLUMN.WIDTH(characters): the width of "0" in the standard font (7 pixels) per character, plus 5,
        // rounded; 0 hides the column (spec §6, 0x042).
        var state = Load("Column Widths").State;
        int index = ExcelCellAddress.Parse(column + "1").Column;
        Assert.Equal(pixels, state.GetColumnWidth(index));
        Assert.Equal(pixels, characters == 0 ? 0 : (int)Math.Round(characters * 7 + 5, MidpointRounding.AwayFromZero));
    }

    [Fact]
    public void TableRowInput_HasOnlyARowInput()
    {
        // TABLE(Y7,) on A5:C6: byte 14 is 0x40, the first input is the row input and there is no second.
        var formula = Load("Table Row Input").Cells["B6"].Formula!;
        Assert.True(formula.IsTable);
        Assert.Equal(0x40, formula.Fixups[3 + 14]);
        Assert.Equal((ExcelCellAddress.Parse("Y7"), (ExcelCellAddress?)null), formula.TableInputs);
        Assert.Equal("{=TABLE($Y$7,)}", formula.ToText(Load("Table Row Input")));
    }

    [Fact]
    public void TableOneArgument_StoresTwoInputs()
    {
        // The macro command TABLE(Y7) with one argument takes a second input from an uncleared buffer: P1 here (spec §12.6).
        var formula = Load("Table One Argument").Cells["B6"].Formula!;
        Assert.Equal(0xC0, formula.Fixups[3 + 14]);
        Assert.Equal((ExcelCellAddress.Parse("Y7"), ExcelCellAddress.Parse("P1")), formula.TableInputs);
    }

    [Theory]
    [InlineData("Calculation No Tables", ExcelCalculationMode.AutomaticExceptTables)]
    [InlineData("Calculation Manual", ExcelCalculationMode.Manual)]
    public void CalculationMode_Values(string name, ExcelCalculationMode mode)
    {
        // CALCULATION(2) is automatic except tables, CALCULATION(3) manual (spec §6, 0x002).
        Assert.Equal(mode, Load(name).State.CalculationMode);
    }

    [Fact]
    public void PageBreaks_SetPageBreakAboveAndLeftOfTheActiveCell()
    {
        // SET.PAGE.BREAK with C5 active (spec §14).
        var document = Load("Page Breaks");
        Assert.Equal([3], document.RowPageBreaks);
        Assert.Equal([(byte)1], document.ColumnPageBreaks);
        Assert.Equal(document.ToArray(), Sample("Page Breaks"));
    }

    [Fact]
    public void MacroNames_KindByte()
    {
        // DEFINE.NAME("Cmd",C1,2,"q"), DEFINE.NAME("Fn",C2,1) and DEFINE.NAME("Plain",C3) (spec §11).
        var names = Load("Macro Names").Names;
        var command = names.Single(n => n.Name == "Cmd");
        Assert.Equal(ExcelMacroKind.Command, command.MacroKind);
        Assert.Equal('q', command.ShortcutKey);
        Assert.Equal(0x44, command.RawMacroKind);   // the low nibble is junk (spec §11)
        var function = names.Single(n => n.Name == "Fn");
        Assert.Equal(ExcelMacroKind.Function, function.MacroKind);
        Assert.Equal(0x80, function.RawMacroKind);
        var plain = names.Single(n => n.Name == "Plain");
        Assert.Equal(ExcelMacroKind.None, plain.MacroKind);
        Assert.All([command, function, plain], n => Assert.True(n.Flags.HasFlag(ExcelNameFlags.Reference)));
    }

    [Fact]
    public void Links_ActiveSheetEntryHasTheNulName()
    {
        // FORMULA("=Other!A1") and FORMULA("=!A1+1") in R1C1 mode: A1 is a name there, on Other and on the active
        // sheet, whose entry is named "\0" (spec §8).
        var documents = Load("Links").ExternalDocuments;
        Assert.Equal(["Other", "\0"], documents.Select(d => d.Name));
        Assert.All(documents, d => Assert.Equal(["A1"], d.Names));
    }

    [Fact]
    public void PieExploded_PointFormatHoldsTheExplosion()
    {
        // GALLERY.PIE(3): the first slice pulled out by 25% of the radius, in a data-point format record.
        var chart = ChartDocument.Load(SamplePath("Pie Exploded")).MainChart;
        Assert.Equal(ChartType.Pie, chart.Type);
        Assert.Single(chart.PointFormats);
        Assert.Equal(25, chart.PointFormats[0].Explosion);
        Assert.Equal(0, chart.DefaultSeriesFormat.Explosion);
    }

    [Theory]
    [InlineData("PROFIT CHART", 0, 12)]
    [InlineData("Pie Exploded", 12, 12)]
    [InlineData("Point Markers", 12, 12)]
    [InlineData("Library Column", 3, 0)]
    public void ChartHeader_Byte5IsExcel15sCategoryCount(string sample, int byte4, int byte5)
    {
        // Excel 1.5 writes the category count as a word over header bytes 4-5; Excel 1.00 and 1.03 write only byte
        // 4, so charts that began as PROFIT CHART (saved by 1.5) keep its 12 in byte 5, and a chart the library made
        // and Excel 1.00 saved keeps the library's 0 (spec §16.5).
        var chart = ChartDocument.Load(SamplePath(sample)).MainChart;
        Assert.Equal(byte4, chart.CategoryCount);
        Assert.Equal(byte5, chart.Excel15CategoryCount & 0xFF);
        Assert.Equal((byte4 << 8) | byte5, chart.Excel15CategoryCount);
    }

    [Theory]
    [InlineData("Legend", true)]
    [InlineData("Library Column", false)]
    public void ChartHeader_Bit15IsTheLegend(string sample, bool hasLegend)
    {
        // Chart > Add Legend in Excel 1.00 on a library column chart, then File > Save (spec §16.5).
        var chart = ChartDocument.Load(SamplePath(sample)).MainChart;
        Assert.Equal(hasLegend, chart.HasLegend);
        Assert.Equal(LegendPosition.Bottom, chart.LegendPosition);
    }

    [Theory]
    [InlineData("B4", "2")]          // DCOUNT(D1:D4,1,F1:F2)
    [InlineData("B5", "#VALUE!")]    // field 0
    [InlineData("B6", "2")]          // empty field: "not given", because the argument's type has bit 0x80
    [InlineData("B7", "#VALUE!")]    // field 2, past the database's one column
    public void DCountEmptyField_IsNotGiven(string address, string value)
    {
        // Re-entered with FORMULA by the harness in Excel 1.00 and saved (spec §15.3).
        Assert.Equal(value, Load("DCount Empty Field").Cells[address].ToString());
    }

    [Fact]
    public void Excel101_NewSheetHasTheExtraHeaderAndTranslatedNames()
    {
        // NEW(1) and SAVE.AS in the French Excel 1.01: a one-byte extra header holding 0, and a new sheet's five
        // built-in names from its strings (spec §5, §11).
        var document = Load("New Sheet French");
        Assert.Equal((byte)0, document.SystemCode);
        Assert.Equal(208, document.FunctionCount);
        Assert.Equal(
            ["Base_de_données", "Critères", "Enregistrement", "Impression_des_titres", "Zone_d_impression"],
            document.Names.Select(n => n.Name));
    }

    [Fact]
    public void Excel101_AddsItsNamesToAFileAndKeepsTheTokens()
    {
        // A library sheet opened and saved by the French Excel 1.01: it adds its own five built-in names to the
        // English ones, and the formulas keep the library's tokens (spec §11, §15.4).
        var document = Load("Formulas French");
        Assert.Equal(10, document.Names.Count);
        Assert.Contains(document.Names, n => n.Name == "Critères");
        Assert.Contains(document.Names, n => n.Name == "Criteria");
        foreach (var address in new[] { "B4", "B5", "B6", "B9" })
        {
            var formula = document.Cells[address].Formula!;
            Assert.Equal(
                FormulaTokens.ClearStaleBytes(ExcelFormula.Parse(formula.ToText(document), document).Expression),
                FormulaTokens.ClearStaleBytes(formula.Expression));
        }
    }

    [Theory]
    [InlineData("A7", "=SOMME(L[-3]C[2],L[-2]C[2])")]
    [InlineData("A9", "=ARRONDI(L[-4]C[2],0)")]
    [InlineData("A10", "={1.2;3.4}")]
    [InlineData("A12", "=VRAI")]
    public void Excel101_GetFormulaIsFrench(string address, string text)
    {
        // GET.FORMULA in the French Excel 1.01 on an English system: French function names, L for row in R1C1, a
        // comma between arguments and a full stop between array columns (spec §15.4).
        Assert.Equal(text, Load("Driver French").Cells[address].Value);
    }

    [Fact]
    public void Excel101_EntersAndShowsFrenchFormulaText()
    {
        // French Entry: in the French Excel 1.01 on an English System, Go made a new sheet, entered French and English
        // formula text in A1:A34 with FORMULA (which reads R1C1), read each back with GET.FORMULA (T71:T104), and saved
        // the sheet normally and as text, its values and then its formulas. French names, VRAI, #VALEUR! and L1C1 read;
        // SUM, TRUE and R1C1 are names, #NOM?; #VALUE!, {1,2;3,4} and SOMME(1;2) are refused, leaving the cell empty.
        var macros = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "French Entry Input")));
        var saved = new Dictionary<string, byte[]>();
        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel101)
        {
            MacroError = TestData.Continue,
            WriteFile = (name, bytes) => { saved[name] = bytes; return true; },
        };
        Assert.True(runner.Run("Go"));
        Assert.Same(ExcelLanguage.French, runner.Language);

        // Excel counts every point between braces as a column separator, decimal points too, so {1.2;3.4} became a
        // 4-by-2 array whose last row is left over from memory (docs/ExcelBugs.md); the library reads the array the text
        // means. A7 and A8 are those two.
        int[] arrays = [6, 7];
        var excelMacros = Load("Excel 1.01/French Entry");
        for (int row = 70; row <= 103; row++)
        {
            if (!arrays.Contains(row - 70))
            {
                Assert.Equal($"A{row - 69} {excelMacros.Cells.Find(row, 19)?.Value}", $"A{row - 69} {runner.GetMacroValue(new ExcelCellAddress(row, 19))}");
            }
        }

        Assert.Equal("={1.2.3.4;0.0}", excelMacros.Cells[76, 19].Value.Text);
        Assert.Equal("={1.2;3.4}", runner.GetMacroValue(new ExcelCellAddress(76, 19)).Text);

        var excel = Load("Excel 1.01/French Entry Sheet");
        var ours = ExcelDocument.Read(saved["X:FE Sheet"]);
        Assert.Equal(excel.Names.Select(n => n.Name), ours.Names.Select(n => n.Name));
        for (int row = 0; row < 34; row++)
        {
            if (!arrays.Contains(row))
            {
                Assert.Equal(Describe(excel, row), Describe(ours, row));
            }
        }

        // The text exports, of values and of formulas shown, but for the two arrays' lines.
        foreach (var (name, export) in new[] { ("X:FE Text", "French Entry Text"), ("X:FE Formulas", "French Entry Formulas") })
        {
            string[] expected = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", export), System.Text.Encoding.Latin1).Split('\r');
            string[] actual = System.Text.Encoding.Latin1.GetString(saved[name]).Split('\r');
            Assert.Equal(expected.Length, actual.Length);
            for (int line = 0; line < expected.Length; line++)
            {
                if (!arrays.Contains(line))
                {
                    Assert.Equal($"{line + 1}: {expected[line]}", $"{line + 1}: {actual[line]}");
                }
            }
        }

        static string Describe(ExcelDocument document, int row)
            => document.Cells.Find(row, 0) is { HasValue: true } cell
                ? $"A{row + 1} {cell.Value} {cell.Formula?.ToText(document, ExcelLanguage.French)}"
                : $"A{row + 1}";
    }

    [Fact]
    public void Excel101_ReadsTheHyphenInAfficherPressePapiersAsMinus()
    {
        // French Hyphen: in the French Excel 1.01, Go made a new macro sheet and entered AFFICHER.PRESSE-PAPIERS(), the
        // French SHOW.CLIPBOARD and the only French function name with a hyphen, and five others with FORMULA, read each
        // back with GET.FORMULA (T21:T26) and read the text of a SHOW.CLIPBOARD token (T27). Excel shows the command as
        // AFFICHER.PRESSE-PAPIERS() but reads that text as the name AFFICHER.PRESSE minus a call to a name PAPIERS, in
        // any case and with spaces round the hyphen (docs/ExcelBugs.md); the library reads it as Excel does.
        var macros = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "French Hyphen Input")));
        var saved = new Dictionary<string, byte[]>();
        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel101)
        {
            MacroError = TestData.Continue,
            WriteFile = (name, bytes) => { saved[name] = bytes; return true; },
        };
        Assert.True(runner.Run("Go"));

        var excelMacros = Load("Excel 1.01/French Hyphen");
        for (int row = 20; row <= 26; row++)
        {
            Assert.Equal($"T{row + 1} {excelMacros.Cells.Find(row, 19)?.Value}", $"T{row + 1} {runner.GetMacroValue(new ExcelCellAddress(row, 19))}");
        }

        var excel = Load("Excel 1.01/French Hyphen Sheet");
        var ours = ExcelDocument.Read(saved["X:FH Sheet"]);
        Assert.Equal(excel.Names.Select(n => n.Name), ours.Names.Select(n => n.Name));
        Assert.Contains("PAPIERS", ours.Names.Select(n => n.Name));
        for (int row = 0; row < 6; row++)
        {
            Assert.Equal(excel.Cells[row, 0].Formula!.ToText(excel, ExcelLanguage.French), ours.Cells[row, 0].Formula!.ToText(ours, ExcelLanguage.French));
        }
    }

    [Fact]
    public void Excel101_FollowsTheSystemsNumberAndListSettings()
    {
        // Intl Probe: the French Excel 1.01 on a System patched to French settings (Intl System 1: decimal comma,
        // thousands point, list separator semicolon, currency F before the number, dates d.m.y, country 1). Go typed 41
        // entries and formulas and 11 formats with FORMULA and FORMAT.NUMBER, read each back with GET.FORMULA and as a
        // value, and saved the sheet, its values as text and its formulas as text. 1.5 is a number and 1.5 15, F5 a
        // currency amount and $5 text, =SOMME(1;2) a formula and =1.5+1 refused, TEXTE(1234,5;"0.00") 1.235.
        var language = ExcelLanguage.French.WithSystem(TestData.IntlSystem(1), ExcelVersion.Excel101);
        Assert.Equal(';', language.ListSeparator);
        AssertSystemProbe("Intl Probe Input", ExcelVersion.Excel101, language, "Excel 1.01/Intl Probe", "Excel 1.01/Intl Probe Sheet",
            ("X:IP Sheet", "X:IP Text", "Intl Probe Text", "X:IP Formulas", "Intl Probe Formulas"));
    }

    [Theory]
    [InlineData("1.01", "101")]
    [InlineData("1.03", "103")]
    [InlineData("1.04", "103")]
    [InlineData("1.5", "15")]
    public void FollowsTheSystemsCurrencyDateAndNameSettings(string release, string input)
    {
        // Intl Probe 2: Excel on a second French System (Intl System 2: decimal comma, a space between thousands, F after
        // a space with a minus sign for negatives, dates d/m/y, a full stop between hours and minutes, French day and
        // month names, country 1), the same entries in each release (1.01 types French function names). 5 F is a
        // currency amount, 5/6/84 5 June, 5 juin 84 a date and 5 June 84 text; from 1.03 two numbers are a day and a
        // month; 1.5 reads 1 23 as text, 1.01 as 123; GET.FORMULA gives a date as m/d/yyyy from 1.03.
        var version = ExcelVersionFromRelease(release);
        var language = ExcelLanguage.For(version).WithSystem(TestData.IntlSystem(2), version);
        AssertSystemProbe($"Intl Probe 2 Input {input}", version, language, $"Excel {release}/Intl Probe 2", $"Excel {release}/Intl Probe 2 Sheet",
            ("X:S2 Sheet", "X:S2 Text", $"Intl Probe 2 Text {release}", "X:S2 Formulas", $"Intl Probe 2 Formulas {release}"));

        // Intl Currency: a SYLK file of currency formats opened there. The format follows the System's layout, one
        // section with the symbol after a space: 0,00 F. Excel reads the file's numbers with a point, in English
        // settings, and 1.5 reads the space as a thousands separator that scales the number, showing 1,23F
        // (docs/ExcelBugs.md); the library keeps the space.
        var excel = Load($"Excel {release}/Intl Currency");
        var ours = ExcelDocument.Import(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Intl Currency.slk")), "TEXT",
            new ExcelImportOptions { Version = version, Language = language });
        string[] shown = ["1234,50 F", "-1234,50 F", "5 F"];
        for (int row = 0; row < 3; row++)
        {
            var cell = ours.Cells[row, 0];
            Assert.Equal(shown[row], ExcelValueFormatter.FormatCell(cell, ours, 0, version, language));
            if (version is ExcelVersion.Excel101 or ExcelVersion.Excel103 or ExcelVersion.Excel104)
            {
                Assert.Equal(excel.Cells[row, 0].Value, cell.Value);
                Assert.Equal(excel.GetNumberFormat(excel.Cells[row, 0].NumberFormat)!.Body.ToArray(), ours.GetNumberFormat(cell.NumberFormat)!.Body.ToArray());
            }
        }

        if (version == ExcelVersion.Excel103)
        {
            // Intl Currency Comma Settings: the same file opened by a copy of Excel 1.03 whose own INTL 256, the English
            // settings it reads SYLK with, has a decimal comma. Every K value with a point is refused ("Can't read
            // record") and its cell keeps only the format; K5 is read.
            var comma = Load("Excel 1.03/Intl Currency Comma Settings");
            Assert.False(comma.Cells.Find(0, 0) is { HasValue: true });
            Assert.False(comma.Cells.Find(1, 0) is { HasValue: true });
            Assert.Equal(5, comma.Cells[2, 0].Value.Number);
        }
        else if (version == ExcelVersion.Excel150)
        {
            Assert.Equal("1,23F", ExcelValueFormatter.FormatCell(excel.Cells[0, 0], excel, 0, version, language));
        }
    }

    [Theory]
    [InlineData("Excel 1.00/Imports/Name Lost Syntax.txt saved", "FOO", false)]
    [InlineData("Excel 1.00/Imports/Name Kept Syntax.txt saved", "FOO", true)]
    [InlineData("Excel 1.00/Name Kept Typed", "FOO", true)]
    [InlineData("Excel 1.01/Imports/Name Lost Syntax.txt saved", "FOO", false)]
    [InlineData("Excel 1.01/Imports/Name Kept Syntax.txt saved", "FOO", true)]
    [InlineData("Excel 1.03/Imports/Name Lost Syntax.txt saved", "FOO", false)]
    [InlineData("Excel 1.03/Imports/Name Kept Syntax.txt saved", "FOO", true)]
    [InlineData("Excel 1.04/Imports/Name Lost Syntax.txt saved", "FOO", false)]
    [InlineData("Excel 1.04/Imports/Name Kept Syntax.txt saved", "FOO", true)]
    [InlineData("Excel 1.5/Imports/Name Kept Syntax.txt saved", "FOO", true)]
    [InlineData("Excel 1.5/Imports/Name Lost Syntax.txt saved", "FOO", false)]
    [InlineData("Excel 1.00/Imports/S Name Lost Syntax.slk saved", "FOO", false)]
    [InlineData("Excel 1.00/Imports/S Name Kept Syntax.slk saved", "FOO", true)]
    [InlineData("Excel 1.03/Imports/S Name Lost Syntax.slk saved", "FOO", false)]
    [InlineData("Excel 1.03/Imports/S Name Kept Syntax.slk saved", "FOO", true)]
    [InlineData("Excel 1.04/Imports/S Name Lost Syntax.slk saved", "FOO", false)]
    [InlineData("Excel 1.04/Imports/S Name Kept Syntax.slk saved", "FOO", true)]
    [InlineData("Excel 1.01/Imports/Name Lost.txt saved", "GROWTH", false)]
    [InlineData("Excel 1.01/Imports/Name Kept.txt saved", "GROWTH", true)]
    public void ImportedFormulaThatFails_DeletesTheUndefinedNamesEarlierFormulasCall(string sample, string name, bool kept)
    {
        // A formula the compiler cannot finish deletes each undefined name among its tokens that no stored formula uses.
        // During an import no formula is added to its names' lists until the end, so =FOO* after =FOO*2 deletes FOO and
        // =GROWTH({0,1,2}), whose commas the French 1.01 cannot read, deletes the GROWTH =GROWTH(1) calls; the other
        // order keeps the name, as does a formula typed after the import (docs/ExcelBugs.md).
        var document = Load(sample);
        Assert.Equal(kept, document.Names.Exists(n => n.Name == name));
    }

    [Fact]
    public void ImportedFormulaThatFails_LeavesEarlierCallsPointingAtANameMadeLater()
    {
        // =GROWTH({0,1,2}) deletes GROWTH, =LINEST(2) adds LINEST in its memory, and =GROWTH(1) above them is saved as
        // a call to LINEST (`Name Lost Reuse`, French 1.01).
        var document = Load("Excel 1.01/Imports/Name Lost Reuse.txt saved");
        Assert.Equal("=LINEST(1)", document.Cells[0, 0].Formula!.ToText(document));
        Assert.Equal("=LINEST(2)", document.Cells[2, 0].Formula!.ToText(document));
    }

    [Theory]
    [InlineData("Excel 1.04/Imports/Name Lost Syntax.txt saved", "=NAME10*2")]
    [InlineData("Excel 1.5/Imports/Name Lost Syntax.txt saved", "=NAME8*2")]
    [InlineData("Excel 1.04/Imports/SN Min.slk saved", "=NAME8*2")]
    [InlineData("Excel 1.5/Imports/SN Min.slk saved", "=NAME8*2")]
    [InlineData("Excel 1.5/Imports/Name Lost Bar.txt saved", "=BAR*2")]
    [InlineData("Excel 1.5/Imports/SN Min Def First.slk saved", "=Two*2")]
    public void FormulaOnAFreedName_SavesTheWordWhereANameKeepsItsNumber(string sample, string formula)
    {
        // A formula whose name record was freed during the import is saved with the word at offset 4 of that memory:
        // the size of the free block left there, 10 or 8, or the number of a name made later in the same memory (BAR).
        // With the NN record before the cell the formula finds its name (docs/ExcelBugs.md). Excel 1.5's saves were made
        // with the files kept open, since closing them hangs.
        var document = Load(sample);
        Assert.Equal(formula, document.Cells[0, 0].Formula!.ToText(document));
    }

    private static ExcelVersion ExcelVersionFromRelease(string release) => release switch
    {
        "1.01" => ExcelVersion.Excel101,
        "1.03" => ExcelVersion.Excel103,
        "1.04" => ExcelVersion.Excel104,
        _ => ExcelVersion.Excel150,
    };

    // Runs a System probe's Go in the runner and compares column T, the sheet it saved and its two text exports with
    // Excel's, but for Excel 1.01's array constant with points, which Excel reads wrongly (docs/ExcelBugs.md).
    private static void AssertSystemProbe(string input, ExcelVersion version, ExcelLanguage language, string macroSample, string sheetSample,
        (string Sheet, string Text, string TextExport, string Formulas, string FormulasExport) saves)
    {
        var macros = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", input)));
        var saved = new Dictionary<string, byte[]>();
        var runner = new ExcelMacroRunner(macros, version, language)
        {
            MacroError = TestData.Continue,
            WriteFile = (name, bytes) => { saved[name] = bytes; return true; },
        };
        Assert.True(runner.Run(new ExcelCellAddress(0, 19)));
        var excelMacros = Load(macroSample);
        for (int row = 0; row < 400; row++)
        {
            var expected = excelMacros.Cells.Find(row, 19) is { } cell ? cell.Formula?.Result ?? cell.Value : default;
            Assert.Equal($"T{row + 1} {expected}", $"T{row + 1} {runner.GetMacroValue(new ExcelCellAddress(row, 19))}");
        }

        var excel = Load(sheetSample);
        var ours = ExcelDocument.Read(saved[saves.Sheet]);
        Assert.Equal(excel.SystemCode, ours.SystemCode);
        for (int row = 0; row < 60; row++)
        {
            Assert.Equal(Describe(excel, row), Describe(ours, row));
        }

        foreach (var (name, export) in new[] { (saves.Text, saves.TextExport), (saves.Formulas, saves.FormulasExport) })
        {
            string expected = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", export), System.Text.Encoding.Latin1);
            Assert.Equal(expected, System.Text.Encoding.Latin1.GetString(saved[name]));
        }

        string Describe(ExcelDocument document, int row)
            => document.Cells.Find(row, 0) is { HasValue: true } cell
                ? $"A{row + 1} {cell.Value} {document.GetNumberFormat(cell.NumberFormat, language)?.ToText(version, language)} {cell.Formula?.ToText(document, language)}"
                : $"A{row + 1}";
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100, "TRUE")]
    [InlineData(ExcelVersion.Excel101, "VRAI")]
    [InlineData(ExcelVersion.Excel104, "TRUE")]
    public void Layout_ShowsTrueByTheReleasesName(ExcelVersion version, string text)
    {
        // A10 of Random 02 holds TRUE, which the French 1.01's window shows as VRAI (`Render Random 02 1.01`).
        var document = Load("Render Random 02 1.01");
        Assert.Equal(text, ExcelValueFormatter.LayoutCell(document, 9, 0, version)!.Value.Text);
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100, 2)]
    [InlineData(ExcelVersion.Excel104, 3)]
    [InlineData(ExcelVersion.Excel150, 3)]
    public void Open_GainsItsThirdArgumentInExcel104(ExcelVersion version, int maxArguments)
    {
        // From the function tables of Excel 1.00, 1.04 and 1.5 (spec §2.1).
        Assert.Equal(maxArguments, ExcelFunctions.Get(106, version)!.MaxArguments);
        Assert.Equal(version >= ExcelVersion.Excel104, ExcelFunctions.Get(208, version) is not null);
    }

    [Fact]
    public void Excel104_SavesItsChanges()
    {
        // CHANGE.LINK and a three-argument OPEN, re-entered with FORMULA and saved by Excel 1.04 (spec §2.1, §2.3, §5).
        var bytes = Sample("Changes 1.04");
        var document = ExcelDocument.Read(bytes);
        Assert.Equal(ExcelVersion.Excel104, SavedBy(bytes));
        Assert.Equal(209, document.FunctionCount);               // one more than CHANGE.LINK (208)
        Assert.Equal((byte)0, document.SystemCode);
        Assert.Equal([0x42, 0x02, 0xD0], document.Cells["B4"].Formula!.Expression[^3..].ToArray()); // CHANGE.LINK (208) with 2 arguments
        Assert.Equal([0x42, 0x03, 0x6A], document.Cells["B6"].Formula!.Expression[^3..].ToArray()); // OPEN with 3 arguments
    }

    [Fact]
    public void Excel104_WritesTheFunctionCountFromTheFormulas()
    {
        // The library wrote 209 with no function above 207; Excel 1.04 saved it back with 208 (spec §5).
        var bytes = Sample("No New Functions 1.04");
        Assert.Equal(ExcelVersion.Excel104, SavedBy(bytes));
        Assert.Equal(208, ExcelDocument.Read(bytes).FunctionCount);
    }

    [Theory]
    [InlineData("Changes 1.06", 209)]
    [InlineData("No New Functions 1.06", 208)]
    public void Excel106_SavesAs104Does(string sample, int functionCount)
    {
        // The same sheets as the 1.04 experiment, run in Excel 1.06: the same tokens, embedded code (import word
        // 0x740A, so a 1.06 file looks like a 1.04 one) and function-count rule (spec §2.1, §2.3, §5).
        var bytes = Sample(sample);
        var document = ExcelDocument.Read(bytes);
        Assert.Equal(ExcelVersion.Excel104, SavedBy(bytes));
        Assert.Equal(functionCount, document.FunctionCount);
        Assert.Equal((byte)0, document.SystemCode);
        var original = Load(sample.Replace("1.06", "1.04"));
        foreach (var entry in original.Cells.NonEmptyCells)
        {
            int row = entry.Row;
            int column = entry.Column;
            var cell = entry.GetCell();
            if (cell.Formula is { } formula)
            {
                Assert.Equal(
                    FormulaTokens.ClearStaleBytes(formula.Expression),
                    FormulaTokens.ClearStaleBytes(document.Cells[row, column].Formula!.Expression));
            }
        }
    }

    [Theory]
    [InlineData("Chart 102 Categories", 12, 102)]
    [InlineData("Chart 103 Categories", 1, 103)]
    public void Excel15_MarksChartsWithMoreThan102CategoriesAsVersion1(string sample, int version, int categories)
    {
        // Library line charts with 102 and 103 points, opened and saved by Excel 1.5. It writes version 1, which
        // releases before 1.5 refuse, when a chart has more than 102 categories (spec §16.2).
        var document = ChartDocument.Load(SamplePath(sample));
        Assert.Equal(version, document.Version);
        Assert.Equal(categories, document.MainChart.Excel15CategoryCount);
        Assert.Equal(File.ReadAllBytes(SamplePath(sample)), document.ToArray());
    }

    [Fact]
    public void PieExplodedAll_DefaultSeriesFormatHoldsTheExplosion()
    {
        // GALLERY.PIE(4): every slice pulled out by 20%.
        var chart = ChartDocument.Load(SamplePath("Pie Exploded All")).MainChart;
        Assert.Empty(chart.PointFormats);
        Assert.Equal(20, chart.DefaultSeriesFormat.Explosion);
    }

    [Fact]
    public void BarStacked_OverlapsFully()
    {
        // GALLERY.BAR(3): stacked bars, overlapped 100%.
        var chart = ChartDocument.Load(SamplePath("Bar Stacked")).MainChart;
        Assert.True(chart.IsBar);
        Assert.True(chart.IsStacked);
        Assert.Equal(-100, chart.Overlap);
    }

    [Fact]
    public void Combination_OverlayRecordSetsTheFourOptionFlags()
    {
        // COMBINATION(1) on a line chart: a column main chart with a line overlay, which Excel writes first. Its record has (1, 0) at offset 18 and all
        // four option flags (offset 22, bits 11–8) set; the main chart's are clear (spec §16.5).
        var document = ChartDocument.Load(SamplePath("Combination"));
        var overlay = document.OverlayChart!;
        Assert.Equal([0x00, 0x01, 0x00, 0x00, 0x0F, 0x00], overlay.Record[18..24].ToArray());
        Assert.Equal(ChartType.Line, overlay.Type);
        Assert.Equal(ChartType.ColumnOrBar, document.MainChart.Type);
        Assert.Equal(0, document.MainChart.OverlayFlags);
    }

    [Fact]
    public void Combination_OverlaySharesTheMainChartsScale()
    {
        var document = ChartDocument.Load(SamplePath("Combination"));
        Assert.True(document.OverlayChart!.SharesValueAxisScale);
        Assert.True(document.OverlayChart.SharesXAxisScale);
        Assert.False(document.MainChart.SharesValueAxisScale);
        Assert.Equal(0, document.OverlayChart.CategoryCount);
        Assert.Equal(12, document.MainChart.CategoryCount);   // PROFIT CHART's 12 revenue figures
    }

    [Fact]
    public void AreaLabels_LabelEachSeries()
    {
        // GALLERY.AREA(5): one data label per series, from built-in text object -2 (spec §16.8).
        var format = ChartDocument.Load(SamplePath("Area Labels")).MainChart.DefaultSeriesFormat;
        Assert.True(format.SeriesLabel);
        Assert.False(format.PointLabels);
    }

    [Fact]
    public void PiePercentages_LabelEachPoint()
    {
        // GALLERY.PIE(6): a label on every slice, from built-in text object -1, with bit 9 (percentages) too.
        var chart = ChartDocument.Load(SamplePath("Pie Percentages")).MainChart;
        Assert.True(chart.DefaultSeriesFormat.PointLabels);
        Assert.False(chart.DefaultSeriesFormat.SeriesLabel);
        Assert.True(chart.DefaultSeriesFormat.PercentLabels);
    }

    [Fact]
    public void LineLogScale_SetsTheLogarithmicFlag()
    {
        // GALLERY.LINE(6).
        Assert.True(ChartDocument.Load(SamplePath("Line Log Scale")).MainChart.ValueScale.IsLogarithmic);
    }

    [Fact]
    public void Scatter_HasAnXAxisScale()
    {
        // GALLERY.SCATTER(1): the category axis becomes a value axis with its own scale record.
        var chart = ChartDocument.Load(SamplePath("Scatter")).MainChart;
        Assert.Equal(ChartType.Scatter, chart.Type);
        Assert.NotNull(chart.XScale);
    }

    [Fact]
    public void AreaDropLines_SetsTheDropLinePattern()
    {
        // GALLERY.AREA(3): drop lines, the line format at offset 254.
        var chart = ChartDocument.Load(SamplePath("Area Drop Lines")).MainChart;
        Assert.Equal(ChartType.Area, chart.Type);
        Assert.Equal(ChartPattern.Solid, chart.DropLines.Pattern);
    }

    [Theory]
    [InlineData("Colour Formats")]
    [InlineData("Gridline Colour")]
    [InlineData("Frozen Panes")]
    [InlineData("Format Text Section")]
    [InlineData("Format Scaling")]
    public void Excel15Features_SaveAsVersion18(string name)
    {
        // Excel 1.5 saves version 18 for colour or @ number formats, a text section, trailing-comma scaling,
        // gridline colours and frozen panes (spec §2.1).
        Assert.Equal(ExcelFormatVersion.Version18, Load(name).Version);
    }

    [Theory]
    [InlineData("Format Two Sections")]
    [InlineData("SIMUL EQUATIONS Saved")]
    public void Excel15_SavesVersion17WhenNothingNeedsIt(string name)
    {
        // FORMAT.NUMBER("0.0;-0.0"), and Microsoft's version-18 SIMUL EQUATIONS opened and saved in the released
        // Excel 1.5: neither has anything only Excel 1.5 reads, so both save as version 17 (spec §2.1).
        var document = Load(name);
        Assert.Equal(ExcelFormatVersion.Version17, document.Version);
        Assert.Equal(ExcelWindow.StateSize, document.Windows[0].State.Length);
    }

    [Fact]
    public void Excel15_TextSectionFollowsTheOtherThree()
    {
        // FORMAT.NUMBER("0;-0;0;""t"""): the fourth section is the quoted string, 09 01 "t" (spec §7).
        var format = Assert.Single(Load("Format Text Section").NumberFormats);
        Assert.Equal(0x14, format.Descriptor[3]);
        Assert.Equal(3, format.Descriptor[7]);
        Assert.Equal([0x09, 0x01, (byte)'t'], format.Body[0x14..]);
    }

    [Fact]
    public void Excel15_TrailingCommaScalesByAThousand()
    {
        // FORMAT.NUMBER("#,##0,"): the header's third byte is c = b - 3 for the one trailing comma (spec §7).
        var format = Assert.Single(Load("Format Scaling").NumberFormats);
        Assert.Equal([0x03, 0x04, 0x00, 0xFD], format.Body[..4]);
    }

    [Fact]
    public void Excel15_FrozenPanesStoreTheSplitCell()
    {
        // SPLIT(1,2) then FREEZE.PANES(TRUE): frozen, with the split at row 2 and column 1, counting from 0 (spec §13).
        var window = Load("Frozen Panes").Windows[0];
        Assert.True(window.PanesFrozen);
        Assert.Equal((ushort)2, window.FrozenRow);
        Assert.Equal((ushort)1, window.FrozenColumn);
        Assert.Null(window.GridlineColor);
    }

    [Fact]
    public void Excel15_GridlineColour()
    {
        // DISPLAY(FALSE,TRUE,TRUE,TRUE,3): red (spec §13).
        var window = Load("Gridline Colour").Windows[0];
        Assert.Equal(ExcelColor.Red, window.GridlineColor);
        Assert.False(window.PanesFrozen);
    }

    [Fact]
    public void Literals_IntegerConstantsStopAt65535()
    {
        // Excel 1.00: FORMULA("=65535") and FORMULA("=65536") (spec §15.4).
        var document = Load("Literals");
        Assert.Equal([0x1E, 0xFF, 0xFF], document.Cells["C2"].Formula!.Expression.ToArray());
        Assert.Equal(0x1F, document.Cells["C3"].Formula!.Expression[0]);
    }

    [Fact]
    public void Literals_DatesUseThe1904System()
    {
        // Excel 1.00: DATE(1984,1,1) is serial number 29220 (spec §12.3).
        Assert.Equal(29220.0, Load("Literals").Cells["C4"].Value.Number);
    }

    [Fact]
    public void Literals_Excel100CompilesIntersectionsAndDeletedReferences()
    {
        // Excel 1.00 reads a space as the intersection operator: two cells that do not overlap give a memory error
        // holding #NULL!. "=#REF!" is a deleted reference (2A), not the error constant (spec §15.4).
        var document = Load("Literals");
        var intersection = document.Cells["C5"].Formula!;
        Assert.Equal(0x47, intersection.Expression[0]);
        Assert.Equal(0x00, intersection.Expression[2]);
        Assert.Equal(0x0F, intersection.Expression[^1]);
        Assert.Equal(0x4A, document.Cells["C7"].Formula!.Expression[0]);
    }

    [Theory]
    [InlineData("C2", 0x60)]   // =SUM({1,2,3})
    [InlineData("C4", 0x40)]   // ={1,2}+1
    [InlineData("C5", 0x40)]   // ={1,2;3,4}
    [InlineData("C6", 0x60)]   // =TRANSPOSE({1,2})
    public void ArrayConstants_TakeArrayClassOnlyAsArguments(string address, byte token)
    {
        // Excel 1.00 (spec §15.4).
        var document = Load("Array Constants");
        var formula = document.Cells[address].Formula!;
        Assert.Equal(token, formula.Expression.ToArray().First(b => (b & 0x1F) == 0x00 && b >= 0x40));
        Assert.Equal(
            FormulaTokens.ClearStaleBytes(formula.Expression),
            FormulaTokens.ClearStaleBytes(ExcelFormula.Parse(formula.ToText(document), document).Expression));
    }

    [Fact]
    public void FillFormat_StarIsTheRepeatToken()
    {
        // Excel 1.00: FORMAT.NUMBER("*-0") stores 0A 2D (fill with "-"); "\-0" stores the literal 02 2D (spec §7).
        var formats = Load("Fill Format").NumberFormats;
        Assert.Equal([0x03, 0x01, 0x00, 0x00, 0x0A, 0x2D, 0x06, 0x01], formats[0].Body);
        Assert.Equal([0x03, 0x01, 0x00, 0x00, 0x02, 0x2D, 0x06, 0x01], formats[1].Body);
    }

    [Fact]
    public void TableDeletedInput_ShowsRef()
    {
        // Excel 1.00: Y7, the row input of TABLE(Y7,X5), deleted with EDIT.DELETE(2). GET.FORMULA then gives
        // =TABLE(#REF!,R5C24) (spec §12.6).
        var document = Load("Table Deleted Input");
        var formula = document.Cells["B2"].Formula!;
        Assert.True(formula.RowInputDeleted);
        Assert.False(formula.ColumnInputDeleted);
        Assert.Equal("{=TABLE(#REF!,$X$5)}", formula.ToText(document));
    }

    [Fact]
    public void LinkOpen_EntryStillStartsWithZeros()
    {
        // Excel 1.00 saved this with Src, the linked sheet, open (spec §8).
        var bytes = Sample("Link Open");
        var document = ExcelDocument.Read(bytes);
        Assert.Equal(["Src"], document.ExternalDocuments.Select(d => d.Name));
        int name = bytes.AsSpan().IndexOf("\u0003Src"u8);
        Assert.True(name >= 6);
        Assert.Equal(new byte[6], bytes[(name - 6)..name]);
    }

    [Fact]
    public void OverlayAxis_ShowingAnOverlayAxisSetsItsLinePattern()
    {
        // Excel 1.00: Chart > Axes, "Overlay Chart Axis" under Category Axes, on the Combination sample. The overlay's
        // category axis line pattern becomes 1; its option flags do not change (spec §16.5).
        var overlay = ChartDocument.Load(SamplePath("Overlay Axis")).OverlayChart!;
        Assert.Equal(ChartPattern.Solid, overlay.CategoryAxis.Line.Pattern);
        Assert.Equal(ChartPattern.None, overlay.ValueAxis.Line.Pattern);
        Assert.Equal(0x0F, overlay.OverlayFlags);
    }

    [Theory]
    [MemberData(nameof(TestData.AllCharts), MemberType = typeof(TestData))]
    public void ChartSetHeader_EndsWithAByteFromMemoryAnd0x11(string path)
    {
        // The chart-set header's last word is 0xXX11: a byte left over from memory, never 0 in Excel's saves (the same
        // chart saved by 1.00, 1.03 and 1.04 has 0x7D, 0x76 and 0x7C), then 0x11, and before it the number of charts
        // (spec §16.6).
        var document = ChartDocument.Load(SampleFile(path));
        var header = document.RawChartSetHeader;
        Assert.Equal(0x11, header[7]);
        Assert.NotEqual(0, header[6]);
        Assert.Equal(document.Charts.Count, (header[4] << 8) | header[5]);
    }

    [Theory]
    [InlineData("1.00", "Gallery Column 1", true, true)]
    [InlineData("1.03", "Gallery Column 1", true, true)]
    [InlineData("1.04", "Gallery Column 1", true, true)]
    [InlineData("1.5", "Gallery Column 1", false, true)]
    [InlineData("1.00", "Gallery Pie 1", true, true)]
    [InlineData("1.03", "Gallery Pie 1", true, true)]
    [InlineData("1.04", "Gallery Pie 1", true, true)]
    [InlineData("1.5", "Gallery Pie 1", false, false)]
    public void ChartAreaFormat_AutomaticAreaIsClearedOnlyByExcel15sDrawing(string release, string sample, bool chartArea, bool plotArea)
    {
        // Every release sets the automatic-area bit in a new chart's area formats and 1.00 to 1.04 never change it;
        // Excel 1.5 clears it, with the foreground colour set to 1, when it draws an area with no background pattern:
        // every main chart's chart area, and a pie's plot area (spec §16.4).
        var chart = ChartDocument.Load(SampleFile($"Excel {release}/Chart Commands/{sample}")).MainChart;
        Assert.Equal((chartArea, plotArea, true), (chart.ChartArea.AutomaticArea, chart.PlotArea.AutomaticArea, chart.LegendArea.AutomaticArea));
    }

    [Theory]
    [InlineData("1.00")]
    [InlineData("1.03")]
    [InlineData("1.04")]
    [InlineData("1.5")]
    public void NewChart_SetsTheFormatBitsNoReleaseReads(string release)
    {
        // Every release's New sets bit 13 of each area format's flag word and bits 11 and 10 of each line format's word
        // (spec §16.4). No release reads bit 13 or bit 11; bit 10 is the automatic line, which Excel 1.5's Line 4 to 6
        // and Scatter 4 and 5 clear in the gridlines they show.
        var chart = ChartDocument.Load(SampleFile($"Excel {release}/Chart Commands/Gallery Column 1")).MainChart;
        var record = chart.Record;
        foreach (int area in (ReadOnlySpan<int>)[24, 138, 160, 286, 332])
        {
            Assert.True((record[area + 6] & 0x20) != 0, $"area format at {area}");
        }

        foreach (int line in (ReadOnlySpan<int>)[254, 258])
        {
            Assert.Equal(0x0C, record[line + 2] & 0x0C);
        }

        Assert.True(chart.CategoryAxis.Line.Automatic && chart.ValueAxis.MajorGridlines.Automatic);
    }

    [Theory]
    [MemberData(nameof(TestData.AllCharts), MemberType = typeof(TestData))]
    public void ChartSeries_AMultiplanLinkHasASourceDocument(string path)
    {
        // Excel writes the Multiplan mark only for a series with a source document, and writes nothing in its place
        // otherwise (spec §16.9).
        Assert.All(ChartDocument.Load(SampleFile(path)).Series, series => Assert.True(!series.MultiplanLink || series.SourceDocument.Length > 0));
    }

    [Theory]
    [InlineData("1.00")]
    [InlineData("1.03")]
    [InlineData("1.04")]
    [InlineData("1.5")]
    public void NewChart_DoesNotMarkASeriesFromAWorksheetAsAMultiplanLink(string release)
    {
        // New marks a series only when its source document was opened from a SYLK or Multiplan file (spec §16.9).
        foreach (var file in Directory.EnumerateFiles(SampleFile($"Excel {release}/Chart Commands")))
        {
            Assert.All(ChartDocument.Load(file).Series, series => Assert.False(series.MultiplanLink));
        }
    }

    [Theory]
    [InlineData("Excel 1.00/Draw Labels Transparent")]
    [InlineData("Excel 1.00/Draw Labels Plot Pattern Transparent")]
    [InlineData("Excel 1.00/Draw Labels Plot Pattern White Out")]
    [InlineData("Excel 1.5/Draw Labels Transparent 1.5")]
    [InlineData("Excel 1.5/Draw Labels Plot Pattern Transparent 1.5")]
    [InlineData("Excel 1.5/Draw Labels Plot Pattern White Out 1.5")]
    public void ChartText_ExcelKeepsTheLabelBackground(string path)
    {
        // The library set both label templates' backgrounds, and Excel 1.00 and 1.5 drew and saved the charts. Both keep
        // the byte; only 1.5 draws by it, transparent labels erasing nothing behind them (spec §16.4, docs/Display.md).
        var chart = ChartDocument.Load(SampleFile(path)).MainChart;
        var expected = path.Contains("Transparent", StringComparison.Ordinal) ? ChartTextBackground.Transparent : ChartTextBackground.WhiteOut;
        Assert.Equal((expected, expected), (chart.SeriesLabelTemplate.Font.Background, chart.PointLabelTemplate.Font.Background));
    }

    [Theory]
    [MemberData(nameof(TestData.AllCharts), MemberType = typeof(TestData))]
    public void ChartColours_AreBlackWhereNoOneChoseAColour(string path)
    {
        // Excel 1.5's line and point-format colours (spec §16.4, §16.8): Excel writes 0 when it makes a format, and no
        // sample was given a colour in Excel 1.5's Patterns dialogs, so every one is 0 but in the two the library
        // coloured (below).
        if (ColouredByTheLibrary.Any(path.EndsWith))
        {
            return;
        }

        foreach (var chart in ChartDocument.Load(SampleFile(path)).Charts)
        {
            foreach (var format in chart.PointFormats.Prepend(chart.DefaultSeriesFormat))
            {
                Assert.Equal((ExcelColor.Black, ExcelColor.Black, ExcelColor.Black), (format.Line.Color, format.AreaForegroundColor, format.AreaBackgroundColor));
            }

            foreach (var axis in (ReadOnlySpan<ChartAxis>)[chart.CategoryAxis, chart.ValueAxis])
            {
                Assert.Equal((ExcelColor.Black, ExcelColor.Black, ExcelColor.Black), (axis.Line.Color, axis.MajorGridlines.Color, axis.MinorGridlines.Color));
            }

            Assert.Equal((ExcelColor.Black, ExcelColor.Black, ExcelColor.Black), (chart.ChartArea.Border.Color, chart.PlotArea.Border.Color, chart.LegendArea.Border.Color));
        }
    }

    private static readonly string[] ColouredByTheLibrary = ["Draw Colour Series Explicit 1.5", "Draw Colour Gridlines 1.5"];

    [Fact]
    public void ChartColours_ExcelKeepsTheColoursChosen()
    {
        // The library coloured two series' areas and frames, and a chart's gridlines and axes; Excel 1.5 drew them in
        // those colours on the Mac II and saved them as they were (docs/Display.md, "Excel 1.5 in colour").
        var series = ChartDocument.Load(SampleFile("Excel 1.5/Draw Colour Series Explicit 1.5")).MainChart.PointFormats;
        Assert.Equal(
            [(ChartPattern.Gray, ExcelColor.Blue, ExcelColor.Yellow, ExcelColor.Red), (ChartPattern.LightGray, ExcelColor.Magenta, ExcelColor.Magenta, ExcelColor.Green)],
            series.OrderBy(f => f.SeriesOrPoint).Select(f => (f.AreaPattern, f.AreaForegroundColor, f.AreaBackgroundColor, f.Line.Color)));
        var chart = ChartDocument.Load(SampleFile("Excel 1.5/Draw Colour Gridlines 1.5")).MainChart;
        Assert.Equal((ExcelColor.Red, ExcelColor.Blue, ExcelColor.Green), (chart.ValueAxis.MajorGridlines.Color, chart.ValueAxis.Line.Color, chart.CategoryAxis.Line.Color));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    [InlineData(5)]
    [InlineData(8)]
    [InlineData(12)]
    [InlineData(13)]
    [InlineData(16)]
    [InlineData(28)]
    public void ChartSeries_ExcelOpensAMicrosoftChartFilesReferencesByTheirText(int version)
    {
        // Library charts of each version, their series marked as Multiplan links with no categories reference, opened
        // and saved by Excel 1.00 (`Chart Version` samples). For a version without bit 3, other than 2 and 3, Excel took
        // the empty reference as the chart's own data and the values' R1C1 text as a formula, and saved those kinds;
        // otherwise it kept the stored ones (spec §16.9).
        var saved = ChartDocument.Load(SampleFile($"Excel 1.00/Chart Version {version:00}")).Series[0];
        var built = ChartSeries.Create("S", [1, 2, 3, 4], "Data", "R1C1:R1C4");
        built.MultiplanLink = true;
        var opened = new ChartDocument { Version = (ushort)version }.OpenedVersion;
        Assert.Equal((saved.CategoriesHeldAs, saved.ValuesHeldAs), (built.GetCategoriesHeldAs(opened), built.GetValuesHeldAs(opened)));
        Assert.Equal("Data", built.GetSourceDocument(opened));
    }

    [Theory]
    [InlineData("1.00", ChartTextBackground.Automatic)]
    [InlineData("1.03", ChartTextBackground.Automatic)]
    [InlineData("1.04", ChartTextBackground.Automatic)]
    [InlineData("1.5", ChartTextBackground.WhiteOut)]
    public void NewChart_Excel15WhitesOutTheSeriesLabels(string release, ChartTextBackground series)
    {
        // Excel 1.5's New gives built-in text object −2, the template for series data labels, a white-out background;
        // every release gives both templates the automatic colour, which 1.00 to 1.04 never read (spec §16.4, §16.5).
        var chart = ChartDocument.Load(SampleFile($"Excel {release}/Chart Commands/Gallery Column 1")).MainChart;
        Assert.Equal((series, ChartTextBackground.Automatic), (chart.SeriesLabelTemplate.Font.Background, chart.PointLabelTemplate.Font.Background));
        Assert.True(chart.SeriesLabelTemplate.Font.AutomaticColor && chart.PointLabelTemplate.Font.AutomaticColor);
        Assert.Equal((ExcelColor.Black, ExcelColor.Black), (chart.SeriesLabelTemplate.Font.Color, chart.PointLabelTemplate.Font.Color));
    }

    [Theory]
    [MemberData(nameof(TestData.AllCharts), MemberType = typeof(TestData))]
    public void ChartAreaFormat_Excel15DrawsEveryChartAreaWithoutAutomaticArea(string path)
    {
        // Excel 1.5 draws each main chart's chart area before it saves it, clearing the automatic-area bit of an area
        // with no background pattern or with its two colours the same and giving it background colour 1 (spec §16.4).
        var area = ChartDocument.Load(SampleFile(path)).MainChart.ChartArea;
        if (!path.StartsWith("Excel 1.5/", StringComparison.Ordinal)
            || (area.BackgroundPattern != ChartPattern.None && area.ForegroundColor != area.BackgroundColor))
        {
            return;
        }

        Assert.False(area.AutomaticArea);
        Assert.Equal(ExcelColor.White, area.BackgroundColor);
    }

    [Theory]
    [MemberData(nameof(TestData.AllCharts), MemberType = typeof(TestData))]
    public void ChartLayout_DrawingRectangleIsCentredInTheWindow(string path)
    {
        // Each margin is half what the chart area leaves of the window's drawing size, rounded down, so an odd twip
        // left over goes above and left of the chart area (spec §16.5, §16.6). Excel draws the chart area's foot the top
        // margin up from the drawing's foot, which the Geneva 9 windows' screens show (docs/Display.md).
        var document = ChartDocument.Load(SampleFile(path));
        var chart = document.MainChart;
        Assert.Equal(((document.ChartHeight - chart.ChartArea.Box.Height) / 2, (document.ChartWidth - chart.ChartArea.Box.Width) / 2),
            ((int)chart.DrawingMargins.Top, (int)chart.DrawingMargins.Left));
    }

    [Fact]
    public void ChartLayout_ValueAxisLineIsAtThePlotAreasLeftEdge()
    {
        // PROFIT CHART's value axis crosses before the first category (spec §16.5).
        var chart = ChartDocument.Load(SamplePath("PROFIT CHART")).MainChart;
        Assert.Equal(chart.PlotArea.Box.Left, chart.ValueAxis.LineAt);
    }

    [Fact]
    public void PointFormats_SingleSeriesChartsKeyThemByPoint()
    {
        // Pie format 3 pulls out the first slice: the override's series byte holds point 0 (spec §16.8).
        var chart = ChartDocument.Load(SamplePath("Pie Exploded")).MainChart;
        Assert.Equal(0, chart.PointFormats[0].SeriesOrPoint);
    }

    [Fact]
    public void Arrow_IsAFreeObjectWithTwoEnds()
    {
        // Excel 1.00: Chart > Add Arrow on PROFIT CHART, whose own fifth text object is already an arrow (spec §16.7).
        var texts = ChartDocument.Load(SamplePath("Arrow")).MainChart.Texts;
        Assert.Equal(6, texts.Count);
        Assert.All(texts.Take(4), t => Assert.False(t.IsArrow));
        Assert.All(texts.Skip(4), t =>
        {
            Assert.True(t.IsArrow);
            Assert.Equal(ChartTextKind.FreeText, t.Kind);
            Assert.True(t.IsAutomaticText);
            Assert.Null(t.Text);
        });
        Assert.True(ChartDocument.Load(SamplePath("PROFIT CHART")).MainChart.Texts[4].IsArrow);
    }

    [Theory]
    [InlineData("Library Column")]
    [InlineData("Library Line")]
    [InlineData("Library Pie")]
    [InlineData("Library Scatter")]
    public void LibraryCharts_SeriesHeaderMatchesExcels(string name)
    {
        // Charts built with ChartDocument.Create and ChartSeries.Create, which Excel 1.00 drew and saved. Excel's series
        // header matches the library's apart from bytes 22–25, which it copies from memory, and so does the default
        // series format (spec §16.8, §16.9).
        var saved = ChartDocument.Load(SamplePath(name)).Series[0];
        var built = ChartDocument.Create(ChartType.Line);
        built.Series.Add(ChartSeries.Create(saved.Name, saved.Values.Select(v => v.ToDouble()), saved.SourceDocument, saved.ValuesReference));
        var ours = ChartDocument.Read(built.ToArray()).Series[0];
        var a = ours.Header.ToArray();
        var b = saved.Header.ToArray();
        a.AsSpan(22, 4).Clear();
        b.AsSpan(22, 4).Clear();
        Assert.Equal(b, a);
        Assert.Equal(saved.FirstLabel, ours.FirstLabel);
        var excelChart = ChartDocument.Load(SamplePath(name)).MainChart;
        Assert.Equal(excelChart.Record[366..378], Chart.Create(excelChart.Type).Record[366..378]);
    }

    [Fact]
    public void TableRelinked_SavedLinkIsCleared()
    {
        // Excel 1.00 opened a table whose record had 00 01 00 at offset 6 (a list link) and saved it back with zeros.
        // Byte 14's low bits came back as 0E (spec §12.6).
        var formula = Load("Table Relinked").Cells["B6"].Formula!;
        var record = formula.Fixups.Slice(3, 18).ToArray();
        Assert.Equal(new byte[3], record[6..9]);
        Assert.Equal(0xCE, record[14]);
    }

    [Theory]
    [InlineData("Arrow", 4, ChartPattern.Solid, ChartLineWeight.Hairline, ArrowHeadWidth.Medium, ArrowHeadLength.Short, ArrowHeadStyle.Filled)]
    [InlineData("Arrow Patterns", 5, ChartPattern.DarkGray, ChartLineWeight.Medium, ArrowHeadWidth.Narrow, ArrowHeadLength.Long, ArrowHeadStyle.Open)]
    [InlineData("Arrow Heads", 5, ChartPattern.DarkGray, ChartLineWeight.Medium, ArrowHeadWidth.Narrow, ArrowHeadLength.None, ArrowHeadStyle.None)]
    public void Arrows_PatternWeightAndHead(string name, int index, ChartPattern pattern, ChartLineWeight weight, ArrowHeadWidth width, ArrowHeadLength length, ArrowHeadStyle style)
    {
        // PROFIT CHART's arrow, and an arrow set in Format > Patterns in Excel 1.00: long and open, then no head
        // (spec §16.7).
        var arrow = ChartDocument.Load(SamplePath(name)).MainChart.Texts[index];
        Assert.True(arrow.IsArrow);
        Assert.Equal(pattern, arrow.ArrowLine.Pattern);
        Assert.Equal(weight, arrow.ArrowLine.Weight);
        Assert.Equal(width, arrow.HeadWidth);
        Assert.Equal(length, arrow.HeadLength);
        Assert.Equal(style, arrow.HeadStyle);
    }

    [Fact]
    public void PointMarkers_OverridesAreKeyedByPoint()
    {
        // Excel 1.00: Format > Patterns on two markers of PROFIT CHART's single series, choosing X. Each override
        // record holds the point number and marker 7; the series keeps its hollow diamonds (spec §16.8).
        var chart = ChartDocument.Load(SamplePath("Point Markers")).MainChart;
        Assert.Equal(ChartMarker.Diamond, chart.DefaultSeriesFormat.Marker);
        Assert.Equal([8, 10], Enumerable.Range(0, chart.PointFormats.Count).Select(i => (int)chart.PointFormats[i].SeriesOrPoint));
        Assert.All(Enumerable.Range(0, chart.PointFormats.Count), i => Assert.Equal(ChartMarker.X, chart.PointFormats[i].Marker));
    }

    [Fact]
    public void ColumnFill_OverrideHoldsBorderAndArea()
    {
        // Excel 1.00: Format > Patterns on the first series of a column chart: vertical stripes, a grey thick border
        // (spec §16.8). Bytes 5, 9 and 10 stay 0.
        var chart = ChartDocument.Load(SamplePath("Column Fill")).MainChart;
        var format = chart.PointFormats[0];
        Assert.Equal(0, format.SeriesOrPoint);
        Assert.Equal(ChartPattern.VerticalStripes, format.AreaPattern);
        Assert.False(format.AutomaticArea);
        Assert.Equal(ChartPattern.Gray, format.Line.Pattern);
        Assert.Equal(ChartLineWeight.Thick, format.Line.Weight);
        Assert.False(format.AutomaticLine);
        var bytes = chart.PointFormats[0].ToArray();
        Assert.Equal(new byte[3], new[] { bytes[5], bytes[9], bytes[10] });
    }

    [Fact]
    public void EmptyArguments_CompileEverywhereButSeriesIsRefused()
    {
        // Excel 1.00 macro sheet, formulas entered with FORMULA (spec §15.3). An empty argument compiles to 16 whether
        // or not the function's type byte has 0x80; SERIES (flag 0x02) is refused, leaving C6 empty.
        var document = Load("Empty Arguments");
        Assert.Equal([0x1E, 0x00, 0x01, 0x16, 0x41, 0x1B], document.Cells["C2"].Formula!.Expression.ToArray());
        Assert.Equal(1, document.Cells["C2"].Value.Number);                    // ROUND(1,) is ROUND(1,0)
        Assert.Equal(ExcelError.Value, document.Cells["C3"].Value.Error);      // MID("abc",,1): start 0
        Assert.Equal(ExcelCellType.Empty, document.Cells["C6"].Type);
    }

    [Fact]
    public void Excel15_FunctionsFrom256UseTheHighTokens()
    {
        // Every formula of functions 256–291 from tests/Data/formulas-1.5.txt, re-entered by Excel 1.5: LEFT (256)
        // with one argument is 3A (value class 5A), 1, 00, and the count is the highest function used plus 1 (spec §5, §15.2).
        var document = Load("Functions 256 And Up");
        Assert.Equal([0x44, 0xC0, 0x00, 0x00, 0x5A, 0x01, 0x00], document.Cells["B4"].Formula!.Expression.ToArray());
        Assert.Equal(292, document.FunctionCount);
        Assert.Empty(document.ExtraFunctionNames);
    }

    [Fact]
    public void Excel15_SavesDataDeleteDialogInTheFixedForm()
    {
        // formulas-1.5 sheet 5 re-entered in Excel 1.5: DATA.DELETE?() comes back as 41 82 (spec §15.4).
        Assert.Equal([0x41, 0x82], Load("Formulas 1.5 Sheet 5").Cells["B38"].Formula!.Expression.ToArray());
    }

    [Fact]
    public void Excel15_ArrayFormulaOperandsTakeArrayClassOnlyInsideArrayArguments()
    {
        // formulas-1.5 sheet 2 re-entered in Excel 1.5 with FORMULA.ARRAY (spec §15.4).
        var document = Load("Formulas 1.5 Sheet 2");
        Assert.Equal(0x45, document.Cells["B60"].Formula!.SharedExpression[0]);   // {=A1:A2*2}
        Assert.Equal(0x65, document.Cells["B64"].Formula!.SharedExpression[0]);   // {=SUM(A1:A2*B1:B2)}
    }

    [Fact]
    public void ArrayFormulaOperands_TakeValueClassAtTheTop()
    {
        // Excel 1.00 re-entering array formulas with FORMULA.ARRAY: an operator at the top of an array formula
        // leaves its operands in value class, as Excel 1.5 does (spec §15.4).
        var document = Load("Array Formula Classes");
        Assert.Equal(0x45, document.Cells["B4"].Formula!.SharedExpression[0]);    // {=A1:A2*2}
        Assert.Equal(0x45, document.Cells["B10"].Formula!.SharedExpression[0]);   // {=A1:B1+A2:B2}
        Assert.Equal(0x45, document.Cells["B12"].Formula!.SharedExpression[0]);   // {=-A1:A2}
    }

    [Theory]
    [InlineData("B8", 0x41)]    // =IF(A1,NOW()): NOW in value class
    [InlineData("B21", 0x41)]   // =IF(ISERROR(A1),1), typed: ISERROR in value class
    [InlineData("B22", 0x41)]   // =IF(A1,GOTO(B1)), typed: GOTO in value class
    public void IfArguments_FollowTheArgumentRules(string address, byte expected)
    {
        // Excel 1.00 compiling through FORMULA and by typing (spec §15.4).
        var expression = Load("If Classes").Cells[address].Formula!.Expression.ToArray();
        Assert.Contains(expected, expression.Where(b => (b & 0x9F) is 0x01 or 0x02));
        Assert.DoesNotContain(expression, b => b is 0x21 or 0x22);
    }

    // Every number format the library knows, by the text Excel's TEXT function was given for it.
    private static Dictionary<string, ExcelNumberFormat> FormatsByText()
    {
        var formats = new Dictionary<string, ExcelNumberFormat>();
        foreach (var format in ExcelNumberFormat.BuiltIn.Concat(TestData.AllSamples()
            .Select(s => File.ReadAllBytes(TestData.SampleFile(s))).Where(b => b[0] == 0x53)
            .SelectMany(b => ExcelDocument.Read(b).NumberFormats)))
        {
            formats.TryAdd(format.ToText(), format);
        }

        // The date-limit run's format, which no sample stores: m/d/yy h:mm:ss in tokens.
        var dateTime = new ExcelNumberFormat(
            [0, 0, 0, 16, 16, 16, 1], Convert.FromHexString("0F022F0B022F190220130 23A16023A18".Replace(" ", "")));
        formats.TryAdd(dateTime.ToText(), dateTime);
        return formats;
    }

    [Theory]
    [InlineData("TEXT Formats 1")]
    [InlineData("TEXT Formats 2")]
    [InlineData("TEXT Date Limits")]
    [InlineData("TEXT Formats 1.5")]
    public void NumberFormats_MatchExcelsText(string name)
    {
        // Each row: a format's text, a value and =TEXT(value,format), recalculated by Excel 1.00 or 1.5. TEXT gives
        // #VALUE! for General and fills, and for dates past 6 February 2040, where the library shows General.
        var formats = FormatsByText();
        var document = Load(name);
        int compared = 0;
        for (int row = 0; row < document.Cells.RowCount; row++)
        {
            if (document.Cells.Find(row, 2)?.Formula?.Result is not { Kind: ExcelValueKind.Text } result)
            {
                continue;
            }

            var format = formats[document.Cells[row, 0].TextValue!];
            Assert.Equal(result.Text, format.Format(document.Cells[row, 1].NumberValue));
            compared++;
        }

        Assert.NotEqual(0, compared);
    }

    [Theory]
    [InlineData("TEXT Digits 1")]
    [InlineData("TEXT Digits 2")]
    [InlineData("TEXT Digits 3")]
    public void NumberFormats_ShowExcelsFourteenDigits(string name)
    {
        // Each row: a format's text, a value and =TEXT(value,format), recalculated by Excel 1.00. The values are ones
        // whose binary expansion, 14-digit conversion or rounding ties tell the rules apart: a format shows the 14
        // significant digits of Excel's decimal conversion, a tie at the 14th rounding down, then rounds them half up
        // to its places (docs/Display.md). TEXT gives #VALUE! for text longer than 255 characters (1E+300 written out).
        var document = Load(name);
        int compared = 0;
        for (int row = 0; row < document.Cells.RowCount; row++)
        {
            if (document.Cells.Find(row, 2)?.Formula?.Result is not { } result)
            {
                continue;
            }

            string text = ExcelNumberFormat.Parse(document.Cells[row, 0].TextValue).Format(document.Cells[row, 1].NumberValue);
            if (result.Kind == ExcelValueKind.Error)
            {
                Assert.Equal(ExcelError.Value, result.Error);
                Assert.True(text.Length > 255, text);
            }
            else
            {
                Assert.Equal(result.Text, text);
                compared++;
            }
        }

        Assert.True(compared > 70);
    }

    [Theory]
    [InlineData("General As Text")]
    [InlineData("General As Text 2")]
    [InlineData("General As Text 1.5")]
    [InlineData("General As Text 2 1.5")]
    public void General_MatchesExcelsNumberToText(string name)
    {
        // =""&B1 in Excel 1.00 and 1.5: 14 significant digits, written in full from 1E-18 to below 1E+20 (docs/Display.md). The exact
        // half 99999999999999.5 is the one value Excel rounds down.
        var document = Load(name);
        for (int row = 0; row < document.Cells.RowCount; row++)
        {
            if (document.Cells.Find(row, 2)?.Formula is not { } formula || document.Cells[row, 1].NumberValue == 99999999999999.5)
            {
                continue;
            }

            Assert.Equal(formula.Result.Text, ExcelValueFormatter.FormatGeneral(document.Cells[row, 1].NumberValue));
        }
    }
    [Theory]
    [InlineData("Constant Cells")]
    [InlineData("Constant Cells 1.5")]
    public void ConstantCells_TrueFalseAndErrorsAreType4(string name)
    {
        // Excel 1.00 and 1.5: FORMULA("TRUE") in D1 and FORMULA("#REF!") in D2 (spec §9). Word 0 holds a kind byte,
        // 0 for TRUE or FALSE and 1 for an error, then the value or the error code, like BIFF2's BOOLERR.
        var document = Load(name);
        var d1 = document.Cells["D1"];
        Assert.Equal(ExcelCellType.BooleanOrError, d1.Type);
        Assert.False(d1.IsError);
        Assert.True(d1.BooleanValue);
        Assert.Equal(true, d1.Value);
        Assert.Equal("TRUE", ExcelValueFormatter.FormatCell(d1, document));

        var d2 = document.Cells["D2"];
        Assert.True(d2.IsError);
        Assert.Equal(ExcelError.Reference, d2.Error);
        Assert.Equal(ExcelError.Reference, d2.Value.Error);
        Assert.Equal("#REF!", d2.ToString());
        Assert.Equal("#REF!", ExcelValueFormatter.FormatCell(d2, document));
    }

    [Theory]
    [InlineData("Constant Cells")]
    [InlineData("Constant Cells 1.5")]
    public void ConstantCells_IntegersAreUnsigned(string name)
    {
        // Typed 7, -7, 32767, 40000 and 0 in D3:D7: whole numbers from 0 to 65535 are integer cells, Excel shows
        // 40000 for D6, and a negative number is a number cell (spec §9).
        var document = Load(name);
        Assert.Equal(7, document.Cells["D3"].IntegerValue);
        Assert.Equal(ExcelCellType.Number, document.Cells["D4"].Type);
        Assert.Equal(-7.0, document.Cells["D4"].NumberValue);
        Assert.Equal(32767, document.Cells["D5"].IntegerValue);
        Assert.Equal(40000, document.Cells["D6"].IntegerValue);
        Assert.True(document.Cells["D6"].TryGetNumber(out double d6));
        Assert.Equal(40000.0, d6);
        Assert.Equal(0, document.Cells["D7"].IntegerValue);

        var cell = TestData.NewCell();
        cell.SetValue(-7);
        Assert.Equal(ExcelCellType.Number, cell.Type);
        cell.SetValue(40000);
        Assert.Equal(ExcelCellType.Integer, cell.Type);
    }

    [Fact]
    public void ArrayConstants_HoldTrueFalseAndErrors()
    {
        // Elements of type 4 (TRUE, FALSE) and 16 (an error) hold the value in their second byte, as BIFF's types 4
        // and 16 do (spec §12.5).
        var worksheet = Load("Constant Cells");
        var e1 = worksheet.Cells["E1"].Formula!;
        Assert.Equal("={1,FALSE;#DIV/0!,\"b\"}", e1.ToText(worksheet));
        var parsed = ExcelFormula.Parse("={1,FALSE;#DIV/0!,\"b\"}", worksheet);
        Assert.Equal(e1.Expression[..4].ToArray(), parsed.Expression[..4].ToArray());   // the rest is left over from memory
        Assert.Equal(e1.Fixups.ToArray(), parsed.Fixups.ToArray());
        Assert.Equal(true, worksheet.Cells["E2"].Value);

        var macros = Load("Array Constant Types");
        Assert.Equal("={TRUE,#N/A,\"a\",1}", macros.Cells["D1"].Formula!.ToText(macros));
        Assert.Equal("{FALSE,#REF!}", macros.Names.Single(n => n.Name == "ArrName").GetDefinitionText(macros));
    }

    [Theory]
    [InlineData("Relative Names")]
    [InlineData("Relative Names 1.5")]
    public void RelativeNames_HoldOffsetsFromTheCellThatUsesThem(string name)
    {
        // With D5 active: DEFINE.NAME("Up3","=R[-3]C[-2]"), "UpArea" R[-3]C[-2]:R[-2]C[-2], "Up1Abs" R[-1]C2 and
        // "Left" R5C[-2]. A relative row or column is stored as an offset (spec §11), so =Up3 in D5 is B2 (11) and
        // in D6 is B3 (22); =Up1Abs in F5 is B4 (33) and in F6 is B5 (44).
        var document = Load(name);
        var d5 = new ExcelCellAddress(4, 3);
        var names = document.Names.ToDictionary(n => n.Name);
        Assert.Equal([0x2C, 0xFF, 0xFD, 0xFE], names["Up3"].Definition.ToArray());
        Assert.Equal("B2", names["Up3"].GetDefinitionText(document, d5));
        Assert.Equal("IU16382", names["Up3"].GetDefinitionText(document));
        Assert.Equal("B2:B3", names["UpArea"].GetDefinitionText(document, d5));
        Assert.Equal("$B4", names["Up1Abs"].GetDefinitionText(document, d5));
        Assert.Equal("B$5", names["Left"].GetDefinitionText(document, d5));
        Assert.Equal(11.0, document.Cells["D5"].Formula!.Result.Number);
        Assert.Equal(22.0, document.Cells["D6"].Formula!.Result.Number);
        Assert.Equal(33.0, document.Cells["F5"].Formula!.Result.Number);
        Assert.Equal(44.0, document.Cells["F6"].Formula!.Result.Number);

        foreach (var (defined, text) in new[] { ("Up3", "=B2"), ("UpArea", "=B2:B3"), ("Up1Abs", "=$B4"), ("Left", "=B$5") })
        {
            var copy = new ExcelDefinedName(defined);
            copy.SetDefinition(text, d5, document);
            Assert.Equal(names[defined].Definition, copy.Definition);
        }
    }

    [Fact]
    public void RecalculationOrder_FollowsDependencies()
    {
        // Every formula marked waiting (offset 8 = FF FF) with a stored 0, opened by Excel 1.00: one recalculation
        // gets chains right whichever way they run (docs/Calculation.md).
        var document = Load("Recalculation Order");
        for (int row = 1; row <= 9; row++)
        {
            Assert.Equal(11 - row, document.Cells[$"A{row}"].Formula!.Result.Number);   // A1 = A2+1 … A10 = 1
            Assert.Equal(row + 1, document.Cells[$"B{row + 1}"].Formula!.Result.Number); // B1 = 1, B2 = B1+1 …
        }

        Assert.Equal(12, document.Cells["C1"].Formula!.Result.Number);  // =D1*2, D1 =E1*2, E1 3
        Assert.Equal(180, document.Cells["C3"].Formula!.Result.Number); // =SUM of four formulas
        Assert.Equal(15, document.Cells["C8"].Formula!.Result.Number);  // =E8+C9 with E8 and C9 formulas
    }

    [Fact]
    public void CircularReference_WithoutIteration_KeepsTheValues()
    {
        // A1 = B1+1, B1 = A1+1 and A3 = A1*10, all waiting with stored 0: none is calculated.
        var document = Load("Circular No Iteration");
        Assert.All(["A1", "B1", "A3"], a => Assert.Equal(0, document.Cells[a].Formula!.Result.Number));
    }

    [Theory]
    [InlineData("Iteration Count", 100, 0.001, 100)]                // A1 = A1+1: exactly the maximum iterations
    [InlineData("Iteration Five", 5, 0.001, 5)]
    [InlineData("Iteration Converge", 100, 0.001, 1.9990234375)]    // A1 = A1/2+1: stops after 11, change < 0.001
    [InlineData("Iteration Big Change", 100, 0.5, 1.75)]            // a change of exactly 0.5 does not stop it
    public void Iteration_StopsAsExcelDoes(string sample, int maxIterations, double maxChange, double a1)
    {
        // CALCULATION(1,TRUE,max,change), then FORMULA in A1 (docs/Calculation.md).
        var document = Load(sample);
        Assert.True(document.State.Iteration);
        Assert.Equal(maxIterations, document.State.MaxIterations);
        Assert.Equal(maxChange, document.State.MaxChange);
        Assert.Equal(a1, document.Cells["A1"].Formula!.Result.Number);
    }

    [Fact]
    public void Iteration_GoesRowByRow()
    {
        // B1 = A1+1 already there, A1 = B1+1 entered: each of 100 iterations does A1, then B1, as it does with B1 entered
        // last (`Loop Entered Last`).
        var document = Load("Iteration Pair");
        Assert.Equal(199, document.Cells["A1"].Formula!.Result.Number);
        Assert.Equal(200, document.Cells["B1"].Formula!.Result.Number);
    }

    // The inputs of the experiments listed in a file of tests/Data that Excel ran and saved in a folder of samples, in each
    // release that ran them: "## name", then "cell<TAB>value, formula or format" and "!<TAB>command" lines.
    private static TheoryData<string, ExcelVersion> CommandExperiments(string list, string folder)
    {
        var data = new TheoryData<string, ExcelVersion>();
        foreach (string name in File.ReadLines(DataFile(list)).Where(l => l.StartsWith("## ", StringComparison.Ordinal)).Select(l => l[3..]))
        {
            foreach (var version in (ExcelVersion[])[ExcelVersion.Excel100, ExcelVersion.Excel150])
            {
                if (File.Exists(TestData.SampleFile(CommandSample(folder, name, version))))
                {
                    data.Add(name, version);
                }
            }
        }

        return data;
    }

    private static string DataFile(string name) => Path.Combine(AppContext.BaseDirectory, "Data", name);

    private static string CommandSample(string folder, string name, ExcelVersion version)
        => $"Excel {(version == ExcelVersion.Excel100 ? "1.00" : "1.5")}/{folder}/{name}";

    // Builds the sheet of an experiment, a macro sheet for one named for it, and runs its commands, as Excel opened it, ran
    // them and saved it.
    private static ExcelDocument RunCommands(string list, string name, ExcelVersion version)
    {
        var sheet = name.EndsWith(" Macro", StringComparison.Ordinal) ? ExcelDocument.CreateMacroSheet() : ExcelDocument.CreateWorksheet();
        if (version >= ExcelVersion.Excel150)
        {
            sheet.Version = ExcelFormatVersion.Version18;
        }

        var commands = new List<string>();
        var formats = new Dictionary<string, int>();
        foreach (string line in File.ReadLines(DataFile(list)).SkipWhile(l => l != "## " + name).Skip(1).TakeWhile(l => !l.StartsWith("## ", StringComparison.Ordinal)))
        {
            string[] parts = line.Split('\t');
            if (parts[0] != "!" && parts[1].Contains('!') && sheet.ExternalDocuments.Count == 0)
            {
                sheet.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
            }

            switch (parts[1])
            {
                case var command when parts[0] == "!":
                    commands.Add(command);
                    break;
                case ['{', ..] array:
                    sheet.SetArrayFormula(ExcelRange.Parse(parts[0]), array);
                    break;
                case ['=', ..] text:
                {
                    var formula = ExcelFormula.Parse(text, sheet);
                    formula.SetResult(0);
                    sheet.Cells[parts[0]].SetFormula(formula);
                    break;
                }

                case ['f', 'o', 'r', 'm', 'a', 't', ' ', .. var format]:
                    if (!formats.TryGetValue(format, out int index))
                    {
                        formats[format] = index = sheet.AddNumberFormat(format, version);
                    }

                    sheet.Cells[parts[0]].NumberFormat = index;
                    break;
                default:
                    sheet.Cells[parts[0]].SetValue(double.Parse(parts[1], System.Globalization.CultureInfo.InvariantCulture));
                    break;
            }
        }

        if (sheet.Kind == ExcelDocumentKind.Worksheet)
        {
            sheet.State.RecalculationState = ExcelRecalculationState.Needed;
            new ExcelCalculator(sheet, version).RecalculateOpened();
            sheet.State.RecalculationState = ExcelRecalculationState.Clean;
        }

        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < commands.Count; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(commands[i], macros));
        }

        // Saving recalculates after a change with calculation manual (`Precision Manual`).
        macros.Cells[commands.Count, 0].SetFormula(ExcelFormula.Parse("=SAVE.AS(\"Test:Saved\")", macros));
        macros.Cells[commands.Count + 1, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        byte[]? saved = null;
        var runner = new ExcelMacroRunner(macros, version)
        {
            MacroError = TestData.Continue,
            ActiveDocument = sheet,
            WriteFile = (_, bytes) => { saved = bytes; return true; },
        };
        runner.Windows.AddRange(["Test:" + name, "Driver"]);
        Assert.True(runner.Run("Go"));
        return ExcelDocument.Read(saved!);
    }

    private const string CircularReferencesList = "circular-references.txt", CircularReferencesFolder = "Circular References";

    public static TheoryData<string, ExcelVersion> CircularReferences() => CommandExperiments(CircularReferencesList, CircularReferencesFolder);

    [Theory]
    [MemberData(nameof(CircularReferences))]
    public void CircularReferences_AreWorkedOutAsExcelDoes(string name, ExcelVersion version)
    {
        // With iteration off the formulas in a loop, and those that depend on one, keep their 0, an array formula's elements
        // one by one; with it on they are worked out row by row until no number changes by the maximum change, and again at
        // each later recalculation. With precision as displayed the rounded results are compared (`Loop Displayed`: =A1/3+1
        // formatted 0.0 is 1, 1.3, 1.4, 1.5 and 1.5 again).
        var excel = Load(CommandSample(CircularReferencesFolder, name, version));
        Assert.Equal(FormulaResults(excel), FormulaResults(RunCommands(CircularReferencesList, name, version)));
    }

    private const string PrecisionList = "precision-as-displayed.txt", PrecisionFolder = "Precision As Displayed";

    public static TheoryData<string, ExcelVersion> PrecisionAsDisplayed() => CommandExperiments(PrecisionList, PrecisionFolder);

    [Theory]
    [MemberData(nameof(PrecisionAsDisplayed))]
    public void PrecisionAsDisplayed_RoundsWhatExcelRounds(string name, ExcelVersion version)
    {
        // PRECISION(FALSE) rounds every number constant to its cell's format for good and every formula's result as it is
        // stored; later entries, Format Number and Paste Special's arithmetic round too. Each number is compared to the bit.
        var excel = Load(CommandSample(PrecisionFolder, name, version));
        Assert.Equal(Contents(excel), Contents(RunCommands(PrecisionList, name, version)));
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100)]
    [InlineData(ExcelVersion.Excel150)]
    public void PrecisionAsDisplayed_RoundsWhatARunningMacroWorksOut(ExcelVersion version)
    {
        // Precision Run Macro, run with precision as displayed: =2/3 in A1, formatted 0.0, is 0.7 to the cells after it.
        var excel = Load(CommandSample(PrecisionFolder, "Precision Run Macro", version));
        Assert.False(excel.State.FullPrecision);
        Assert.Equal((0.7, 70, 1), (excel.Cells["A1"].Value.Number, excel.Cells["A2"].Value.Number, excel.Cells["A4"].Value.Number));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, excel);
        excel.Names.Add(go);
        var runner = new ExcelMacroRunner(excel, version) { MacroError = TestData.Continue, ActiveDocument = ExcelDocument.CreateWorksheet() };
        Assert.True(runner.Run("Go"));
        foreach (string cell in new[] { "A1", "A2", "A3", "A4" })
        {
            Assert.Equal(excel.Cells[cell].Value, runner.GetMacroValue(ExcelCellAddress.Parse(cell)));
        }
    }

    private const string GrownFormatsList = "grown-formats.txt", GrownFormatsFolder = "Grown Formats";

    public static TheoryData<string, ExcelVersion> GrownFormats() => CommandExperiments(GrownFormatsList, GrownFormatsFolder);

    [Theory]
    [MemberData(nameof(GrownFormats))]
    public void GrownFormats_ComeFromTheLastRowAndColumn(string name, ExcelVersion version)
    {
        // A cell entered, pasted or formatted past the cells in use grows the table, and each row Excel adds takes the
        // formats of the table's last row, each column those of its last column.
        var excel = Load(CommandSample(GrownFormatsFolder, name, version));
        var ours = RunCommands(GrownFormatsList, name, version);
        Assert.Equal((excel.Cells.RowCount, excel.Cells.ColumnCount), (ours.Cells.RowCount, ours.Cells.ColumnCount));
        Assert.Equal(Contents(excel), Contents(ours));
    }

    // Every cell of a sheet with a value, its numbers to the bit, or with formats.
    private static List<string> Contents(ExcelDocument document)
    {
        var cells = new List<string>();
        for (int row = 0; row < document.Cells.RowCount; row++)
        {
            for (int column = 0; column < document.Cells.ColumnCount; column++)
            {
                if (document.Cells.Find(row, column) is not { } cell)
                {
                    continue;
                }

                var value = cell.Value;
                string shown = value.Kind == ExcelValueKind.Number ? $"{value.Number:R} {BitConverter.DoubleToInt64Bits(value.Number):X16}" : value.ToString();
                string format = document.GetNumberFormat(cell.NumberFormat)!.ToText(ExcelVersion.Excel150);
                string text = $"{cell.Formula?.ToText(document)} {cell.Type} {shown} {format} {cell.Alignment} {cell.Bold} {cell.Italic}";
                if (text != " Empty  General General False False")
                {
                    cells.Add($"{new ExcelCellAddress(row, column)} {text}");
                }
            }
        }

        return cells;
    }

    private static string[] FormulaResults(ExcelDocument document)
        => [.. document.Cells.NonEmptyCells.Where(c => c.GetCell().Formula is not null).Select(c => $"{new ExcelCellAddress(c.Row, c.Column)} {c.GetCell().Value}")];

    [Fact]
    public void CalculationSettings_AreExcelsNotTheFiles()
    {
        // Built with iteration on and 5 iterations, opened while another document was open:
        // Open drops the file's settings and Save writes Excel's (spec §6).
        var document = Load("Iteration Settings Kept");
        Assert.False(document.State.Iteration);
        Assert.Equal(100, document.State.MaxIterations);
        Assert.Equal(0.001, document.State.MaxChange);
        Assert.Equal(0, document.Cells["A1"].Formula!.Result.Number);
    }

    // An empty worksheet cut down as in the smallest-file experiment: no names, no window record, no page breaks or
    // print record, so the sections after the cell data are just their terminators (docs/Testing.md).
    private static byte[] MinimalBare()
    {
        byte[] full = ExcelDocument.CreateWorksheet().ToArray();
        int names = ExcelFileLayout.Read(full).GetSectionOffset(ExcelSection.DefinedNames);
        return [.. full.AsSpan(0, names), 0x00, 0x00, 0x00, 0x00, 0x00];
    }

    [Fact]
    public void Minimal_SmallestFileEveryReleaseOpens()
    {
        // 701 bytes: Excel 1.00, 1.03 and 1.5 all open it; cut any shorter and they refuse it.
        byte[] bare = MinimalBare();
        Assert.Equal(701, bare.Length);
        var document = ExcelDocument.Read(bare);
        Assert.Empty(document.Names);
        Assert.Empty(document.Windows);
    }

    [Theory]
    [InlineData("Excel 1.00/Minimal Bare")]
    [InlineData("Excel 1.03/Minimal Bare")]
    [InlineData("Excel 1.5/Minimal Bare")]
    [InlineData("Excel 1.00/Minimal No Window")]
    public void Minimal_ExcelAddsItsNamesButNoWindow(string sample)
    {
        // Saved back, the sheet has Excel's five built-in names again, undefined, and still no window: a document
        // opened without a window record has none.
        var document = ExcelDocument.Read(File.ReadAllBytes(SampleFile(sample)));
        Assert.Equal(["Criteria", "Database", "Print_Area", "Print_Titles", "Recorder"], document.Names.Select(n => n.Name));
        Assert.Empty(document.Windows);
    }

    [Fact]
    public void Minimal_MissingThePrintSection_IsRefused()
    {
        // Excel 1.00 and 1.5 refuse a file that stops before the 3 bytes of section 7; Excel 1.03 crashes on it.
        byte[] cut = ExcelDocument.CreateWorksheet().ToArray()[..^3];
        Assert.ThrowsAny<Exception>(() => ExcelDocument.Read(cut));
    }

    [Fact]
    public void FunctionNameList_WrittenByABuildWithASmallerBaseCount()
    {
        // Saved by a copy of Excel 1.00 patched to a base count of 200, after FORMULA entered =FULL() (function
        // 202): the count is the table length, 208, and section 7 starts with the names of functions 200–207 as
        // Pascal strings before the page breaks (spec §5, §14). Released 1.00 never writes the list, since its base
        // count is 208 too, and a reader cannot tell from the file that it is there.
        byte[] file = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Function Names 1.00 Patched"));
        var layout = ExcelFileLayout.Read(file);
        Assert.Equal(208, System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(file.AsSpan(layout.DataOffset)));
        int position = layout.GetSectionOffset(ExcelSection.PrintSettings);
        var names = new List<string>();
        for (int i = 0; i < 8; i++)
        {
            int length = file[position];
            names.Add(MacRoman.GetString(file.AsSpan(position + 1, length)));
            position += 1 + length;
        }

        Assert.Equal(["MOVE", "SIZE", "FULL", "8", "9", "CANCEL.COPY", "UNLOCKED.NEXT", "UNLOCKED.PREV"], names);
        Assert.Equal([0, 0, 0], file[position..]);
        Assert.Equal(["MOVE", "SIZE", "FULL"], Enumerable.Range(200, 3).Select(n => ExcelFunctions.Get(n)!.Name));
    }

    [Fact]
    public void ColumnFill_HoldsReferencesExcel22CannotRead()
    {
        // An early library built Column Fill with its values reference empty and its categories reference with an
        // "=", both held as formulas; Excel 1.00 saved it with bytes left over from memory in the empty one. Excel 2.2
        // refuses to convert a chart whose reference held as a formula is not reference text (docs/Testing.md).
        var chart = ChartDocument.Load(SamplePath("Column Fill"));
        int row = 0;
        foreach (var series in chart.Series)
        {
            row++;
            Assert.Equal((ChartReferenceKind.Formula, ChartReferenceKind.Formula), (series.ValuesHeldAs, series.CategoriesHeldAs));
            Assert.Equal($"=R{row}C1:R{row}C3", series.CategoriesReference);
            Assert.DoesNotContain(':', series.ValuesReference);
            Assert.Equal("", series.SourceDocument);
        }

        Assert.Equal(2, row);
    }

    [Fact]
    public void ChartPointFormatListHead_IsZeroWhenThereAreNoPointFormats()
    {
        // Record offset 362 heads Excel's list of data-point formats. With junk there and no formats, Excel 1.00 kept
        // it, lost the chart's series and saved garbage records (docs/Testing.md), so a writer must clear it.
        var chart = ChartDocument.Read(Sample("Column Fill"));
        int record = System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(Sample("Column Fill").AsSpan(20)) + 8;
        Assert.NotEqual(0, System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(Sample("Column Fill").AsSpan(record + 362)));
        chart.Charts[0].PointFormats.Clear();
        byte[] written = chart.ToArray();
        Assert.Equal(0, System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(written.AsSpan(record + 362)));
        Assert.Equal(0, System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(written.AsSpan(record + 364)));
    }

    [Fact]
    public void ChartPointFormatListHead_JunkLosesTheSeries()
    {
        // Area Drop Lines (no data-point formats) with A5 A5 at record offset 362, opened and saved by Excel 1.00:
        // Open kept the word as the head of its list of point formats, and Save wrote the chart with its series'
        // name and references emptied. With 0 there, as in the original, the series survives (spec §16.5).
        var original = ChartDocument.Read(Sample("Area Drop Lines"));
        var saved = ChartDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Point Format Head Junk 1.00")));
        Assert.Equal("Margin", original.Series[0].Name);
        Assert.Equal("", saved.Series[0].Name);
        Assert.Equal("", saved.Series[0].ValuesReference);
    }

    [Fact]
    public void EdgeLastRow_KeepsAMarginRowPastTheSheet()
    {
        // A value in A16384 (and A1): Excel 1.00 saved a 16385-row table, its blank margin past the sheet's last row
        // (spec §6.1). IV1, IV16384 and an array at the corner ran it out of memory and were not kept.
        var document = Load("Edge Last Row");
        Assert.Equal(16385, document.Cells.RowCount);
        Assert.Equal(1, document.Cells["A16384"].Value.Number);
        Assert.Equal(ExcelCellType.Empty, document.Cells.GetCellType(16384, 0));
        Assert.Equal(document.ToArray(), Sample("Edge Last Row"));
    }

    [Fact]
    public void ThreeWindows_AreSavedFrontToBack()
    {
        // NEW.WINDOW twice, each with its own SELECT, MOVE and SIZE: the newest window is first.
        var document = Load("Three Windows");
        Assert.Equal(["B10:D12", "C5", "A1"], document.Windows.Select(w => w.Selection[0].ToString()));
        Assert.Equal([(107, 259, 269, 479), (77, 39, 209, 239), (61, 9, 335, 502)],
            document.Windows.Select(w => ((int)w.Top, (int)w.Left, (int)w.Bottom, (int)w.Right)));
    }

    [Theory]
    [MemberData(nameof(TestData.AllCharts), MemberType = typeof(TestData))]
    public void ChartPageSetup_ExcelsOwnPrintsInThePaperLessTheDefaultMargins(string path)
    {
        // A page setup Excel made itself, printing a chart or copying it as printed, has Page Setup's defaults: margins
        // of 1 inch top and 0.75 left, and US Letter less those and the same again to print in, 9 inches high and 7
        // wide (spec §16.6). Only `Chart Page Setup`, given its own by PAGE.SETUP, differs.
        if (ChartDocument.Load(SampleFile(path)).PageSetup is { } setup && Path.GetFileName(path) != "Chart Page Setup")
        {
            Assert.Equal((1.0, 0.75, 7.0, 9.0), (setup.TopMargin, setup.LeftMargin, setup.PrintWidth, setup.PrintHeight));
        }
    }

    [Fact]
    public void ChartPageSetup_HoldsMarginsHeaderAndFooter()
    {
        // PAGE.SETUP("Top","Bottom",0.5,0.6,0.7,0.8) on a chart (left, print width, top, print height): the record stores
        // the top margin, print height, left margin and print width as decimal numbers, then the header and footer (spec
        // §16.6).
        var chart = ChartDocument.Read(Sample("Chart Page Setup"));
        var setup = chart.PageSetup!;
        Assert.Equal((0.7, 0.8, 0.5, 0.6), (setup.TopMargin, setup.PrintHeight, setup.LeftMargin, setup.PrintWidth));
        Assert.Equal(("Top", "Bottom"), (setup.Header, setup.Footer));
    }

    [Fact]
    public void Workspace_ListsEveryWindowOfEachDocument()
    {
        // Excel 1.00 quit with Driver, a chart, a sheet with three windows and another sheet open.
        var workspace = ExcelWorkspace.Read(Sample("Resume Excel 3"));
        Assert.Equal(6, workspace.Windows.Count);
        Assert.Equal(3, workspace.Windows.Count(w => w.DocumentName.EndsWith("Windows saved", StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData("Resume Excel 1.03", ExcelDocumentKind.Worksheet, "Excel Program:Sample Documents:Expenses", "Excel Program:", 23)]
    [InlineData("Resume Excel 1.5", ExcelDocumentKind.MacroSheet, "Excel 1.5 Test:Formulas 1.5", "Excel 1.5 Test:", 0)]
    public void QuitWithADocumentOpen_WritesTheSameWorkspaceAs100(string name, ExcelDocumentKind kind, string document, string folder, int directory)
    {
        // Excel 1.03 (to its own disk) and 1.5 (to the startup disk's System Folder), quit with one document
        // open and the disks flushed by Shut Down (spec Appendix B).
        var bytes = Sample(name);
        var workspace = ExcelWorkspace.Read(bytes);
        var window = Assert.Single(workspace.Windows);
        Assert.Equal((kind, document, folder, directory), (window.Kind, window.DocumentName, window.Folder, (int)window.Directory));
        Assert.Equal(bytes, workspace.ToArray());
    }

    [Fact]
    public void EdgeColumn_KeepsAMarginColumnPastTheSheet()
    {
        // Values in IV1 and IV2 and an array in IU3:IV4: Excel 1.00 saved a 257-column table (spec §6.1).
        var document = Load("Edge Column");
        Assert.Equal(257, document.Cells.ColumnCount);
        Assert.Equal(2, document.Cells["IV2"].Value.Number);
        Assert.True(document.Cells["IV4"].Formula!.IsArrayFormula);
    }

    [Fact]
    public void ValueInTheLastRowOrColumn_GetsTheMarginExcelWrites()
    {
        // Built by the library, a sheet with values in A16384 and IV1 gets the same margin row and column.
        var document = ExcelDocument.CreateWorksheet();
        document.Cells["A16384"].SetNumber(1);
        document.Cells["IV1"].SetNumber(2);
        var reread = ExcelDocument.Read(document.ToArray());
        Assert.Equal((16385, 257), (reread.Cells.RowCount, reread.Cells.ColumnCount));
    }

    [Fact]
    public void ThreeWindows_Excel103SavesThemAs100Does()
    {
        var document = Load("Three Windows 1.03");
        Assert.Equal(["B10:D12", "C5", "A1"], document.Windows.Select(w => w.Selection[0].ToString()));
    }

    [Fact]
    public void ThreeWindows_Excel15KeepsEachWindowsVersion18Settings()
    {
        // One window frozen after SPLIT(2,1), another with DISPLAY(..., 3) (red): version 18, three 129-byte states,
        // each with its own panes and colour (spec §13).
        var document = Load("Three Windows 1.5");
        Assert.Equal(ExcelFormatVersion.Version18, document.Version);
        Assert.All(document.Windows, w => Assert.Equal(129, w.State.Length));
        Assert.Equal([(false, (ExcelColor?)ExcelColor.Red), (true, null), (false, null)], document.Windows.Select(w => (w.PanesFrozen, w.GridlineColor)));
        Assert.Equal(((ushort?)1, (ushort?)2), (document.Windows[1].FrozenRow, document.Windows[1].FrozenColumn));
    }

    [Fact]
    public void NaNCells_ExcelKeepsThemAndShowsTheExponentField()
    {
        // A1–A4 were written by the library as NaN, +infinity, -infinity and -NaN, with formulas on each and the
        // sheet marked for recalculation. Excel kept the values, calculated with them as IEEE doubles, and turned
        // them into text as its decimal conversion reads the exponent field 0x7FF (spec §12.1).
        var document = Load("NaN Cells");
        Assert.True(double.IsNaN(document.Cells["A1"].NumberValue));
        Assert.Equal(double.PositiveInfinity, document.Cells["A2"].NumberValue);
        Assert.Equal(double.NegativeInfinity, document.Cells["A3"].NumberValue);
        Assert.Equal(
            ["-2.6965397022935E+308", "1.7976931348623E+308", "-1.7976931348623E+308", "-2.6965397022935E+308"],
            Enumerable.Range(1, 4).Select(r => document.Cells[$"B{r}"].Value.Text));
        Assert.All(Enumerable.Range(1, 4), r => Assert.Equal(document.Cells[$"B{r}"].Value.Text, ExcelValueFormatter.FormatGeneral(document.Cells[$"A{r}"].NumberValue)));
        Assert.All(Enumerable.Range(1, 4), r => Assert.True(document.Cells[$"C{r}"].Value.Boolean));       // =A1=A1
        Assert.All(Enumerable.Range(1, 4), r => Assert.False(document.Cells[$"E{r}"].Value.Boolean));      // ISERROR
        Assert.True(double.IsNaN(document.Cells["F1"].Value.Number));                                     // =A1+1
        Assert.Equal(double.PositiveInfinity, document.Cells["F2"].Value.Number);
        Assert.Equal([false, true, false, false], Enumerable.Range(1, 4).Select(r => document.Cells[$"G{r}"].Value.Boolean)); // >0

        // Excel never makes such a value itself, so the library will not write one.
        var cell = ExcelDocument.CreateWorksheet().Cells["A1"];
        Assert.Throws<ArgumentOutOfRangeException>(() => cell.SetNumber(double.NaN));
        Assert.Throws<ArgumentOutOfRangeException>(() => cell.SetValue(double.PositiveInfinity));
        Assert.Throws<ArgumentOutOfRangeException>(() => ExcelFormula.Parse("=1").SetResult(double.NegativeInfinity));
    }

    [Fact]
    public void HugeConstants_OverflowIsNumErrorAndTooLargeConstantsAreRefused()
    {
        // Entered with FORMULA: =1E300*1E300 gives #NUM!, the constant 1E400 is taken as text, and =1E400 (A5) is
        // refused. =1E308*10 (A2) was refused too.
        var document = Load("Huge Constants");
        Assert.Equal(ExcelError.Number, document.Cells["A3"].Value.Error);
        Assert.Equal("=1E+300*1E+300", document.Cells["A3"].Formula!.ToText(document));
        Assert.Equal("1E400", document.Cells["A4"].TextValue);
        Assert.Equal(ExcelCellType.Empty, document.Cells.GetCellType(1, 0));
        Assert.Equal(ExcelCellType.Empty, document.Cells.GetCellType(4, 0));
        Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse("=1E400"));
    }

    [Fact]
    public void NamesUnsorted_ExcelSearchesTheNamesInOrder()
    {
        // The library wrote Zeta and Alpha after the built-in names, out of order. Formulas holding their indices
        // worked, but typing =Alpha*10 or =Beta+Alpha+Zeta gave #NAME? while =Zeta*10 and =Aardvark+Zeta worked: Excel
        // finds a typed name by searching the order (spec §11). DEFINE.NAME put Aardvark and Beta in their places, and
        // the failed lookup added an undefined Alpha in its place; Excel left Zeta and Alpha where they were.
        var document = Load("Names Unsorted");
        Assert.Equal(
            ["Aardvark", "Alpha", "Beta", "Criteria", "Database", "Print_Area", "Print_Titles", "Recorder", "Zeta", "Alpha"],
            document.Names.Select(n => n.Name));
        Assert.Equal((1.0, 2.0), (document.Cells["B1"].Value.Number, document.Cells["B2"].Value.Number));
        Assert.Equal(ExcelError.Name, document.Cells["B3"].Value.Error);
        Assert.Equal(10, document.Cells["B4"].Value.Number);
        Assert.Equal(ExcelError.Name, document.Cells["B5"].Value.Error);
        Assert.Equal(8, document.Cells["B6"].Value.Number);

        // Saved unchanged, the names keep Excel's order; once they change, the library sorts them and renumbers the
        // formulas that use them.
        Assert.Equal(Sample("Names Unsorted"), document.ToArray());
        document.Names.RemoveAt(1);   // the undefined Alpha; B3 and B5 point at it
        document.Cells["B3"].Clear();
        document.Cells["B5"].Clear();
        foreach (var cell in new[] { "B1", "B2", "B4", "B6" })
        {
            var formula = document.Cells[cell].Formula!;
            var words = formula.FixupWords.ToArray().Select(w => w > 1 ? w - 1 : w).Select(w => (byte[])[(byte)(w >> 8), (byte)w]).SelectMany(b => b).ToArray();
            document.Cells[cell].SetFormula(new ExcelFormula(formula.Expression, words));
        }

        var sorted = ExcelDocument.Read(document.ToArray());
        Assert.Equal(["Aardvark", "Alpha", "Beta", "Criteria", "Database", "Print_Area", "Print_Titles", "Recorder", "Zeta"], sorted.Names.Select(n => n.Name));
        Assert.Equal(["=Zeta", "=Alpha", "=Zeta*10", "=Aardvark+Zeta"], new[] { "B1", "B2", "B4", "B6" }.Select(c => sorted.Cells[c].Formula!.ToText(sorted)));
    }

    [Fact]
    public void ManyDecimals_FormatsCompileAsTheLibraryDoesAndShowPlainDecimals()
    {
        // FORMAT.NUMBER gave column C formats of 15 to 200 decimal places. From 128 on, the header's b and c are 0x80
        // or more; Excel 1.00 still shows plain decimals, and TEXT agrees (spec §7).
        var document = Load("Many Decimals");
        for (int row = 0; row < 10; row++)
        {
            int decimals = document.Cells[row, 3].IntegerValue;
            string text = "0." + new string('0', decimals);
            var excel = document.GetNumberFormat(document.Cells[row, 2].NumberFormat)!;
            Assert.Equal(ExcelNumberFormat.Parse(text), excel);
            Assert.False(excel.RequiresVersion18);
            Assert.Equal(text, excel.ToText());
            Assert.Equal("1." + "5".PadRight(decimals, '0'), document.Cells[row, 1].Value.Text);
            Assert.Equal(document.Cells[row, 1].Value.Text, ExcelNumberFormat.Parse(text).Format(1.5));
        }

        Assert.Equal(ExcelFormatVersion.Version17, document.Version);
    }

    [Theory]
    [InlineData("Constant Limits")]
    [InlineData("Constant Range")]
    [InlineData("Constant Edges")]
    public void ConstantRange_ExcelTakesConstantsFrom1EMinus307ToBelow1E306(string name)
    {
        // Column B holds what FORMULA entered in column A. Excel 1.00 refused every formula with a constant outside
        // 1E-307 to below 1E+306, however it was written, and took such a constant on its own as text (spec §15.4).
        var document = Load(name);
        int checkedRows = 0;
        for (int row = 1; row < document.Cells.RowCount; row++)
        {
            if (document.Cells.Find(row, 1) is not { Type: ExcelCellType.Text } entry)
            {
                continue;
            }

            string text = entry.TextValue;
            var cell = document.Cells.Find(row, 0);
            if (text.StartsWith('='))
            {
                bool excelTookIt = cell?.Formula is not null;
                bool libraryTakesIt = true;
                try
                {
                    _ = ExcelFormula.Parse(text);
                }
                catch (ExcelFormulaSyntaxException)
                {
                    libraryTakesIt = false;
                }

                Assert.True(excelTookIt == libraryTakesIt, $"{text}: Excel {excelTookIt}, library {libraryTakesIt}");
            }
            else
            {
                double value = double.Parse(text, System.Globalization.CultureInfo.InvariantCulture);
                bool inRange = value >= 1E-307 && value < 1E306;
                Assert.Equal(inRange ? ExcelCellType.Number : ExcelCellType.Text, cell!.Type);
            }

            checkedRows++;
        }

        Assert.True(checkedRows >= 10);
    }

    [Fact]
    public void NaNWide_GeneralShowsTheNumberAndOtherFormatsHashes()
    {
        // A NaN and an infinity in General, then in 0.00 and a date, in a column three times the standard width:
        // Excel 1.00 drew -2.6965397022935E+308 and 1.7976931348623E+308, then two rows of # (read off the screen).
        var document = Load("NaN Wide");
        Assert.Equal("-2.6965397022935E+308", ExcelValueFormatter.FormatCell(document.Cells["A1"], document, 0));
        Assert.Equal("1.7976931348623E+308", ExcelValueFormatter.FormatCell(document.Cells["A2"], document, 0));
        Assert.Matches("^#+$", ExcelValueFormatter.FormatCell(document.Cells["A3"], document, 0));
        Assert.Matches("^#+$", ExcelValueFormatter.FormatCell(document.Cells["A4"], document, 0));
    }

    [Fact]
    public void EmptyIntersectionRanges_AreMemoryErrorsInEveryClass()
    {
        // Entered with FORMULA in Excel 1.00: a range with an intersection of cells that do not overlap on either side
        // stands for no area, so Excel compiles a #NULL! memory error (27) in place of a memory area, inside SUM
        // (reference class) as well as at the top (value class) (spec §15.4).
        var document = Load("Empty Intersection Ranges");
        foreach (string cell in new[] { "A2", "A3", "A4", "A5", "A7", "A8" })
        {
            var formula = document.Cells[cell].Formula!;
            var first = FormulaTokens.Enumerate(formula.Expression);
            Assert.True(first.MoveNext());
            Assert.Equal(0x27, first.Current.Code);
            Assert.Equal(0x00, formula.Expression[2]);            // #NULL!
            Assert.Equal(ExcelError.Null, formula.Result.Error);
        }

        Assert.Equal(0x27, document.Cells["A5"].Formula!.Expression[0]);   // reference class, as SUM's argument
        Assert.Equal(0x47, document.Cells["A2"].Formula!.Expression[0]);   // value class, at the top
        Assert.Equal(0x46, document.Cells["A6"].Formula!.Expression[0]);   // ($A$1 $A$1):$C$3 is one area: a memory area
    }

    // Formulas typed into Excel 1.00 as a person would, in A1 text (excel-test run with sheet --type): column A holds
    // each text and column B Excel's compilation of it, or nothing where Excel refused it ("Error in formula").
    public static TheoryData<string> TypedSamples() => new("Typed Columns", "Typed Numbers", "Typed Rows", "Typed Ranges", "Typed Signs", "Typed Unions");

    [Theory]
    [MemberData(nameof(TypedSamples))]
    public void Typed_CompilesAsExcelDoes(string name)
    {
        var document = Load(name);
        int compiled = 0;
        for (int row = 1; row < document.Cells.RowCount; row++)
        {
            if (document.Cells.GetCellType(row, 0) != ExcelCellType.Text)
            {
                continue;
            }

            string text = document.Cells[row, 0].TextValue;
            if (document.Cells.Find(row, 1)?.Formula is { } excel)
            {
                var ours = ExcelFormula.Parse(text, document);
                Assert.Equal(Convert.ToHexString(FormulaTokens.ClearStaleBytes(excel.Expression)), Convert.ToHexString(FormulaTokens.ClearStaleBytes(ours.Expression)));
                Assert.Equal(excel.FixupWords.ToArray(), ours.FixupWords.ToArray());
                compiled++;
            }
            else
            {
                Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse(text, document));
            }
        }

        Assert.True(compiled >= 10);
    }

    [Fact]
    public void TypedNumbers_CalculateAsExcelDid()
    {
        // Long constants and VALUE of number text typed into Excel 1.00 (tests/Data/typed-numbers.txt): Excel keeps 14
        // significant digits and works the double out with its own str2num, which can be a unit or more in the last
        // place from the nearest double (spec §15.4). The calculator gives each result Excel saved, to the bit.
        var document = Load("Typed Numbers");
        var calculator = new ExcelCalculator(document);
        int checkedCount = 0;
        for (int row = 0; row < document.Cells.RowCount; row++)
        {
            if (document.Cells.Find(row, 1)?.Formula is not { } formula)
            {
                continue;
            }

            Assert.True(calculator.TryEvaluate(new ExcelCellAddress(row, 1), out var value));
            Assert.Equal(formula.Result, value);
            checkedCount++;
        }

        Assert.Equal(83, checkedCount);
    }

    [Fact]
    public void Typed_WholeColumnsAndRowsAreOneArea()
    {
        // Typed A1 text: =D:E and =30:31 are one area (45), whatever the ends' $ signs, unlike the R1C1 text
        // GET.FORMULA gives back, C[2]:C[3], which compiles to two areas and ':' (docs/ExcelBugs.md).
        foreach (var (name, text) in new[] { ("Typed Columns", "=D:E"), ("Typed Columns", "=$D:E"), ("Typed Rows", "=30:31"), ("Typed Rows", "=31:$31") })
        {
            var formula = Typed(name, text)!;
            Assert.Equal(0x45, formula.Expression[0]);
            Assert.Equal(7, formula.Expression.Length);
        }
    }

    [Fact]
    public void Typed_UnionBindsTighterThanOperators()
    {
        // Outside a function's arguments a comma is the union operator, binding more tightly than every operator but
        // range and intersection: =1+D30,E31 is 1+(D30,E31), a value-class memory error (#VALUE!) after 1E 00 01.
        var sum = Typed("Typed Unions", "=1+D30,E31")!;
        Assert.Equal("1E000147000F000924C01D0324C01E041003", Convert.ToHexString(FormulaTokens.ClearStaleBytes(sum.Expression)));
        Assert.Equal("47000F000924C01D0324C01E04101E00010B", Convert.ToHexString(FormulaTokens.ClearStaleBytes(Typed("Typed Unions", "=D30,E31=1")!.Expression)));
        Assert.Equal(0x10, Typed("Typed Ranges", "=D30:E31,F32")!.Expression[^1]);

        // A union with a side that stands for no area stands for none: #NULL!.
        var empty = Typed("Typed Unions", "=D30 E30,F32")!;
        Assert.Equal(0x47, empty.Expression[0]);
        Assert.Equal(0x00, empty.Expression[2]);

        // Its operands must still be references.
        Assert.Null(Typed("Typed Unions", "=D30,1"));
        Assert.Null(Typed("Typed Unions", "=SUM(D30),F32"));
    }

    [Fact]
    public void Typed_SignAgainstDigitsMakesANumber()
    {
        // A sign written against the digits makes a signed constant before ':' is read, so Excel refuses =-30:31;
        // with a space, or with $ rows, it is the negated area.
        Assert.Null(Typed("Typed Signs", "=-30:31"));
        Assert.Null(Typed("Typed Signs", "=+30:31"));
        Assert.Null(Typed("Typed Signs", "=SUM(-30:31)"));
        Assert.Equal(0x13, Typed("Typed Signs", "=- 30:31")!.Expression[^1]);
        Assert.Equal(0x13, Typed("Typed Signs", "=-$30:$31")!.Expression[^1]);

        // Whole rows on the right of an intersection.
        Assert.Equal(0x0F, Typed("Typed Signs", "=$30:$32 $31:$33")!.Expression[^1]);
        Assert.Equal(0x46, Typed("Typed Rows", "=30:32 31:33")!.Expression[0]);
    }

    // Excel's compilation of a typed text in a Typed sample, or null where Excel refused it.
    private static ExcelFormula? Typed(string sample, string text)
    {
        var document = Load(sample);
        for (int row = 0; row < document.Cells.RowCount; row++)
        {
            if (document.Cells.GetCellType(row, 0) == ExcelCellType.Text && document.Cells[row, 0].TextValue == text)
            {
                return document.Cells.Find(row, 1)?.Formula;
            }
        }

        throw new ArgumentException($"{text} is not in {sample}");
    }

    // Excel 1.00's windows captured from the screen (tests/Data/Screens, docs/Testing.md), each with the sample Excel
    // saved it as. The renderer draws every pixel as Excel did.
    public static TheoryData<string> Screens() => new(File.ReadLines(ScreenIndex).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    private static string ScreenIndex => Path.Combine(AppContext.BaseDirectory, "Data", "Screens", "index.txt");

    [Theory]
    [MemberData(nameof(Screens))]
    public void Rendering_MatchesExcelsScreen(string name)
    {
        // Needs Excel's fonts: MACEXCEL_SYSTEM names Excel 1.00's Data disk image or a System file's resource fork.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var fields = File.ReadLines(ScreenIndex).First(l => l.Split('\t')[0] == name).Split('\t');
        var expected = RenderTests.ReadPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        var actual = Rendering.ExcelRenderer.Render(Load(name), fonts, new Rendering.ExcelRenderOptions { Title = fields[1] });
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                if (expected[x, y] != actual[x, y])
                {
                    differ++;
                }
            }
        }

        Assert.True(differ == 0 && (expected.Width, expected.Height) == (actual.Width, actual.Height), $"{differ} pixels differ from Excel's screen; {actual.Width} × {actual.Height} drawn, {expected.Width} × {expected.Height} captured");

        // Measured with the System file's own fonts (ExcelDocument.Fonts) rather than the metrics the library holds for
        // it, the cells come out the same: a family the System lacks (`Render Times 12`) is Geneva either way.
        var measured = Load(name);
        measured.Fonts = fonts;
        var again = Rendering.ExcelRenderer.Render(measured, fonts, new Rendering.ExcelRenderOptions { Title = fields[1] });
        Assert.Equal(actual.ToPng(), again.ToPng());
    }

    [Theory]
    [InlineData("Render Times 12", 20, 12)]
    [InlineData("Render Courier 10", 22, 10)]
    [InlineData("Render Times 9", 20, 9)]
    public void CachedFontMetrics_OfAFamilyTheSystemLacksAreGenevas(string name, int family, int size)
    {
        // Built with Times or Courier as the standard font and Geneva 12's metrics cached, then opened and saved by Excel
        // 1.00, whose System has neither family: Excel works the metrics out again on opening, from Geneva at the same
        // size, which the Font Manager substitutes, with the pixel it adds to the digit widths when RealFont is false
        // (Times 12: a 0 of 9 pixels, Geneva 12's 8 and 1). The window draws in Geneva (Rendering_MatchesExcelsScreen).
        var saved = Load(name).State;
        Assert.Equal((family, size), ((int)saved.StandardFont, (int)saved.StandardFontSize));
        var state = ExcelDocument.CreateWorksheet().State;
        Assert.True(state.SetStandardFont(family, size));
        Assert.Equal((saved.DigitWidth, saved.BoldDigitWidth, saved.CachedRowHeight, saved.CachedAscent, saved.HalfAscent, saved.MaxCharacterWidth),
            (state.DigitWidth, state.BoldDigitWidth, state.CachedRowHeight, state.CachedAscent, state.HalfAscent, state.MaxCharacterWidth));
        var geneva = ExcelDocument.CreateWorksheet().State;
        Assert.True(geneva.SetStandardFont(3, size));
        Assert.Equal(geneva.DigitWidth + 1, state.DigitWidth);
    }

    // Excel 1.00's Print Preview windows (tests/Data/Screens/preview.txt): each capture with the sample Excel saved, the
    // page, the window title &f printed and the Mac's clock at the time; tests/Data/Pictures holds the page as Excel
    // recorded it, cut out of the Mac's memory (docs/Display.md, "Printing").
    public static TheoryData<string> PreviewScreens() => new(File.ReadLines(PreviewIndex).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    private static string PreviewIndex => Path.Combine(AppContext.BaseDirectory, "Data", "Screens", "preview.txt");

    private static (ExcelDocument Document, int Page, Rendering.ExcelPrintPreviewOptions Options) PreviewSample(string name, string? release = null)
    {
        string index = release is null ? PreviewIndex : Path.Combine(AppContext.BaseDirectory, "Data", "Screens", $"preview-{release}.txt");
        var fields = File.ReadLines(index).First(l => l.Split('\t')[0] == name).Split('\t');
        var options = new Rendering.ExcelPrintPreviewOptions
        {
            Version = release switch { "1.03" => ExcelVersion.Excel103, "1.5" or "colour" => ExcelVersion.Excel150, _ => ExcelVersion.Excel100 },
            ScreenWidth = release == "colour" ? MacIIScreenWidth : Rendering.ExcelPrintPreviewOptions.MacPlusScreenWidth,
            ScreenHeight = release == "colour" ? MacIIScreenHeight : Rendering.ExcelPrintPreviewOptions.MacPlusScreenHeight,
            Title = fields[3],
            Time = DateTime.Parse(fields[4], System.Globalization.CultureInfo.InvariantCulture),
            FullSizeAt = fields.Length > 5 && fields[5].Split(',') is [var x, var y]
                ? (int.Parse(x, System.Globalization.CultureInfo.InvariantCulture), int.Parse(y, System.Globalization.CultureInfo.InvariantCulture))
                : null,
        };
        return (Load(fields[1]), int.Parse(fields[2], System.Globalization.CultureInfo.InvariantCulture), options);
    }

    [Theory]
    [MemberData(nameof(PreviewScreens))]
    public void PagePicture_IsExcels(string name)
    {
        // The library records the page byte for byte as Excel 1.00 did: the same drawing calls in the same order,
        // and QuickDraw's choice of opcodes for them.
        var (document, page, options) = PreviewSample(name);
        var expected = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Pictures", name + ".pict"));
        Assert.Equal(expected, Rendering.ExcelPrintPreview.GetPagePicture(document, page, options));
    }

    [Theory]
    [MemberData(nameof(PreviewScreens))]
    public void PrintPreview_MatchesExcelsScreen(string name)
    {
        // Needs Excel's fonts: MACEXCEL_SYSTEM names Excel 1.00's Data disk image or a System file's resource fork.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var (document, page, options) = PreviewSample(name);
        var expected = RenderTests.ReadPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        var actual = Rendering.ExcelPrintPreview.Render(document, fonts, page, options);
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                if (expected[x, y] != actual[x, y])
                {
                    differ++;
                }
            }
        }

        Assert.True(differ == 0 && (expected.Width, expected.Height) == (actual.Width, actual.Height), $"{differ} pixels differ from Excel's screen; {actual.Width} × {actual.Height} drawn, {expected.Width} × {expected.Height} captured");
    }

    // Excel 1.03's and 1.5's Print Preview windows captured under System 3.2 (tests/Data/Screens/preview-1.03.txt and
    // preview-1.5.txt): the same pages, recorded the same but for 1.5's borders, gathered into lines, and 1.5's
    // window with four buttons.
    public static TheoryData<string, string> PreviewScreensLater()
    {
        var data = new TheoryData<string, string>();
        foreach (string release in new[] { "1.03", "1.5" })
        {
            foreach (string line in File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", $"preview-{release}.txt")).Where(l => !l.StartsWith('#')))
            {
                data.Add(release, line.Split('\t')[0]);
            }
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(PreviewScreensLater))]
    public void PagePicture_IsLaterReleasesExcels(string release, string name)
    {
        var (document, page, options) = PreviewSample(name, release);
        var expected = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Pictures", name + ".pict"));
        Assert.Equal(expected, Rendering.ExcelPrintPreview.GetPagePicture(document, page, options));
    }

    [Theory]
    [MemberData(nameof(PreviewScreensLater))]
    public void PrintPreview_MatchesLaterReleasesScreens(string release, string name)
    {
        // Every release but 1.03 ran under Excel 1.04's System 3.2.
        if ((release == "1.03" ? System103Fonts : System15Fonts).Value is not { } fonts)
        {
            return;
        }

        var (document, page, options) = PreviewSample(name, release);
        var expected = RenderTests.ReadPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        var actual = Rendering.ExcelPrintPreview.Render(document, fonts, page, options);
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                if (expected[x, y] != actual[x, y])
                {
                    differ++;
                }
            }
        }

        Assert.True(differ == 0 && (expected.Width, expected.Height) == (actual.Width, actual.Height), $"{differ} pixels differ from Excel {release}'s screen");
    }

    // The Mac II's screen, 640 × 480 on its Macintosh Display Card.
    private const int MacIIScreenWidth = 640, MacIIScreenHeight = 480;

    // Excel 1.5's Print Preview windows on the Mac II's colour screen (tests/Data/Screens/preview-colour.txt), each
    // with the pixels the renderer still draws differently.
    public static TheoryData<string> PreviewScreensColour() => new(File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", "preview-colour.txt"))
        .Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    [Theory]
    [MemberData(nameof(PreviewScreensColour))]
    public void PrintPreview_MatchesMacIIScreens(string name)
    {
        // The page's picture is the Mac Plus's: colours print black and a white value is left out on either screen.
        var (document, page, options) = PreviewSample(name, "colour");
        var fields = File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", "preview-colour.txt")).First(l => l.Split('\t')[0] == name).Split('\t');
        Assert.Equal(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Pictures", fields[7] + ".pict")), Rendering.ExcelPrintPreview.GetPagePicture(document, page, options));

        // Excel 1.5 ran under System 4.2, whose fonts draw Geneva 9 to 12 as System 3.2's do; larger fonts and New
        // York need System 4.2's own.
        if ((fields is [.., "4.2"] ? System42MacIIFonts : System15MacIIFonts).Value is not { } fonts)
        {
            return;
        }

        // The window is black and white on the colour screen: a pixel is black or white.
        var expected = ReadColourPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        var actual = Rendering.ExcelPrintPreview.Render(document, fonts, page, options);
        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                int pixel = expected.Pixels[y * expected.Width + x];
                Assert.True(pixel is 0 or 0xFFFFFF, $"({x}, {y}) is {pixel:X6}");
                if ((pixel == 0) != actual[x, y])
                {
                    differ++;
                }
            }
        }

        Assert.Equal(int.Parse(fields[6], System.Globalization.CultureInfo.InvariantCulture), differ);
    }

    [Theory]
    [InlineData("Print Split Lower 1.5", "Split Lower", false)]
    [InlineData("Print Split Open 1.5", "Split Open", false)]
    [InlineData("Print Split Right 1.5", "Split Right", false)]
    [InlineData("Print Split Top 1.5", "Split Top", true)]
    [InlineData("Print Split Scrolled 1.5", "Split Scrolled", true)]
    public void PrintedGridlines_FollowTheUpperLeftPanesPhase(string name, string title, bool odd)
    {
        // Each sheet was scrolled a row (13 pixels) or a column (75) in one pane by a macro, then previewed: Lower and
        // Right scrolled the lower or right pane and left it active, Open is Lower saved and opened again, Top
        // scrolled the upper pane and made the lower active, and Scrolled is unsplit. The gridlines' grey is rotated
        // by the upper left pane's phase alone, so an odd phase there swaps its two rows.
        var document = TestData.Load(name);
        var window = document.Windows[0];
        Assert.Equal(odd, (window.GetPatternPhase(0) & 1) != 0);
        if (window.HorizontalSplit != 0 || window.VerticalSplit != 0)
        {
            // The active pane's phase would have printed the other grey.
            Assert.NotEqual(odd, (window.GetPatternPhase(window.ActivePane) & 1) != 0);
        }

        var options = new Rendering.ExcelPrintPreviewOptions { Title = title, Version = ExcelVersion.Excel150 };
        var picture = Rendering.ExcelPrintPreview.GetPagePicture(document, 1, options);
        Assert.Equal(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Pictures", name + ".pict")), picture);
    }

    [Theory]
    [InlineData("Print Basic", "0-11 A-F")]
    [InlineData("Print Pages", "0-47 A-G, 48-69 A-G, 0-47 H-J, 48-69 H-J")]
    [InlineData("Print Breaks", "0-6 A-B, 7-19 A-B, 0-6 C-F, 7-19 C-F")]
    [InlineData("Print Rows", "0-47 A-D, 48-95 A-D, 96-109 A-D")]
    [InlineData("Print Wide", "0-0 A-A, 0-0 B-B, 0-0 C-C")]
    [InlineData("Print Extent", "0-3 A-G")]
    [InlineData("Print Extent2", "0-4 A-F")]
    [InlineData("Print Geneva 14", "0-2 A-C")]
    [InlineData("Print Area", "2-11 B-E")]
    [InlineData("Print Areas", "1-4 A-B, 9-13 C-D")]
    [InlineData("Print Title Rows", "0-45 A-D, 46-69 A-D")]
    [InlineData("Print Title Columns", "0-9 A-E, 0-9 F-J, 0-9 K-N")]
    [InlineData("Print Titles", "0-46 A-F, 47-59 A-F, 0-46 G-L, 47-59 G-L")]
    [InlineData("Print Area Titles", "9-19 C-F")]
    [InlineData("Print Landscape", "0-29 A-H, 0-29 I-L")]
    [InlineData("Print Reduced", "0-29 A-L")]
    [InlineData("Print Tall Adjusted", "0-29 A-F, 0-29 G-L")]
    [InlineData("Print Legal Landscape", "0-29 A-K, 0-29 L-L")]
    public void Pages_AreExcels(string name, string expected)
    {
        // Down each band of columns, then across (51.18-51.1b), for each range of a print area in turn; a manual break
        // ends a band or a page; the rows per page are the printable height in rows less the headings' row and the
        // title rows, and the title columns take room from each band; text running on widens the columns printed
        // (51.19).
        static string Column(int c) => ((char)('A' + c)).ToString();
        var pages = Rendering.ExcelPrintPreview.GetPages(Load(name));
        Assert.Equal(expected, string.Join(", ", pages.Select(p => $"{p.FirstRow}-{p.LastRow} {Column(p.FirstColumn)}-{Column(p.LastColumn)}")));
        Assert.Equal(Enumerable.Range(1, pages.Count), pages.Select(p => p.Number));
    }

    [Fact]
    public void Pages_EmptySheetHasNone()
    {
        Assert.Empty(Rendering.ExcelPrintPreview.GetPages(ExcelDocument.CreateWorksheet()));
    }

    [Theory]
    [InlineData("Draw Excel Pie Labels")]
    [InlineData("Draw Excel Area Labels")]
    [InlineData("Draw Excel Column")]
    public void NewChart_HasExcelsLabelTemplates(string name)
    {
        // A chart Excel 1.00 made itself (NEW(2) from a sheet) has data-label templates in Geneva 9 with automatic
        // text; the library writes the same, without which Excel labels a series or point with the series' name.
        var excel = ChartDocument.Load(SamplePath(name)).MainChart;
        var library = Chart.Create(ChartType.ColumnOrBar);
        Assert.Equal(excel.SeriesLabelTemplate.Record, library.SeriesLabelTemplate.Record);
        Assert.Equal(excel.PointLabelTemplate.Record, library.PointLabelTemplate.Record);
        Assert.Equal(ChartTextKind.DataLabel, library.PointLabelTemplate.Kind);
        Assert.True(library.PointLabelTemplate.IsAutomaticText);
    }

    // Excel 1.00's chart windows captured from the screen (tests/Data/Screens/charts.txt), each with the chart Excel
    // saved after drawing it; the renderer draws every pixel as Excel did (docs/Display.md "Drawing a chart").
    public static TheoryData<string> ChartScreens() => new(File.ReadLines(ChartScreenIndex).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    private static string ChartScreenIndex => Path.Combine(AppContext.BaseDirectory, "Data", "Screens", "charts.txt");

    [Theory]
    [MemberData(nameof(ChartScreens))]
    public void ChartRendering_MatchesExcelsScreen(string name)
    {
        // Needs Excel's fonts: MACEXCEL_SYSTEM names Excel 1.00's Data disk image or a System file's resource fork.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var fields = File.ReadLines(ChartScreenIndex).First(l => l.Split('\t')[0] == name).Split('\t');
        var expected = RenderTests.ReadPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        var actual = Rendering.ChartRenderer.Render(ChartDocument.Load(TestData.SamplePath(name)), fonts, title: fields[1]);
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                if (expected[x, y] != actual[x, y])
                {
                    differ++;
                }
            }
        }

        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        Assert.Equal(int.Parse(fields[2], System.Globalization.CultureInfo.InvariantCulture), differ);
    }

    [Fact]
    public void ChartRendering_PutsAnOddSpareTwipAboveTheChartArea()
    {
        // Where the window's drawing leaves the chart area an odd number of twips up and down, the spare twip is above
        // it: the chart area's foot stands the top margin (the halved leftover, rounded down) up from the drawing's
        // (docs/Display.md). The Geneva 9 windows were sized for it; drawn with the twip below, 39 windows differ.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var odd = new List<string>();
        foreach (string line in File.ReadLines(ChartScreenIndex).Where(l => !l.StartsWith('#')))
        {
            var fields = line.Split('\t');
            var document = ChartDocument.Load(TestData.SamplePath(fields[0]));
            var chart = document.MainChart;
            int leftover = document.ChartHeight - chart.ChartArea.Box.Height;
            if (leftover % 2 == 0)
            {
                continue;
            }

            odd.Add(fields[0]);
            Assert.Equal(leftover / 2, (int)chart.DrawingMargins.Top);
            var expected = RenderTests.ReadPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", fields[0] + ".png")));
            var actual = Rendering.ChartRenderer.Render(document, fonts, title: fields[1]);
            int differ = 0;
            for (int y = 0; y < expected.Height; y++)
            {
                for (int x = 0; x < expected.Width; x++)
                {
                    differ += expected[x, y] != actual[x, y] ? 1 : 0;
                }
            }

            Assert.True(differ == int.Parse(fields[2], System.Globalization.CultureInfo.InvariantCulture), $"{fields[0]}: {differ} pixels differ");
        }

        Assert.Contains("Draw Geneva 9 Window 01", odd);
        Assert.True(odd.Count >= 12, $"{odd.Count} windows leave an odd twip");
    }

    // The French Excel 1.01's chart windows captured under System 3.2 (tests/Data/Screens/charts-1.01.txt), drawn as 1.01
    // draws them, with its own currency format (#,##0 $) and vertical text a W wide.
    public static TheoryData<string> ChartScreens101() => new(File.ReadLines(ChartScreenIndex101).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    private static string ChartScreenIndex101 => Path.Combine(AppContext.BaseDirectory, "Data", "Screens", "charts-1.01.txt");

    [Theory]
    [MemberData(nameof(ChartScreens101))]
    public void ChartRendering_MatchesExcel101sScreen(string name)
    {
        if (System15Fonts.Value is not { } fonts)
        {
            return;
        }

        var fields = File.ReadLines(ChartScreenIndex101).First(l => l.Split('\t')[0] == name).Split('\t');
        var expected = RenderTests.ReadPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        var actual = Rendering.ChartRenderer.Render(ChartDocument.Load(TestData.SamplePath(name)), fonts, title: fields[1], version: ExcelVersion.Excel101);
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                if (expected[x, y] != actual[x, y])
                {
                    differ++;
                }
            }
        }

        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        Assert.Equal(int.Parse(fields[2], System.Globalization.CultureInfo.InvariantCulture), differ);
    }

    // Excel 1.04's and 1.06's chart windows captured under System 3.2 (tests/Data/Screens/charts-1.04.txt and
    // charts-1.06.txt), drawn as 1.03 draws them: both write and draw what 1.03 does.
    public static TheoryData<string, string> ChartScreens104And106()
    {
        var data = new TheoryData<string, string>();
        foreach (string release in new[] { "1.04", "1.06" })
        {
            foreach (string line in File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", $"charts-{release}.txt")).Where(l => !l.StartsWith('#')))
            {
                data.Add(release, line.Split('\t')[0]);
            }
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(ChartScreens104And106))]
    public void ChartRendering_MatchesExcel104sAnd106sScreen(string release, string name)
    {
        if (System15Fonts.Value is not { } fonts)
        {
            return;
        }

        var fields = File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", $"charts-{release}.txt")).First(l => l.Split('\t')[0] == name).Split('\t');
        var expected = RenderTests.ReadPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        var actual = Rendering.ChartRenderer.Render(ChartDocument.Load(TestData.SamplePath(name)), fonts, title: fields[1], version: ExcelVersion.Excel104);
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                differ += expected[x, y] != actual[x, y] ? 1 : 0;
            }
        }

        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        Assert.Equal(int.Parse(fields[2], System.Globalization.CultureInfo.InvariantCulture), differ);
    }

    // Excel 1.03's chart windows captured under System 3.2 (tests/Data/Screens/charts-1.03.txt), drawn as 1.03 draws
    // them with that System's fonts, which MACEXCEL_PROGRAM_1_03 (the 1.03 Program disk) holds.
    public static TheoryData<string> ChartScreens103() => new(File.ReadLines(ChartScreenIndex103).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    private static string ChartScreenIndex103 => Path.Combine(AppContext.BaseDirectory, "Data", "Screens", "charts-1.03.txt");

    [Theory]
    [MemberData(nameof(ChartScreens103))]
    public void ChartRendering_MatchesExcel103sScreen(string name)
    {
        if (System103Fonts.Value is not { } fonts)
        {
            return;
        }

        var fields = File.ReadLines(ChartScreenIndex103).First(l => l.Split('\t')[0] == name).Split('\t');
        var expected = RenderTests.ReadPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        var actual = Rendering.ChartRenderer.Render(ChartDocument.Load(TestData.SamplePath(name)), fonts, title: fields[1], version: ExcelVersion.Excel103);
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                if (expected[x, y] != actual[x, y])
                {
                    differ++;
                }
            }
        }

        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        Assert.Equal(int.Parse(fields[2], System.Globalization.CultureInfo.InvariantCulture), differ);
    }

    // Excel 1.03's and 1.5's sheet windows captured under System 3.2 (tests/Data/Screens/sheets-1.03.txt and
    // sheets-1.5.txt), drawn as each release draws them with that System's fonts: a zoom box, no bold digit width
    // carried over in 1.03 and later, and 1.5's scroll bars running to the sheet's last row and column in use.
    public static TheoryData<string, string> SheetScreensLater()
    {
        var data = new TheoryData<string, string>();
        foreach (string release in new[] { "1.01", "1.03", "1.04", "1.06", "1.5" })
        {
            foreach (string line in File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", $"sheets-{release}.txt")).Where(l => !l.StartsWith('#')))
            {
                data.Add(release, line.Split('\t')[0]);
            }
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(SheetScreensLater))]
    public void Rendering_MatchesLaterReleasesScreens(string release, string name)
    {
        if ((release == "1.03" ? System103Fonts : System15Fonts).Value is not { } fonts)
        {
            return;
        }

        string index = Path.Combine(AppContext.BaseDirectory, "Data", "Screens", $"sheets-{release}.txt");
        var fields = File.ReadLines(index).First(l => l.Split('\t')[0] == name).Split('\t');
        var expected = RenderTests.ReadPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        var version = release switch
        {
            "1.01" => ExcelVersion.Excel101,
            "1.03" => ExcelVersion.Excel103,
            "1.04" or "1.06" => ExcelVersion.Excel104,
            _ => ExcelVersion.Excel150,
        };
        var actual = Rendering.ExcelRenderer.Render(Load(name), fonts, new Rendering.ExcelRenderOptions { Title = fields[1], Version = version });
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                if (expected[x, y] != actual[x, y])
                {
                    differ++;
                }
            }
        }

        Assert.True(differ == 0 && (expected.Width, expected.Height) == (actual.Width, actual.Height), $"{differ} pixels differ from Excel {release}'s screen");
    }

    private static readonly Lazy<Rendering.MacFontSet?> System103Fonts = new(() => HfsSystemFonts("MACEXCEL_PROGRAM_1_03"));

    // Excel 1.5 runs under the System on MACEXCEL_SYSTEM_1_5, Excel 1.04's disk (System 3.2).
    private static readonly Lazy<Rendering.MacFontSet?> System15Fonts = new(() => HfsSystemFonts("MACEXCEL_SYSTEM_1_5"));

    // The same fonts drawn by the Mac II's ROM, for the windows captured on its colour screen.
    private static readonly Lazy<Rendering.MacFontSet?> System15MacIIFonts = new(() => HfsSystemFonts("MACEXCEL_SYSTEM_1_5", Rendering.MacRom.MacII));

    // The System the Mac II captures were made under, System 4.2 (System 5.0's System Tools disk), for the fonts System
    // 3.2 lacks: Geneva above 12 and New York.
    private static readonly Lazy<Rendering.MacFontSet?> System42MacIIFonts = new(() => HfsSystemFonts("MACEXCEL_SYSTEM_MACII", Rendering.MacRom.MacII));

    // Where a sample came from: the 1.00 sample it is a later release's save of ("Draw Clock 1.04", or itself), the
    // release that saved it, as the library lays it out, and whether it was drawn under System 3.2 (every later
    // release's save of a 1.00 sample, the French 1.01's included, which ran under Excel 1.04's System).
    private static (string Original, ExcelVersion Version, bool UnderSystem32) SampleOrigin(string path)
    {
        string release = SampleRelease(path);
        var version = release switch
        {
            "1.01" => ExcelVersion.Excel101,
            "1.03" => ExcelVersion.Excel103,
            "1.04" or "1.06" => ExcelVersion.Excel104,
            "1.5" => ExcelVersion.Excel150,
            _ => ExcelVersion.Excel100,
        };
        string file = Path.GetFileName(path), suffix = " " + release;
        bool copy = release != "1.00" && (release == "1.03" ? file.EndsWith(suffix, StringComparison.Ordinal) : IsCopyOf100Sample(path, suffix));
        return copy ? (file[..^suffix.Length], version, true) : (file, version, release is "1.03" or "1.5");
    }

    // The release whose folder holds a sample ("Excel 1.04/Draw Clock 1.04", with either separator, gives "1.04").
    private static string SampleRelease(string path) => path[..path.IndexOfAny(['/', '\\'])]["Excel ".Length..];

    // Whether a sample is a later release's save of the Excel 1.00 sample of the same name less the suffix.
    private static bool IsCopyOf100Sample(string path, string suffix)
    {
        string file = Path.GetFileName(path);
        return file.EndsWith(suffix, StringComparison.Ordinal)
            && File.Exists(Path.Combine(AppContext.BaseDirectory, "Samples", "Excel 1.00", file[..^suffix.Length]));
    }

    private static Rendering.MacFontSet? HfsSystemFonts(string variable, Rendering.MacRom rom = Rendering.MacRom.Rom128K)
    {
        string? path = Environment.GetEnvironmentVariable(variable);
        if (string.IsNullOrEmpty(path) || !File.Exists(path))
        {
            return null;
        }

        var system = HfsImage.Read(File.ReadAllBytes(path)).FirstOrDefault(f => f.File.Type == "ZSYS" && f.File.Name == "System");
        return system.File is null ? null : Rendering.MacFontSet.FromResourceFork(system.File.Resource, rom);
    }

    // Excel 1.5's chart windows captured under System 3.2 (tests/Data/Screens/charts-1.5.txt), with the pixels the
    // renderer still draws differently: 1.5 draws some area, pie and label details its own way (docs/Display.md).
    public static TheoryData<string> ChartScreens15() => new(File.ReadLines(ChartScreenIndex15).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    private static string ChartScreenIndex15 => Path.Combine(AppContext.BaseDirectory, "Data", "Screens", "charts-1.5.txt");

    [Theory]
    [MemberData(nameof(ChartScreens15))]
    public void ChartRendering_MatchesExcel15sScreen(string name)
    {
        if (System15Fonts.Value is not { } fonts)
        {
            return;
        }

        var fields = File.ReadLines(ChartScreenIndex15).First(l => l.Split('\t')[0] == name).Split('\t');
        var expected = RenderTests.ReadPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        var actual = Rendering.ChartRenderer.Render(ChartDocument.Load(TestData.SamplePath(name)), fonts, title: fields[1], version: ExcelVersion.Excel150);
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                if (expected[x, y] != actual[x, y])
                {
                    differ++;
                }
            }
        }

        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        Assert.Equal(int.Parse(fields[2], System.Globalization.CultureInfo.InvariantCulture), differ);
    }

    // Excel 1.5's chart windows on the Mac II's 256-colour screen (tests/Data/Screens/charts-colour.txt), each with a
    // data label's erased rectangle, which the renderer, drawing one bit, cannot draw (docs/Display.md).
    public static TheoryData<string> ChartScreensColour() => new(File.ReadLines(ChartScreenIndexColour).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    private static string ChartScreenIndexColour => Path.Combine(AppContext.BaseDirectory, "Data", "Screens", "charts-colour.txt");

    [Theory]
    [MemberData(nameof(ChartScreensColour))]
    public void ChartTextColours_MatchExcel15sColourScreen(string name)
    {
        // Each label's line erases its rectangle in the background colour ChartTextColours gives, or, where it does
        // not erase, leaves the area's pattern showing round the text (docs/Display.md).
        var fields = File.ReadLines(ChartScreenIndexColour).First(l => l.Split('\t')[0] == name).Split('\t');
        if (fields[3] == "-")
        {
            return;
        }

        var (left, top, right, bottom) = fields[3].Split(' ').Select(int.Parse).ToArray() is [var l, var t, var r, var b] ? (l, t, r, b) : default;
        var chart = ChartDocument.Load(SamplePath(name)).MainChart;
        var colours = ChartTextColours.OnColourScreen(chart.PointLabelTemplate, chart, meetsPlotArea: true);
        var screen = ReadColourPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        int text = 0, background = 0, others = 0;
        for (int y = top; y < bottom; y++)
        {
            for (int x = left; x < right; x++)
            {
                int pixel = screen.Pixels[y * screen.Width + x];
                if (pixel == Rendering.ColourBitmap.ScreenRgb(colours.Text))
                {
                    text++;
                }
                else if (pixel == Rendering.ColourBitmap.ScreenRgb(colours.Background))
                {
                    background++;
                }
                else
                {
                    others++;
                }
            }
        }

        Assert.True(text > 0, $"{name}: no pixel of the text's colour");
        if (colours.Erases)
        {
            Assert.Equal(0, others);
        }
        else
        {
            Assert.True(others > 0, $"{name}: the rectangle is erased");
        }
    }

    [Theory]
    [MemberData(nameof(ChartScreensColour))]
    public void ChartRendering_MatchesExcel15sColourScreen(string name)
    {
        // Drawn with System 3.2's fonts, which draw these windows as System 4.2's, the System they were captured under.
        if (System15MacIIFonts.Value is not { } fonts)
        {
            return;
        }

        var fields = File.ReadLines(ChartScreenIndexColour).First(l => l.Split('\t')[0] == name).Split('\t');
        var expected = ReadColourPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        var actual = Rendering.ChartRenderer.RenderColour(ChartDocument.Load(SamplePath(name)), fonts, title: fields[1]);
        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                differ += expected.Pixels[y * expected.Width + x] != Rendering.ColourBitmap.ScreenRgb(actual[x, y]) ? 1 : 0;
            }
        }

        Assert.Equal(int.Parse(fields[2], System.Globalization.CultureInfo.InvariantCulture), differ);
    }

    // Excel 1.5's sheet windows on the Mac II's 256-colour screen (tests/Data/Screens/sheets-colour.txt).
    public static TheoryData<string> SheetScreensColour() => new(File.ReadLines(SheetScreenIndexColour).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    private static string SheetScreenIndexColour => Path.Combine(AppContext.BaseDirectory, "Data", "Screens", "sheets-colour.txt");

    [Theory]
    [MemberData(nameof(SheetScreensColour))]
    public void SheetRendering_MatchesExcel15sColourScreen(string name)
    {
        var fields = File.ReadLines(SheetScreenIndexColour).First(l => l.Split('\t')[0] == name).Split('\t');
        if ((fields is [.., "4.2"] ? System42MacIIFonts : System15MacIIFonts).Value is not { } fonts)
        {
            return;
        }

        var expected = ReadColourPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
        var document = Load(name);
        document.Fonts = fonts;
        var actual = Rendering.ExcelRenderer.RenderColour(document, fonts, new Rendering.ExcelRenderOptions { Title = fields[1] });
        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                differ += expected.Pixels[y * expected.Width + x] != Rendering.ColourBitmap.ScreenRgb(actual[x, y]) ? 1 : 0;
            }
        }

        Assert.Equal(int.Parse(fields[2], System.Globalization.CultureInfo.InvariantCulture), differ);
    }

    // Excel 1.5's sheet and chart windows on the Mac II at 16 colours, 4 greys and black and white
    // (tests/Data/Screens/depths.txt): a Render sample is a sheet, a Draw sample a chart.
    public static TheoryData<string> ScreensAtDepths() => new(File.ReadLines(ScreenIndexDepths).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    private static string ScreenIndexDepths => Path.Combine(AppContext.BaseDirectory, "Data", "Screens", "depths.txt");

    [Theory]
    [MemberData(nameof(ScreensAtDepths))]
    public void Rendering_MatchesExcel15sScreenAtItsDepth(string name)
    {
        // At 4 bits a pixel Excel draws in colour, which the 16-colour table shows in colours of its own; at 2 and 1 it
        // draws in black and white, as on the Mac Plus (docs/Display.md, "Excel 1.5 in colour").
        if (System15MacIIFonts.Value is not { } fonts)
        {
            return;
        }

        var (title, depth, pixels) = File.ReadLines(ScreenIndexDepths).Select(l => l.Split('\t')).First(f => f[0] == name) switch
        {
            [_, var t, var d, var p] => (t, int.Parse(d, System.Globalization.CultureInfo.InvariantCulture), int.Parse(p, System.Globalization.CultureInfo.InvariantCulture)),
            var f => throw new InvalidDataException($"{name}: {f.Length} fields"),
        };
        byte[] png = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png"));
        var expected = depth == 1 ? MonoAsRgb(RenderTests.ReadPng(png)) : ReadColourPng(png);
        Rendering.ColourBitmap actual;
        if (name.StartsWith("Draw ", StringComparison.Ordinal))
        {
            actual = Rendering.ChartRenderer.RenderColour(ChartDocument.Load(SamplePath(name)), fonts, title: title, depth: depth);
        }
        else
        {
            var document = Load(name);
            document.Fonts = fonts;
            actual = Rendering.ExcelRenderer.RenderColour(document, fonts, new Rendering.ExcelRenderOptions { Title = title }, depth);
        }

        Assert.Equal(depth, actual.Depth);
        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                differ += expected.Pixels[y * expected.Width + x] != Rendering.ColourBitmap.ScreenRgb(actual[x, y], depth) ? 1 : 0;
            }
        }

        Assert.Equal(pixels, differ);
    }

    // A one-bit PNG, as excel-test run writes a 1-bit screen: each pixel as 0xRRGGBB.
    private static (int Width, int Height, int[] Pixels) MonoAsRgb(Rendering.MonoBitmap bitmap)
    {
        var pixels = new int[bitmap.Width * bitmap.Height];
        for (int y = 0; y < bitmap.Height; y++)
        {
            for (int x = 0; x < bitmap.Width; x++)
            {
                pixels[y * bitmap.Width + x] = bitmap[x, y] ? 0x000000 : 0xFFFFFF;
            }
        }

        return (bitmap.Width, bitmap.Height, pixels);
    }

    [Fact]
    public void ScreenRgb_IsTheColourTableOfTheScreensDepth()
    {
        // The 16-colour table has colours of its own, such as a dark green for QuickDraw's green; the captures' palettes
        // hold them. Below 4 bits Excel draws only black and white.
        var screen = ReadColourPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", "Render Sheet Colours 1.5 Depth 4.png")));
        foreach (var colour in Enum.GetValues<ExcelColor>())
        {
            Assert.Contains(Rendering.ColourBitmap.ScreenRgb(colour, 4), screen.Pixels);
            Assert.Equal(Rendering.ColourBitmap.ScreenRgb(colour), Rendering.ColourBitmap.ScreenRgb(colour, 8));
        }

        Assert.Equal(0x006411, Rendering.ColourBitmap.ScreenRgb(ExcelColor.Green, 4));
        Assert.Equal((0x000000, 0xFFFFFF), (Rendering.ColourBitmap.ScreenRgb(ExcelColor.Black, 1), Rendering.ColourBitmap.ScreenRgb(ExcelColor.White, 2)));
        Assert.Throws<ArgumentOutOfRangeException>(() => Rendering.ColourBitmap.ScreenRgb(ExcelColor.Red, 2));
        Assert.Throws<ArgumentOutOfRangeException>(() => Rendering.ColourBitmap.ScreenRgb(ExcelColor.Red, 3));
    }

    [Fact]
    public void NumberFormatColours_AreTheSectionsTheValueTakes()
    {
        // Excel 1.5 draws a number in the colour of the section it takes and text in its text section's (docs/Display.md).
        var document = Load("Render Sheet Colours 1.5");
        ExcelColor? Colour(int row, int column) => ExcelValueFormatter.LayoutCell(document, row, column, ExcelVersion.Excel150)?.Color;
        Assert.Equal([ExcelColor.Black, ExcelColor.White, ExcelColor.Red, ExcelColor.Green, ExcelColor.Blue, ExcelColor.Yellow, ExcelColor.Magenta, ExcelColor.Cyan],
            Enumerable.Range(0, 8).Select(row => Colour(row, 1)));
        Assert.Equal([ExcelColor.Blue, ExcelColor.Red, ExcelColor.Green, ExcelColor.Magenta, ExcelColor.Red, null],
            Enumerable.Range(0, 6).Select(row => Colour(row, 2)));
        Assert.Null(Colour(0, 0));

        // Releases before 1.5 have no colours.
        Assert.Null(ExcelValueFormatter.LayoutCell(document, 0, 1, ExcelVersion.Excel103)?.Color);
    }

    [Fact]
    public void ChartAreaFormat_PatternSetPixelsAreTheForegroundColour()
    {
        // Excel 1.5 draws an area's set pixels in its foreground colour (bits 3–0 of byte 4) and its clear pixels in its
        // background colour (bits 7–4): a solid yellow-on-red plot area is yellow, a 25% grey one mostly red (spec §16.4).
        foreach (var (name, most) in (ReadOnlySpan<(string, ExcelColor)>)[("Draw Colour Plot Solid Most 1.5", ExcelColor.Yellow), ("Draw Colour Plot Black 1.5", ExcelColor.Red)])
        {
            var area = ChartDocument.Load(SamplePath(name)).MainChart.PlotArea;
            Assert.Equal((ExcelColor.Yellow, ExcelColor.Red), (area.ForegroundColor, area.BackgroundColor));
            var screen = ReadColourPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", name + ".png")));
            int count = 0;
            for (int y = 50; y < 90; y++)
            {
                for (int x = 180; x < 196; x++)
                {
                    count += screen.Pixels[y * screen.Width + x] == Rendering.ColourBitmap.ScreenRgb(most) ? 1 : 0;
                }
            }

            Assert.True(count > 40 * 16 / 2, $"{name}: {count} of 640 pixels are {most}");
        }
    }

    // An 8-bit indexed-colour PNG, as excel-test run writes a colour screen: each pixel as 0xRRGGBB.
    private static (int Width, int Height, int[] Pixels) ReadColourPng(byte[] png)
    {
        int position = 8, width = 0, height = 0;
        byte[] palette = [];
        var data = new MemoryStream();
        while (position < png.Length)
        {
            int length = System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(png.AsSpan(position));
            var type = png.AsSpan(position + 4, 4);
            var chunk = png.AsSpan(position + 8, length);
            if (type.SequenceEqual("IHDR"u8))
            {
                (width, height) = (System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(chunk), System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(chunk[4..]));
                Assert.Equal((8, 3), (chunk[8], chunk[9]));
            }
            else if (type.SequenceEqual("PLTE"u8))
            {
                palette = chunk.ToArray();
            }
            else if (type.SequenceEqual("IDAT"u8))
            {
                data.Write(chunk);
            }

            position += 12 + length;
        }

        data.Position = 0;
        using var zlib = new System.IO.Compression.ZLibStream(data, System.IO.Compression.CompressionMode.Decompress);
        var rows = new byte[(width + 1) * height];
        zlib.ReadExactly(rows);
        var pixels = new int[width * height];
        for (int y = 0; y < height; y++)
        {
            Assert.Equal(0, rows[y * (width + 1)]);
            for (int x = 0; x < width; x++)
            {
                int index = 3 * rows[y * (width + 1) + 1 + x];
                pixels[y * width + x] = palette[index] << 16 | palette[index + 1] << 8 | palette[index + 2];
            }
        }

        return (width, height, pixels);
    }

    private static readonly Lazy<Rendering.MacFontSet?> SystemFonts = new(() => LoadSystemFonts(Rendering.MacRom.Rom128K));

    // The same System's fonts drawn by the 64K ROM's Font Manager and QuickDraw.
    private static readonly Lazy<Rendering.MacFontSet?> SystemFonts64K = new(() => LoadSystemFonts(Rendering.MacRom.Rom64K));

    private static Rendering.MacFontSet? LoadSystemFonts(Rendering.MacRom rom)
    {
        string? path = Environment.GetEnvironmentVariable("MACEXCEL_SYSTEM");
        if (string.IsNullOrEmpty(path) || !File.Exists(path))
        {
            return null;
        }

        byte[] bytes = File.ReadAllBytes(path);
        return bytes.Length > 1026 && bytes[1024] == 0xD2 && bytes[1025] == 0xD7
            ? Rendering.MacFontSet.FromResourceFork(MfsImage.Read(bytes).Files.First(f => f.Name == "System").Resource, rom)
            : Rendering.MacFontSet.FromResourceFork(bytes, rom);
    }

    [Theory]
    [InlineData("Render Geneva 11", "Render Geneva 11 64K", "Test:F Geneva 11 saved")]
    [InlineData("Render Times 12", "Render Times 12 64K", "Test:F Times 12 saved")]
    public void Rendering_MatchesThe64KRomsScreen(string sample, string screen, string title)
    {
        // Excel 1.00 on the 512K Mac's 64K ROM (excel-test run with that ROM): Geneva 11, a size the System has no
        // bitmap for, is 240/256 of Geneva 12 with its ascent and descent rounded down, stretched by StretchBits'
        // error term, while Times, which the System lacks, is Geneva 12 there as on the Mac Plus.
        if (SystemFonts64K.Value is not { } fonts)
        {
            return;
        }

        var expected = RenderTests.ReadPng(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Screens", screen + ".png")));
        var document = Load(sample);
        document.Fonts = fonts;
        var actual = Rendering.ExcelRenderer.Render(document, fonts, new Rendering.ExcelRenderOptions { Title = title });
        Assert.Equal((expected.Width, expected.Height), (actual.Width, actual.Height));
        int differ = 0;
        for (int y = 0; y < expected.Height; y++)
        {
            for (int x = 0; x < expected.Width; x++)
            {
                differ += expected[x, y] != actual[x, y] ? 1 : 0;
            }
        }

        Assert.Equal(0, differ);

        // GetFontInfo rounds Geneva 11's descent (3 × 240/256) down to 2, so its rows are 14 pixels, not the Mac Plus's 15.
        var geneva11 = fonts.GetFont(3, 11)!;
        Assert.Equal((11, 2, 0), (geneva11.Ascent, geneva11.Descent, geneva11.Leading));
        Assert.Equal((11, 3, 1), (SystemFonts.Value!.GetFont(3, 11)!.Ascent, SystemFonts.Value.GetFont(3, 11)!.Descent, SystemFonts.Value.GetFont(3, 11)!.Leading));
    }

    [Theory]
    [InlineData("Render Basics", 29, 0)]
    [InlineData("Render Geneva 12", 32, 5)]
    [InlineData("Render Geneva 11", 32, 5)]
    [InlineData("Render New York 10", 26, 3)]
    [InlineData("Render Monaco 9", 26, 3)]
    [InlineData("Render Row 16383", 45, 0)]
    public void RenderedWindows_SaveTheirHeadingWidthAndPatternPhase(string name, int headingWidth, int phase)
    {
        // Excel 1.00 sizes the row-heading strip for the standard font and the widest row number shown, and saves the
        // pane's pattern phase, which the gridlines' dots follow (spec §13, docs/Display.md).
        var window = Load(name).Windows[0];
        Assert.Equal(headingWidth, window.RowHeadingWidth);
        Assert.Equal(phase, window.GetPatternPhase(0));
    }

    [Theory]
    [InlineData("Render Split H", 118, 0, 8, 8, 5)]
    [InlineData("Render Split V", 0, 198, 0, 0, 2)]
    [InlineData("Render Split Both", 118, 198, 8, 8, 2)]
    [InlineData("Render Split Geneva 12", 118, 198, 6, 6, 1)]
    public void SplitWindows_StartTheirSecondPanesWhereTheSplitCuts(string name, int across, int down, int bottomRow, int lowerTopRow, int rightLeftColumn)
    {
        // Excel 1.00's windows split by dragging the split boxes to y = 120 and x = 200: the split is saved two pixels
        // before where the button was let go, and the second panes start at the row or column the split cuts through,
        // the first panes' last (spec §13). Geneva 10 rows are 13 pixels and columns 75; Geneva 12 rows 16, columns 85.
        var window = Load(name).Windows[0];
        Assert.Equal(across, window.HorizontalSplit);
        Assert.Equal(down, window.VerticalSplit);
        if (across > 0)
        {
            Assert.Equal(bottomRow, window.BottomRow);
            Assert.Equal(lowerTopRow, window.TopRowLowerPanes);
        }

        if (down > 0)
        {
            // The left panes show that column in part, and the one before it whole.
            Assert.Equal(rightLeftColumn, window.LeftColumnRightPanes);
            Assert.Equal(rightLeftColumn, window.RightColumn);
            Assert.Equal(rightLeftColumn - 1, window.LastWholeColumn);
        }
    }

    [Fact]
    public void SplitWindows_KeepAPatternPhaseForEachPane()
    {
        // The window split both ways, then the lower panes scrolled 6,396 rows (to row 6405) and the right panes 84
        // columns (to CI), each by dragging a thumb: the phases
        // are upper left, upper right, lower left and lower right, the last the sum of the two between (spec §13).
        var window = Load("Render Split Scroll").Windows[0];
        Assert.Equal(6404, window.TopRowLowerPanes);
        Assert.Equal(86, window.LeftColumnRightPanes);
        Assert.Equal([0, 4, 7, 3], Enumerable.Range(0, 4).Select(window.GetPatternPhase));
        Assert.Equal((window.GetPatternPhase(1) + window.GetPatternPhase(2)) % 8, window.GetPatternPhase(3));
    }

    [Fact]
    public void Mod_QuotientMustBeBelow2To27()
    {
        // MOD in Excel 1.00 gives #NUM! once the quotient reaches 2^27 (MOD Limit: rows 17 and 18, then 1E8 and 1E9 as
        // quotients of 100 by 1E-6 and 1E-7; docs/Calculation.md).
        var document = Load("MOD Limit");
        Assert.Equal(0, document.Cells["B17"].Value.Number);                    // MOD(134217727,1)
        Assert.Equal(ExcelError.Number, document.Cells["B18"].Value.Error);     // MOD(134217728,1)
        Assert.Equal(ExcelValueKind.Number, document.Cells["B31"].Value.Kind);   // MOD(100,0.000001)
        Assert.Equal(ExcelError.Number, document.Cells["B32"].Value.Error);     // MOD(100,0.0000001)
    }

    [Fact]
    public void PageBreaks_SaveTheLastRowAndColumnBeforeEachBreak()
    {
        // SET.PAGE.BREAK with B5 selected and then E14: column breaks after A and D, row breaks after rows 4 and 13
        // (spec §14), each drawn over that row's or column's gridline (Render Page Breaks Two's capture).
        var document = Load("Render Page Breaks Two");
        Assert.Equal([0, 3], document.ColumnPageBreaks);
        Assert.Equal([3, 12], document.RowPageBreaks);
    }

    [Fact]
    public void NameEquivalents_ExcelMatchesNamesIgnoringCaseAccentsAndLigatures()
    {
        // DEFINE.NAME in Excel 1.00: twelve names, then twelve more each equal to one of them but for case, accents or
        // a ligature. Each later name replaced the earlier one's spelling in place, and Excel keeps them in the order of
        // their keys, Æ as AE coming before Ä as A (spec §11).
        var document = Load("Name Equivalents");
        Assert.Equal(
            ["aæx", "AÄX", "aÇx", "aéx", "aîx", "aÑx", "aŒx", "aøx", "aüx", "aÿx", "AZX", "Bx", "Criteria", "Database", "Print_Area", "Print_Titles", "Recorder"],
            document.Names.Select(n => n.Name));
        Assert.True(document.NamesAreSorted);
    }

    // The formulas of Referenced Cells, one to a row of column A. Each would size the table differently if Excel's rule
    // (spec §6.1) were not as found: D20 (21 x 5), rows 50:51 (52 rows), columns F:G (8 columns), B2:B16384 and B2:IV2
    // (an area reaching the last row or column, which does not count), a name for $Z$90 (91 x 27) and another
    // document's cell (which does not count).
    private static readonly string[] ReferencedFormulas = ["=D20", "=SUM(50:51)", "=SUM(F:G)", "=SUM(B2:B16384)", "=SUM(B2:IV2)", "=Far", "=Other!K99"];

    private static ExcelDocument BuildReferencedCells(bool macro)
    {
        var document = macro ? ExcelDocument.CreateMacroSheet() : ExcelDocument.CreateWorksheet();
        document.ExternalDocuments.Add(new ExcelExternalDocument("Other"));
        var far = new ExcelDefinedName("Far");
        far.SetDefinition("=$Z$90", document);
        document.Names.Add(far);
        for (int i = 0; i < ReferencedFormulas.Length; i++)
        {
            var formula = ExcelFormula.Parse(ReferencedFormulas[i], document);
            formula.SetResult(0);
            document.Cells[i, 0].SetFormula(formula);
        }

        return document;
    }

    [Theory]
    [InlineData("Referenced Cells", false, 91, 27)]
    [InlineData("Referenced Cells Macro", true, 8, 2)]
    public void ReferencedCells_ExcelGrowsAWorksheetsTableToCoverTheCellsItsFormulasReferTo(string name, bool macro, int rows, int columns)
    {
        // Excel opened the library's sheet (a 7 x 1 table with its margin, 8 x 2) and grew the worksheet's table to
        // cover $Z$90 through the name Far, plus the margin; the macro sheet's stayed as it was. The library sizes a
        // sheet it writes the same way.
        var excel = Load(name);
        Assert.Equal((rows, columns), (excel.Cells.RowCount, excel.Cells.ColumnCount));
        var library = ExcelDocument.Read(BuildReferencedCells(macro).ToArray());
        Assert.Equal((rows, columns), (library.Cells.RowCount, library.Cells.ColumnCount));
    }

    [Theory]
    [InlineData("Name Relative Down", "Down", "C5", "2CC01403", 25, 6)]
    [InlineData("Name Relative Wrap Row", "Up", "A1", "2CBFFF00", 16384, 1)]
    [InlineData("Name Relative Wrap Column", "Left", "A1", "2C4000FF", 1, 256)]
    public void NameRelative_ExcelGrowsTheTableToTheCellsTheNameRefersToFromWhereItIsUsed(string sample, string name, string usedAt, string definition, int rows, int columns)
    {
        // Each sheet started empty; a macro defined the name with R1C1 offsets from one cell and typed =name into
        // another. Down is R[20]C[3] from C5, F25: the table is 25 x 6, still in the count form, with no margin. Up is
        // R[-1]C1 and Left R1C[-1], defined from A2 and B1 and used in A1: they wrap round to A16384 and IV1.
        var document = Load(sample);
        Assert.Equal(definition, Convert.ToHexString(document.Names.Single(n => n.Name == name).Definition.Span));
        Assert.Equal("=" + name, document.Cells[usedAt].Formula!.ToText(document));
        Assert.Equal((rows, columns), (document.Cells.RowCount, document.Cells.ColumnCount));
    }

    [Fact]
    public void NameRelativeOff_ExcelRefusesAFormulaWhoseTableWouldNotFitInMemory()
    {
        // Up3 is R[-3]C[-2], defined from E10. Typed in A1 it would refer to IU16382, a 16382 x 255 table of about
        // 25 MB: FORMULA gave #VALUE! and the sheet stayed empty.
        var document = Load("Name Relative Off");
        Assert.Equal("2CFFFDFE", Convert.ToHexString(document.Names.Single(n => n.Name == "Up3").Definition.Span));
        Assert.Empty(document.Cells.NonEmptyCells);
    }

    [Theory]
    [InlineData("F6", "=B$2:$C3:B2:C3")]
    [InlineData("F7", "=(A1:B2,C3):B2:C3")]
    [InlineData("F8", "=A1:B2:C3")]
    [InlineData("F9", "=A1:B2:C3:D4")]
    [InlineData("F10", "=IF(TRUE,A1):B2")]
    [InlineData("F11", "=INDEX(A1:C3,1,1):B2:C3")]
    [InlineData("F12", "=-A1:B2")]
    [InlineData("F13", "=A1 IF(TRUE,B2)")]
    public void RangePairs_ExcelPairsCellsIntoAnAreaBeforeOtherRanges(string address, string text)
    {
        // Excel 1.00 entered each formula again from GET.FORMULA's text (--recompile), so these are its own tokens:
        // B2:C3 after another range is one area, and functions that can return a reference are range operands
        // (spec §15.4). The library compiles the same text to the same tokens.
        var document = Load("Range Pairs");
        var excel = document.Cells[address].Formula!;
        Assert.Equal(text, excel.ToText(document));
        var library = ExcelFormula.Parse(text, document);
        Assert.Equal(Convert.ToHexString(FormulaTokens.ClearStaleBytes(excel.Expression)), Convert.ToHexString(FormulaTokens.ClearStaleBytes(library.Expression)));
    }

    [Theory]
    [InlineData("F7", "=A:A:B:B")]
    [InlineData("F8", "=$B:$B:B:B")]
    [InlineData("F9", "=$A:$B")]
    [InlineData("F10", "=1:1:3:3")]
    [InlineData("F11", "=B:B:$B:$B")]
    [InlineData("F12", "=A$1:B$2")]
    public void R1C1WholeColumns_FormulaCompilesRelativeWholeColumnsAsTwoAreas(string address, string text)
    {
        // FORMULA, which reads R1C1 whatever A1.R1C1 says, in F5:F12: =A:B and =$B:B in A1 were refused, and
        // C[-5]:C[-4], C2:C[-4], C1:C2, R[-9]:R[-7], C[-4]:C2 and R1C[-5]:R2C[-4] gave these. Only whole columns
        // absolute at both ends are one area (docs/ExcelBugs.md).
        var document = Load("R1C1 Whole Columns");
        Assert.Null(document.Cells.Find(4, 5)?.Formula);
        Assert.Null(document.Cells.Find(5, 5)?.Formula);
        Assert.Equal(text, document.Cells[address].Formula!.ToText(document));
    }

    [Theory]
    [InlineData("Calc 1")]
    [InlineData("Calc 2")]
    [InlineData("Calc 3")]
    public void Calc_SamplesHoldTheResultsTheReferenceRecords(string sample)
    {
        // tests/Data/calc-1.00.txt records, section by section, each formula of the Calc samples with the result
        // Excel 1.00 stored for it (docs/Calculation.md): the double in hex and as General shows it, text in quotes,
        // or a logical value or error.
        var expected = new List<string>();
        bool inSection = false;
        foreach (string line in File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "calc-1.00.txt")))
        {
            if (line.StartsWith("## ", StringComparison.Ordinal))
            {
                inSection = line == "## " + sample;
            }
            else if (inSection && line.StartsWith('='))
            {
                expected.Add(line);
            }
        }

        var document = Load(sample);
        var actual = new List<string>();
        for (int row = 0; row < document.Cells.RowCount; row++)
        {
            for (int column = 0; column < document.Cells.ColumnCount; column++)
            {
                if (document.Cells.Find(row, column)?.Formula is not { } formula)
                {
                    continue;
                }

                var value = formula.Result;
                string shown = value.Kind switch
                {
                    ExcelValueKind.Number => $"{BitConverter.DoubleToInt64Bits(value.Number):X16}  {ExcelValueFormatter.FormatGeneral(value.Number, 20)}",
                    ExcelValueKind.Text => $"\"{value.Text}\"",
                    _ => value.ToString(),
                };
                actual.Add($"{formula.ToText(document)}\t{shown}");
            }
        }

        Assert.NotEmpty(expected);
        Assert.Equal(expected, actual);
    }

    [Fact]
    public void RandNow_FollowTheToolboxGeneratorAndTheClock()
    {
        // Excel 1.00 recalculated Rand Now 1 and then Rand Now 2 in one session: RAND carries on the Toolbox's
        // Random from seed 1 (34 calls in the first sheet), its word taken unsigned over 65,536; NOW is whole seconds.
        int seed = 1;
        foreach (string name in new[] { "Rand Now 1", "Rand Now 2" })
        {
            var document = Load(name);
            var calculator = new ExcelCalculator(document) { RandomSeed = seed };
            int checkedCount = 0;
            for (int row = 0; row < document.Cells.RowCount; row++)
            {
                if (document.Cells.Find(row, 1)?.Formula is not { } formula)
                {
                    continue;
                }

                string text = formula.ToText(document);
                if (text.Contains("NOW", StringComparison.Ordinal))
                {
                    if (text == "=NOW()")
                    {
                        // The clock set to the second Excel read gives Excel's double.
                        double serial = formula.Result.Number;
                        long seconds = (long)Math.Round(serial * 86400);
                        var clock = new FixedClock(new DateTime(1904, 1, 1).AddSeconds(seconds));
                        var atThatTime = new ExcelCalculator(document) { TimeProvider = clock };
                        Assert.True(atThatTime.TryEvaluate(new ExcelCellAddress(row, 1), out var now));
                        Assert.Equal(BitConverter.DoubleToInt64Bits(serial), BitConverter.DoubleToInt64Bits(now.Number));
                    }

                    continue;
                }

                Assert.True(calculator.TryEvaluate(new ExcelCellAddress(row, 1), out var value));
                Assert.Equal(BitConverter.DoubleToInt64Bits(formula.Result.Number), BitConverter.DoubleToInt64Bits(value.Number));
                checkedCount++;
            }

            Assert.Equal(33, checkedCount);
            seed = calculator.RandomSeed;
        }
    }

    private sealed class FixedClock(DateTime local) : TimeProvider
    {
        public override TimeZoneInfo LocalTimeZone => TimeZoneInfo.Utc;

        public override DateTimeOffset GetUtcNow() => new(DateTime.SpecifyKind(local, DateTimeKind.Utc));
    }

    [Fact]
    public void CommandMacro_ChangesTheSheetAsExcelDid()
    {
        // Excel 1.00 ran Fill (tests/Data/command-macros.txt) on the worksheet in tests/Data/Command Macros Input: SELECT
        // and FORMULA with R1C1 text and typed values, a refused A1 formula, a GOTO loop, a nested macro, DEFINE.NAME,
        // CLEAR and DELETE.NAME. The runner, given the same two files, leaves the sheet as Excel saved it.
        var macros = Load("Excel 1.00/Command Macros/CM saved");
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Command Macros Input")));
        var excel = Load("Excel 1.00/Command Macros/Command Macros");
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run("Fill"));
        Assert.Equal(new ExcelCellAddress(1, 4), runner.ActiveCell);

        var addresses = new HashSet<ExcelCellAddress>();
        foreach (var cell in sheet.Cells.NonEmptyCells)
        {
            addresses.Add(new ExcelCellAddress(cell.Row, cell.Column));
        }

        foreach (var cell in excel.Cells.NonEmptyCells)
        {
            addresses.Add(new ExcelCellAddress(cell.Row, cell.Column));
        }

        foreach (var address in addresses)
        {
            var ours = sheet.Cells.Find(address);
            var theirs = excel.Cells.Find(address);
            Assert.Equal(theirs?.Value ?? ExcelValue.Empty, ours?.Value ?? ExcelValue.Empty);
            Assert.Equal(theirs?.Formula?.ToText(excel), ours?.Formula?.ToText(sheet));
            Assert.Equal(theirs?.NumberFormat ?? 0, ours?.NumberFormat ?? 0);
        }

        Assert.Equal("$D$1", sheet.Names.Single(n => n.Name == "Total").GetDefinitionText(sheet));
        Assert.True(sheet.Names.Single(n => n.Name == "Rate").Definition.IsEmpty);
        Assert.Equal("=C2+1", sheet.Cells["C3"].Formula!.ToText(sheet));
        Assert.False(sheet.Cells.Find(ExcelCellAddress.Parse("H2"))?.HasValue ?? false); // =$C$2*2 is A1 text, which FORMULA refuses
    }

    [Theory]
    [InlineData("Edit1", "Editing Fill Input", "Editing Fill")]
    [InlineData("Edit2", "Editing Insert Input", "Editing Insert")]
    public void EditingCommands_ChangeTheSheetAsExcelDid(string macro, string input, string result)
    {
        // Excel 1.00 ran Edit1 (FILL.DOWN, FILL.RIGHT, COPY, CUT and PASTE, FORMAT.NUMBER, STYLE, ALIGNMENT, CLEAR) and
        // Edit2 (INSERT and EDIT.DELETE of rows, a column and shifted cells) on the worksheets in tests/Data
        // (tests/Data/editing-commands.txt). The runner leaves each sheet as Excel saved it: values, formulas, number
        // formats, bold and alignment, and the name Rng.
        var macros = Load("Excel 1.00/Editing Commands/EM saved");
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", input)));
        var excel = Load("Excel 1.00/Editing Commands/" + result);
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run(macro));

        static string Show(ExcelDocument document, ExcelCell? cell)
            => cell is null || (!cell.HasValue && cell.NumberFormat == 0 && !cell.Bold && cell.Alignment == ExcelAlignment.General)
                ? string.Empty
                : $"{cell.Formula?.ToText(document)}|{cell.Value}|{cell.NumberFormat}|{cell.Bold}|{cell.Alignment}";

        var addresses = new HashSet<(int, int)>();
        foreach (var cell in sheet.Cells.NonEmptyCells)
        {
            addresses.Add((cell.Row, cell.Column));
        }

        foreach (var cell in excel.Cells.NonEmptyCells)
        {
            addresses.Add((cell.Row, cell.Column));
        }

        foreach (var (row, column) in addresses)
        {
            Assert.Equal(Show(excel, excel.Cells.Find(row, column)), Show(sheet, sheet.Cells.Find(row, column)));
        }

        Assert.Equal(excel.NumberFormats.Count, sheet.NumberFormats.Count);
        if (result == "Editing Insert")
        {
            Assert.Equal("$D$4:$D$6", sheet.Names.Single(n => n.Name == "Rng").GetDefinitionText(sheet));
        }
    }

    public static TheoryData<string> ArrayEditingCases()
    {
        var data = new TheoryData<string>();
        foreach (var line in File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Data", "array-editing.txt")))
        {
            if (!line.StartsWith('#') && !line.StartsWith("setup\t", StringComparison.Ordinal))
            {
                data.Add(line.Split('\t')[0]);
            }
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(ArrayEditingCases))]
    public void ArrayEditing_IsWhatExcelDid(string name)
    {
        // Excel 1.00 made an array formula and a table on a sheet, then edited it (tests/Data/array-editing.txt):
        // inserted and deleted rows, columns and cells, cut, copied and pasted, cleared, entered, filled and sorted. Each
        // command gives what Excel's gave, refused edits #VALUE! or TRUE, and the sheet is as Excel saved it.
        var lines = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Data", "array-editing.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).ToArray();
        var fields = lines.Single(l => l[0] == name);
        var (@case, setup, result) = (fields[1], fields[2], fields[3]);
        string[] commands = [.. lines.Single(l => l[0] == "setup" && l[1] == setup)[2..], .. fields[4..]];
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < commands.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(commands[i], macros));
        }

        macros.Cells[commands.Length, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Array Editing Input")));
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < commands.Length; i++)
        {
            string expected = i == commands.Length - 1 ? result : "TRUE";
            Assert.Equal($"{@case} {commands[i]} {expected}", $"{@case} {commands[i]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        AssertSameCells(Load("Excel 1.00/Array Editing/" + name), sheet);
    }

    [Theory]
    [InlineData("RM", "=FORMULA(5)")]
    [InlineData("RN", "=FORMULA(5)", "=CALCULATE.NOW()")]
    [InlineData("RF", "=FORMULA(\"=2+3\")")]
    [InlineData("RT", "=FORMULA(\"=FORMULA(7)\")")]
    public void MacroSheetRecalculation_WorksOutOnlyWhatACommandEnters(string name, params string[] commands)
    {
        // Excel 1.00 ran Go on its own macro sheet, active (=RUN(!$C$1)): Go selects A1 and enters 5, =2+3 or =FORMULA(7)
        // there, RN then CALCULATE.NOW. Excel works out the formula entered and nothing else: =A1*2+1 keeps 0, even after
        // CALCULATE.NOW, the SELECT in E1 never runs, and =FORMULA(7) is FALSE without entering 7. The runner leaves the
        // macro sheet's cells as Excel saved them.
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$C$1", default, macros);
        macros.Names.Add(go);
        string[] steps = ["=SELECT(!$A$1)", .. commands, "=RETURN()"];
        for (int i = 0; i < steps.Length; i++)
        {
            macros.Cells[i, 2].SetFormula(ExcelFormula.Parse(steps[i], macros));
        }

        macros.Cells["E1"].SetFormula(ExcelFormula.Parse("=IF(A1>0,SELECT(!$B$9),0)", macros));
        macros.Cells["E2"].SetFormula(ExcelFormula.Parse("=A1*2+1", macros));
        macros.Cells["E3"].SetFormula(ExcelFormula.Parse("=A3*2+1", macros));
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = macros };
        Assert.True(runner.Run("Go"));
        Assert.Equal(new ExcelCellAddress(0, 0), runner.ActiveCell);
        var excel = Load($"Excel 1.00/Macro Sheet Recalculation/{name} saved");
        foreach (string cell in (string[])["A1", "C2", "E1", "E2", "E3"])
        {
            var address = ExcelCellAddress.Parse(cell);
            if (excel.Cells.Find(address) is { } saved)
            {
                Assert.Equal($"{cell} {saved.Value}", $"{cell} {runner.GetMacroValue(address)}");
            }
        }
    }

    public static TheoryData<string> SplitPanesCases()
        => new(File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "split-panes.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    [Theory]
    [MemberData(nameof(SplitPanesCases))]
    public void SplitPanes_AreWhereExcel15PutThem(string name)
    {
        // Excel 1.5 split a window, froze and unfroze its panes and changed what they follow (tests/Data/split-panes.txt):
        // SPLIT by whole and fractional columns and rows, left out, negative and past the window; FREEZE.PANES, then
        // COLUMN.WIDTH, DISPLAY, FONT, INSERT, EDIT.DELETE and SIZE; ACTIVATE's pane. Each command gives what Excel's gave,
        // and the window's splits, frozen cell, active pane and the rows and columns each pane shows are as Excel saved
        // them.
        var fields = File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "split-panes.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).Single(l => l[0] == name);
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        int count = (fields.Length - 2) / 2;
        for (int i = 0; i < count; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(fields[2 + 2 * i], macros, ExcelVersion.Excel150));
        }

        macros.Cells[count, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros, ExcelVersion.Excel150));
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Blank 1.5 Input")));
        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel150) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < count; i++)
        {
            Assert.Equal($"{fields[2 + 2 * i]} {fields[3 + 2 * i]}", $"{fields[2 + 2 * i]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        var (excel, ours) = (Load("Excel 1.5/Split Panes/" + name).Windows[0], sheet.Windows[0]);
        Assert.Equal(
            ((short)excel.HorizontalSplit, (short)excel.VerticalSplit, excel.PanesFrozen, excel.ActivePane, (excel.Top, excel.Left, excel.Bottom, excel.Right)),
            ((short)ours.HorizontalSplit, (short)ours.VerticalSplit, ours.PanesFrozen, ours.ActivePane, (ours.Top, ours.Left, ours.Bottom, ours.Right)));
        if (excel.PanesFrozen)
        {
            Assert.Equal((excel.FrozenRow, excel.FrozenColumn), (ours.FrozenRow, ours.FrozenColumn));
        }

        Assert.Equal(
            (excel.TopRow, excel.BottomRow, excel.TopRowLowerPanes, excel.BottomRowLowerPanes, excel.RowHeadingWidth),
            (ours.TopRow, ours.BottomRow, ours.TopRowLowerPanes, ours.BottomRowLowerPanes, ours.RowHeadingWidth));
        Assert.Equal(
            (excel.LeftColumn, excel.RightColumn, excel.LastWholeColumn, excel.LeftColumnRightPanes, excel.RightColumnRightPanes, excel.LastWholeColumnRightPanes),
            (ours.LeftColumn, ours.RightColumn, ours.LastWholeColumn, ours.LeftColumnRightPanes, ours.RightColumnRightPanes, ours.LastWholeColumnRightPanes));
    }

    public static TheoryData<string, string> PrintCommandsCases()
    {
        var data = new TheoryData<string, string>();
        foreach (string line in File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "print-commands.txt")).Where(l => !l.StartsWith('#')))
        {
            string name = line.Split('\t')[0];
            data.Add("1.00", name);
            data.Add("1.5", name);
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(PrintCommandsCases))]
    public void PrintCommands_AreWhatExcelDid(string release, string name)
    {
        // Excel 1.00 and 1.5 set and removed page breaks, then inserted, deleted and moved cells around them; set the
        // print area and titles and changed what they follow; and ran PAGE.SETUP with every argument, in and out of range
        // (tests/Data/print-commands.txt). Each command gives what Excel's gave, and the page breaks, the print names and
        // the fields worked out from them, the print record and the cells are as Excel saved them.
        bool is15 = release == "1.5";
        var fields = File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "print-commands.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).Single(l => l[0] == name);
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        int count = (fields.Length - 2) / 2;
        for (int i = 0; i < count; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(fields[2 + 2 * i], macros));
        }

        macros.Cells[count, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", is15 ? "Blank 1.5 Input" : "Format Blank Input")));
        var runner = new ExcelMacroRunner(macros, is15 ? ExcelVersion.Excel150 : ExcelVersion.Excel100) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < count; i++)
        {
            Assert.Equal($"{fields[2 + 2 * i]} {fields[3 + 2 * i]}", $"{fields[2 + 2 * i]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        var excel = Load(is15 ? $"Excel 1.5/Print Commands/{name} 1.5" : "Excel 1.00/Print Commands/" + name);
        Assert.Equal(excel.ColumnPageBreaks, sheet.ColumnPageBreaks);
        Assert.Equal(excel.RowPageBreaks, sheet.RowPageBreaks);
        Assert.Equal(Definitions(excel), Definitions(sheet));
        var (theirs, ours) = (excel.State, sheet.State);
        Assert.Equal(
            (theirs.HasPrintArea, theirs.PrintAreaIsOneRange, theirs.PrintAreaRange, theirs.PrintTitleColumnsWidth, theirs.PrintTitleRowCount),
            (ours.HasPrintArea, ours.PrintAreaIsOneRange, ours.PrintAreaRange, ours.PrintTitleColumnsWidth, ours.PrintTitleRowCount));
        AssertSamePrintSetup(excel.PrintSetup, sheet.PrintSetup, is15);
        AssertSameCells(excel, sheet);
        for (int column = 0; column < ExcelCellGrid.MaxColumns; column++)
        {
            Assert.Equal(excel.State.GetColumnWidth(column), sheet.State.GetColumnWidth(column));
        }

        static string[] Definitions(ExcelDocument document) => [.. document.Names.Select(n => n.Name + "=" + n.GetDefinitionText(document))];
    }

    public static TheoryData<string> UnlockedCellsCases()
        => new(File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "unlocked-cells.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    [Theory]
    [MemberData(nameof(UnlockedCellsCases))]
    public void UnlockedCells_AreWhereExcel100Went(string name)
    {
        // Excel 1.00 ran UNLOCKED.NEXT and UNLOCKED.PREV from one cell, through ranges and unions, on a protected sheet
        // with cells unlocked inside and beyond the cells in use, none unlocked, and a hidden column
        // (tests/Data/unlocked-cells.txt), recording the active cell after each. The runner goes where Excel went, and
        // leaves the selection and cells as Excel saved them.
        var fields = File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "unlocked-cells.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).Single(l => l[0] == name);
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        int count = (fields.Length - 2) / 2;
        for (int i = 0; i < count; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(fields[2 + 2 * i], macros));
        }

        macros.Cells[count, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Format Blank Input")));
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < count; i++)
        {
            Assert.Equal($"{fields[2 + 2 * i]} {fields[3 + 2 * i]}", $"{fields[2 + 2 * i]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        var excel = Load("Excel 1.00/Unlocked Cells/" + name);
        Assert.Equal(excel.Windows[0].Selection, runner.Selection);
        Assert.Equal((excel.Windows[0].ActiveRow, excel.Windows[0].ActiveColumn), ((ushort)runner.ActiveCell.Row, (byte)runner.ActiveCell.Column));
        AssertSameCells(excel, sheet);

        // A blank cell unlocked beyond the cells in use takes its row and column in, with the margin after them.
        using var stream = new MemoryStream();
        sheet.Write(stream);
        var saved = ExcelDocument.Read(stream.ToArray());
        Assert.Equal((excel.Cells.RowCount, excel.Cells.ColumnCount), (saved.Cells.RowCount, saved.Cells.ColumnCount));
    }

    public static TheoryData<string> UnionGrowthCases()
        => new(File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "union-growth.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    [Theory]
    [MemberData(nameof(UnionGrowthCases))]
    public void UnionGrowth_IsWhatExcelSaved(string name)
    {
        // Excel 1.00, 1.03, 1.04 and 1.5 ran unions, intersections and ranges of the active sheet's cells in a macro,
        // through SELECT, AREAS, ROWS, COUNT and SUM, and the same in formulas entered on the sheet
        // (tests/Data/union-growth.txt). Each gives what Excel's gave, and the sheet is saved with Excel's table: 1.00 to
        // 1.04 take a union's or intersection's areas into the cells in use, 1.5 does not.
        var fields = File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "union-growth.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).Single(l => l[0] == name);
        var (release, version) = fields[1] switch
        {
            "1.03" => ("1.03", ExcelVersion.Excel103),
            "1.04" => ("1.04", ExcelVersion.Excel104),
            "1.5" => ("1.5", ExcelVersion.Excel150),
            _ => ("1.00", ExcelVersion.Excel100),
        };
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        int count = (fields.Length - 2) / 2;
        for (int i = 0; i < count; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(fields[2 + 2 * i], macros));
        }

        macros.Cells[count, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", version == ExcelVersion.Excel150 ? "Blank 1.5 Input" : "Format Blank Input")));
        var runner = new ExcelMacroRunner(macros, version) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < count; i++)
        {
            Assert.Equal($"{fields[2 + 2 * i]} {fields[3 + 2 * i]}", $"{fields[2 + 2 * i]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        var excel = Load($"Excel {release}/Union Growth/{name}");
        Assert.Equal(excel.Windows[0].Selection, runner.Selection);
        AssertSameCells(excel, sheet);
        using var stream = new MemoryStream();
        sheet.Write(stream);
        var saved = ExcelDocument.Read(stream.ToArray());
        Assert.Equal((excel.Cells.RowCount, excel.Cells.ColumnCount), (saved.Cells.RowCount, saved.Cells.ColumnCount));
    }

    [Theory]
    [InlineData("a", "Test:MA")]
    [InlineData("b", "Test:MB")]
    [InlineData("c", "Test:MC")]
    [InlineData("d", "Test:MD")]
    public void MenuFunctions_GiveWhatExcelGave(string run, string title)
    {
        // Excel 1.5's Driver added, changed and deleted bars, menus and commands with the menu functions, with a sheet
        // and then a chart in front, and recorded what each gave (tests/Data/menu-functions-*.txt): the runner gives the
        // same from its model of the menu bars.
        var lines = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Data", $"menu-functions-{run}.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).ToArray();
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < lines.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(lines[i][0], macros, ExcelVersion.Excel150));
        }

        macros.Cells[lines.Length, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel150)
        {
            MacroError = TestData.Continue,
            ActiveDocument = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Blank 1.5 Input"))),
        };
        runner.Mac.ScreenWidth = 512;
        runner.Mac.ScreenHeight = 305;
        runner.Windows.AddRange([title, "Driver"]);
        bool ran = runner.Run("Go");
        for (int i = 0; i < lines.Length; i++)
        {
            Assert.Equal($"{lines[i][0]} {lines[i][1]}", $"{lines[i][0]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        Assert.True(ran);
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100)]
    [InlineData(ExcelVersion.Excel150)]
    public void PrinterSetup_GivesWhatExcelGave(ExcelVersion version)
    {
        // Excel 1.00's and 1.5's Driver ran PRINTER.SETUP with arguments in and out of range, left out, text and errors
        // (tests/Data/printer-setup.txt): the runner gives what each gave, and ends with the printer Excel chose last, a
        // Macintosh one keeping the TTY port and baud rate chosen before.
        var runner = RunCommandsGivingWhatExcelGave("printer-setup.txt", version);
        Assert.Equal(new ExcelPrinterSetup(ExcelPrinterType.Macintosh, ExcelBaudRate.Baud9600, ExcelPrinterPort.Modem), runner.Printer);
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100)]
    [InlineData(ExcelVersion.Excel150)]
    public void ErrorArguments_GiveWhatExcelGave(ExcelVersion version)
    {
        // Excel 1.00's and 1.5's Driver gave every command the runner carries out, and LINKS, FILES and DIRECTORY, an error
        // where its argument takes none, and DEFINE.NAME a value of #N/A, on Constant Cells (tests/Data/error-arguments.txt):
        // a command gives #VALUE! whatever the error and is not carried out, while LINKS, FILES and DIRECTORY give the
        // error back. The sheet Excel saved ("Error Arguments") kept its cells and gained only the name.
        var runner = RunCommandsGivingWhatExcelGave("error-arguments.txt", version, Load("Excel 1.00/Constant Cells"));
        var saved = Load(version == ExcelVersion.Excel100 ? "Excel 1.00/Error Arguments" : "Excel 1.5/Error Arguments");
        var sheet = runner.ActiveDocument!;
        sheet.SortNames();   // as saving does
        Assert.Equal(saved.Names.Select(n => (n.Name, n.GetDefinitionText(saved))), sheet.Names.Select(n => (n.Name, n.GetDefinitionText(sheet))));
        var original = Load("Excel 1.00/Constant Cells");
        Assert.Equal(original.Cells.NonEmptyCells.Select(c => (c.Address, c.Value)), saved.Cells.NonEmptyCells.Select(c => (c.Address, c.Value)));
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100)]
    [InlineData(ExcelVersion.Excel150)]
    public void PrintArguments_AreWhatExcelGave(ExcelVersion version)
    {
        // Excel 1.00's and 1.5's Driver ran PRINT on Constant Cells with arguments in and out of range, fractions, text,
        // errors, and 1.5's later arguments (tests/Data/print-arguments.txt): the runner gives what each gave, and the
        // sheet gains the print setup Excel saved ("Print Arguments"), Page Setup's defaults.
        var runner = RunCommandsGivingWhatExcelGave("print-arguments.txt", version, Load("Excel 1.00/Constant Cells"));
        var saved = Load(version == ExcelVersion.Excel100 ? "Excel 1.00/Print Arguments" : "Excel 1.5/Print Arguments");
        AssertSamePrintSetup(saved.PrintSetup, runner.ActiveDocument!.PrintSetup, version == ExcelVersion.Excel150);
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100)]
    [InlineData(ExcelVersion.Excel150)]
    public void WordArguments_AreWhatExcelGave(ExcelVersion version)
    {
        // Excel 1.00's and 1.5's Driver gave the commands that take a number as a word fractions, negative fractions and
        // numbers past a word on Constant Cells (tests/Data/word-arguments.txt): each takes the floor, held within a
        // word, so ALIGNMENT(1.5) is 1, VLINE(-0.5) scrolls up a row and MOVE(40000, y) in 1.5 is MOVE(32767, y). The
        // runner gives what each gave and saves the sheet Excel saved ("Word Arguments").
        var disk = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        RunCommandsGivingWhatExcelGave("word-arguments.txt", version, Load("Excel 1.00/Constant Cells"), runner =>
        {
            runner.Mac.ScreenWidth = 512;
            runner.Mac.ScreenHeight = 305;
            runner.Windows.AddRange(["Test:FL", "Driver"]);
            runner.WriteFile = (name, bytes) => { disk[name] = bytes; return true; };
        });
        var excel = Load(version == ExcelVersion.Excel100 ? "Excel 1.00/Word Arguments" : "Excel 1.5/Word Arguments");
        var ours = ExcelDocument.Read(disk["Test:FL1"]);
        AssertSameCells(excel, ours);
        var (theirs, mine) = (excel.Windows[0], ours.Windows[0]);
        Assert.Equal((theirs.Top, theirs.Left, theirs.Bottom, theirs.Right, theirs.TopRow, theirs.LeftColumn, theirs.BottomRow, theirs.RightColumn),
            (mine.Top, mine.Left, mine.Bottom, mine.Right, mine.TopRow, mine.LeftColumn, mine.BottomRow, mine.RightColumn));
    }

    [Theory]
    [InlineData("Titles Macintosh", "=SELECT(!$A:$B)|=SET.PRINT.TITLES()")]
    [InlineData("Titles Tty", "=PRINTER.SETUP(2)|=SELECT(!$A:$B)|=SET.PRINT.TITLES()")]
    [InlineData("Titles Tty Then Width", "=PRINTER.SETUP(2)|=SELECT(!$A:$B)|=SET.PRINT.TITLES()|=SELECT(!$A$1)|=COLUMN.WIDTH(20)")]
    [InlineData("Titles Then Tty", "=SELECT(!$A:$B)|=SET.PRINT.TITLES()|=PRINTER.SETUP(2)")]
    public void TtyPrintTitles_AreCountedInCharacters(string sample, string commands)
    {
        // Excel 1.00 set print titles on Constant Cells with a Macintosh or a TTY printer chosen, and changed a title
        // column's width or the printer after (Tty Print Titles): with a TTY printer the titles' width is in the
        // characters it prints each column in, 11 for 75 pixels and 21 for 145, and choosing the printer afterwards
        // leaves the width the titles were given.
        var lines = commands.Split('|');
        var macros = ExcelDocument.CreateMacroSheet();
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < lines.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(lines[i], macros, addExternalDocuments: true));
        }

        macros.Cells[lines.Length, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var sheet = Load("Excel 1.00/Constant Cells");
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run("Go"));
        var excel = Load($"Excel 1.00/Tty Print Titles/{sample}");
        Assert.Equal((excel.State.PrintTitleColumnsWidth, excel.State.PrintTitleRowCount, excel.State.GetColumnWidth(0)),
            (sheet.State.PrintTitleColumnsWidth, sheet.State.PrintTitleRowCount, sheet.State.GetColumnWidth(0)));
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100)]
    [InlineData(ExcelVersion.Excel150)]
    public void CommandArguments_AreWhatExcelGave(ExcelVersion version)
    {
        // Excel 1.00's and 1.5's Driver gave the commands the runner carries out numbers out of range and text that is not
        // a number, on Constant Cells (tests/Data/command-arguments.txt): the runner gives what each gave, rather than
        // leaving one not carried out, and saves the sheet Excel saved ("Command Arguments").
        var disk = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        RunCommandsGivingWhatExcelGave("command-arguments.txt", version, Load("Excel 1.00/Constant Cells"), runner =>
        {
            runner.Mac.ScreenWidth = 512;
            runner.Mac.ScreenHeight = 305;
            runner.Windows.AddRange(["Test:SW", "Driver"]);
            runner.WriteFile = (name, bytes) => { disk[name] = bytes; return true; };
        });
        var excel = Load(version == ExcelVersion.Excel100 ? "Excel 1.00/Command Arguments" : "Excel 1.5/Command Arguments");
        var ours = ExcelDocument.Read(disk["Test:SW1"]);
        AssertSameCells(excel, ours);
        Assert.Equal(excel.State.IsProtected, ours.State.IsProtected);
        Assert.Equal((excel.State.CalculationMode, excel.State.Iteration, excel.State.MaxIterations, excel.State.MaxChange),
            (ours.State.CalculationMode, ours.State.Iteration, ours.State.MaxIterations, ours.State.MaxChange));
        Assert.Equal(excel.State.FullPrecision, ours.State.FullPrecision);
        Assert.Equal(excel.State.ReferenceStyle, ours.State.ReferenceStyle);
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100)]
    [InlineData(ExcelVersion.Excel150)]
    public void ReferenceArguments_AreWhatExcelGave(ExcelVersion version)
    {
        // Excel 1.00's and 1.5's Driver gave the commands that read a reference text, numbers and cells outside what they
        // work on, and DEFINE.NAME and DELETE.NAME text that is not a name, on Constant Cells unprotected
        // (tests/Data/reference-arguments.txt): SORT's keys, TABLE's inputs, COLUMN.WIDTH's columns and SELECT's cells
        // take R1C1 text, SELECT's active cell counting from the selection's first cell, and text naming no cells gives
        // #REF!. The runner gives what each gave and saves the sheet Excel saved ("Reference Arguments").
        var disk = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        RunCommandsGivingWhatExcelGave("reference-arguments.txt", version, Load("Excel 1.00/Constant Cells"), runner =>
        {
            runner.Mac.ScreenWidth = 512;
            runner.Mac.ScreenHeight = 305;
            runner.Windows.AddRange(["Test:SX", "Driver"]);
            runner.WriteFile = (name, bytes) => { disk[name] = bytes; return true; };
        });
        var excel = Load(version == ExcelVersion.Excel100 ? "Excel 1.00/Reference Arguments" : "Excel 1.5/Reference Arguments");
        var ours = ExcelDocument.Read(disk["Test:SX1"]);
        AssertSameCells(excel, ours);
        Assert.Equal(excel.State.GetColumnWidth(9), ours.State.GetColumnWidth(9));
        Assert.Equal(string.Join(",", excel.Names.Select(n => n.Name).Order()), string.Join(",", ours.Names.Select(n => n.Name).Order()));
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100)]
    [InlineData(ExcelVersion.Excel150)]
    public void RemovedNames_AreNotSaved(ExcelVersion version)
    {
        // Excel 1.00 and 1.5 deleted names in use and not, the built-in ones among them, then cleared a formula using
        // one (tests/Data/name-removal.txt): the saved sheet keeps the built-in names and the names a formula or
        // definition still uses, undefined, and drops the rest ("Name Removal").
        var disk = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        RunCommandsGivingWhatExcelGave("name-removal.txt", version, Load("Excel 1.00/Constant Cells"), runner =>
        {
            runner.Windows.AddRange(["Test:DN", "Driver"]);
            runner.WriteFile = (name, bytes) => { disk[name] = bytes; return true; };
        });
        var excel = Load(version == ExcelVersion.Excel100 ? "Excel 1.00/Name Removal" : "Excel 1.5/Name Removal");
        var ours = ExcelDocument.Read(disk["Test:DN1"]);
        Assert.Equal(excel.Names.Select(n => $"{n.Name}={n.GetDefinitionText(excel)}"), ours.Names.Select(n => $"{n.Name}={n.GetDefinitionText(ours)}"));
        AssertSameCells(excel, ours);
    }

    [Theory]
    [InlineData("2", ExcelVersion.Excel100)]
    [InlineData("2", ExcelVersion.Excel150)]
    [InlineData("3", ExcelVersion.Excel100)]
    [InlineData("3", ExcelVersion.Excel150)]
    public void UndefinedNames_GoWithTheirLastUse(string run, ExcelVersion version)
    {
        // Excel 1.00 and 1.5 opened sheets holding undefined names, Orphan and Orphan2 unused and Haunt used by a formula,
        // and ran tests/Data/name-removal-N.txt: an undefined name goes when its last use goes (Typed, Ghost, Orphan2,
        // Haunt) or DELETE.NAME leaves it unused (Holder), but Orphan, never used, is saved ("Name Removal 2", "3").
        var disk = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        var input = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", $"Name Removal {run} Input")));
        RunCommandsGivingWhatExcelGave($"name-removal-{run}.txt", version, input, runner =>
        {
            runner.Windows.AddRange(["Test:DM", "Driver"]);
            runner.WriteFile = (name, bytes) => { disk[name] = bytes; return true; };
        });
        var excel = Load((version == ExcelVersion.Excel100 ? "Excel 1.00/" : "Excel 1.5/") + $"Name Removal {run}");
        var ours = ExcelDocument.Read(disk["Test:DM1"]);
        Assert.Contains(excel.Names, name => name.Name == "Orphan");
        Assert.Equal(excel.Names.Select(n => $"{n.Name}={n.GetDefinitionText(excel)}"), ours.Names.Select(n => $"{n.Name}={n.GetDefinitionText(ours)}"));
        AssertSameCells(excel, ours);
    }

    [Theory]
    [InlineData("edge-arguments.txt", "Test:SY", "Edge Arguments", ExcelVersion.Excel100)]
    [InlineData("edge-arguments.txt", "Test:SY", "Edge Arguments", ExcelVersion.Excel150)]
    [InlineData("series-and-tables.txt", "Test:SZ", "Series And Tables", ExcelVersion.Excel100)]
    [InlineData("series-and-tables.txt", "Test:SZ", "Series And Tables", ExcelVersion.Excel150)]
    [InlineData("series-defaults.txt", "Test:DS", "Series Defaults", ExcelVersion.Excel100)]
    [InlineData("series-defaults.txt", "Test:DS", "Series Defaults", ExcelVersion.Excel150)]
    [InlineData("other-documents.txt", "Test:DO", "Other Documents", ExcelVersion.Excel100)]
    [InlineData("other-documents.txt", "Test:DO", "Other Documents", ExcelVersion.Excel150)]
    public void EdgeArguments_AreWhatExcelGave(string data, string title, string sample, ExcelVersion version)
    {
        // Excel 1.00 and 1.5 ran SORT and EXTRACT on several ranges, EXTRACT with names on two rows or naming no field
        // (#VALUE!), DATA.SERIES over lines starting with text or a blank (left as they are) and TABLE over one row or
        // column (#VALUE!) and over several ranges (a table in each, in turn, until a single row refuses it), DATA.SERIES
        // with arguments left out (rows, linear or dates by the first cell's format, days, step 1, whatever came before)
        // and PASTE.SPECIAL of values after CUT, and the commands given the macro sheet's own cells (#REF!, but
        // COLUMN.WIDTH takes their columns), on Constant Cells. The runner gives what each gave and saves the sheet Excel
        // saved.
        var disk = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        RunCommandsGivingWhatExcelGave(data, version, Load("Excel 1.00/Constant Cells"), runner =>
        {
            runner.Windows.AddRange([title, "Driver"]);
            runner.WriteFile = (name, bytes) => { disk[name] = bytes; return true; };
        });
        var excel = Load((version == ExcelVersion.Excel100 ? "Excel 1.00/" : "Excel 1.5/") + sample);
        var ours = ExcelDocument.Read(disk[title + "1"]);
        AssertSameCells(excel, ours);
        Assert.Equal(excel.Names.Select(n => $"{n.Name}={n.GetDefinitionText(excel)}"), ours.Names.Select(n => $"{n.Name}={n.GetDefinitionText(ours)}"));
        Assert.Equal(excel.State.GetColumnWidth(0), ours.State.GetColumnWidth(0));
    }

    // Runs a file of commands, each with what Excel 1.00 and 1.5 gave ("-" for a command the release did not run), on the
    // sheet given or a new one, checking the runner gives the same.
    private static ExcelMacroRunner RunCommandsGivingWhatExcelGave(string data, ExcelVersion version, ExcelDocument? sheet = null, Action<ExcelMacroRunner>? setUp = null)
    {
        int column = version == ExcelVersion.Excel100 ? 1 : 2;
        var lines = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Data", data)).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).Where(l => l[column] != "-").ToArray();
        var macros = ExcelDocument.CreateMacroSheet();
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < lines.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(lines[i][0], macros, version, addExternalDocuments: true));
        }

        macros.Cells[lines.Length, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var runner = new ExcelMacroRunner(macros, version) { MacroError = TestData.Continue, ActiveDocument = sheet ?? ExcelDocument.CreateWorksheet() };
        setUp?.Invoke(runner);
        bool ran = runner.Run("Go");
        for (int i = 0; i < lines.Length; i++)
        {
            Assert.Equal($"{lines[i][0]} {lines[i][column]}", $"{lines[i][0]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        Assert.True(ran);
        return runner;
    }

    public static TheoryData<string, string> OtherSheetGrowthCases()
    {
        var data = new TheoryData<string, string>();
        foreach (var fields in File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "other-sheet-growth.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')))
        {
            data.Add(fields[0], fields[1]);
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(OtherSheetGrowthCases))]
    public void OtherSheetGrowth_IsWhatExcelSaved(string name, string release)
    {
        // Excel 1.00 and 1.5 typed formulas with FORMULA on one sheet that refer to another, open behind it
        // (tests/Data/other-sheet-growth.txt): the sheet referred to grows to the cells, as a sheet grows to its own
        // formulas' (spec §6.1), unions' areas included and a volatile formula's not; the sheet typed on stays as it was
        // and lists the other sheet as written in the formula.
        var fields = File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "other-sheet-growth.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).Single(l => l[0] == name && l[1] == release);
        var version = release == "1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        int count = (fields.Length - 3) / 2;
        for (int i = 0; i < count; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(fields[3 + 2 * i], macros, version));
        }

        macros.Cells[count, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        string input = Path.Combine(AppContext.BaseDirectory, "Data", version == ExcelVersion.Excel150 ? "Blank 1.5 Input" : "Format Blank Input");
        var (sheet, typed) = (ExcelDocument.Read(File.ReadAllBytes(input)), ExcelDocument.Read(File.ReadAllBytes(input)));
        var disk = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        var runner = new ExcelMacroRunner(macros, version)
        {
            MacroError = TestData.Continue,
            ActiveDocument = sheet,
            DocumentResolver = file => file.EndsWith(":" + fields[2], StringComparison.Ordinal) ? null : typed,
            WriteFile = (file, bytes) => { disk[file] = bytes; return true; },
        };
        runner.Mac.ScreenWidth = 512;
        runner.Mac.ScreenHeight = 305;
        runner.Windows.AddRange([version == ExcelVersion.Excel150 ? fields[2] : "Test:" + fields[2], "Driver"]);
        bool ran = runner.Run("Go");
        for (int i = 0; i < count; i++)
        {
            Assert.Equal($"{fields[3 + 2 * i]} {fields[4 + 2 * i]}", $"{fields[3 + 2 * i]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        Assert.True(ran);
        foreach (var (document, sample) in (ReadOnlySpan<(ExcelDocument, string)>)[(sheet, name), (typed, name + " Typed")])
        {
            var excel = Load($"Excel {release}/Union Growth/{sample}");
            using var stream = new MemoryStream();
            document.Write(stream);
            var saved = ExcelDocument.Read(stream.ToArray());
            Assert.Equal((sample, excel.Cells.RowCount, excel.Cells.ColumnCount), (sample, saved.Cells.RowCount, saved.Cells.ColumnCount));
            Assert.Equal(excel.ExternalDocuments.Select(d => d.Name), saved.ExternalDocuments.Select(d => d.Name));
        }
    }

    [Theory]
    [InlineData("Macro Sheet Union", 2.0)]
    [InlineData("Macro Sheet Range", 0.0)]
    public void MacroSheetUnion_DoesNotGrowItsOwnSheet(string name, double first)
    {
        // Excel 1.00 ran a macro, RUN(!D1) from the Driver, whose formulas take a union and a range of its own macro
        // sheet's cells, =AREAS(($Z$300,$AA$310)) and =SUM($Z$300:$AA$310), then saved the macro sheet: neither grew it,
        // as a macro's union on a worksheet grows the worksheet (spec §6.1).
        var excel = Load($"Excel 1.00/Union Growth/{name}");
        var macros = ExcelDocument.Read(excel.ToArray());
        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel100) { MacroError = TestData.Continue, ActiveDocument = macros };
        Assert.True(runner.Run("Go"));
        Assert.Equal(first, runner.GetMacroValue(new ExcelCellAddress(0, 3)).Number);
        using var stream = new MemoryStream();
        macros.Write(stream);
        var saved = ExcelDocument.Read(stream.ToArray());
        Assert.Equal((excel.Cells.RowCount, excel.Cells.ColumnCount), (saved.Cells.RowCount, saved.Cells.ColumnCount));
    }

    public static TheoryData<string, string> UncompilableTextCases()
    {
        var data = new TheoryData<string, string>();
        foreach (string line in File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "uncompilable-text.txt")).Where(l => !l.StartsWith('#')))
        {
            string name = line.Split('\t')[0];
            data.Add("1.00", name);
            data.Add("1.5", name);
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(UncompilableTextCases))]
    public void UncompilableText_IsRefusedAsExcelDid(string release, string name)
    {
        // Excel 1.00 and 1.5 ran FORMULA, FORMULA.ARRAY, FORMULA.FILL and DEFINE.NAME on a worksheet with text their
        // compiler refuses: incomplete formulas and macro-sheet functions (tests/Data/uncompilable-text.txt). Each gives
        // #VALUE! and changes nothing.
        bool is15 = release == "1.5";
        var version = is15 ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        var fields = File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "uncompilable-text.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).Single(l => l[0] == name);
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        int count = (fields.Length - 2) / 2;
        for (int i = 0; i < count; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(fields[2 + 2 * i], macros, version));
        }

        macros.Cells[count, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros, version));
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", is15 ? "Blank 1.5 Input" : "Format Blank Input")));
        var runner = new ExcelMacroRunner(macros, version) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < count; i++)
        {
            Assert.Equal($"{fields[2 + 2 * i]} {fields[3 + 2 * i]}", $"{fields[2 + 2 * i]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        var excel = Load(is15 ? $"Excel 1.5/Uncompilable Text/{name} 1.5" : "Excel 1.00/Uncompilable Text/" + name);
        AssertSameCells(excel, sheet);
        Assert.Equal(excel.Names.Select(n => n.Name), sheet.Names.Select(n => n.Name));
    }

    public static TheoryData<string> FilesAndFoldersCases()
        => new(File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "files-folders.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')[0]));

    [Theory]
    [MemberData(nameof(FilesAndFoldersCases))]
    public void FilesAndFolders_AreWhatExcel15Gave(string name)
    {
        // Excel 1.5 ran FILES and DIRECTORY with patterns, folders, numbers, logicals and errors on the harness's MFS
        // disk (tests/Data/files-folders.txt). The File Manager, played here by the test, lists that disk as it was
        // then: Driver, the run's cases in order, and the saves of those before; and knows the disk and the current
        // folder, both Test. Each command gives what Excel's gave.
        var lines = File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "files-folders.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).ToList();
        var fields = lines.Single(l => l[0] == name);
        var run = lines.Select(l => l[0]).Where(c => c[..2] == name[..2]).ToList();
        var disk = new List<MacFolderItem> { new("Driver") };
        disk.AddRange(run.Select(c => new MacFolderItem(c)));
        disk.AddRange(run.TakeWhile(c => c != name).Select(c => new MacFolderItem(c + " saved")));

        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        int count = (fields.Length - 1) / 2;
        for (int i = 0; i < count; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(fields[1 + 2 * i], macros, ExcelVersion.Excel150));
        }

        macros.Cells[count, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros, ExcelVersion.Excel150));
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Blank 1.5 Input")));
        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel150) { MacroError = TestData.Continue, ActiveDocument = sheet };
        runner.Mac.ListFolder = folder => folder is "" or ":" or "Test:" ? disk : null;
        runner.Mac.CurrentFolder = path => path is null or ":" or "Test:" ? "Test" : null;
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < count; i++)
        {
            Assert.Equal($"{fields[1 + 2 * i]} {fields[2 + 2 * i]}", $"{fields[1 + 2 * i]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        if (name == "FE11")
        {
            AssertSameCells(Load("Excel 1.5/Files And Folders/Files Array Formula 1.5"), sheet);
        }
    }

    [Fact]
    public void MacroLoopsAndReferenceText_AreWhatExcel15Gave()
    {
        // Excel 1.5 ran Go (tests/Data/macro-loops.txt) on LW: FOR with steps up, down and by halves, nested, skipped and
        // ended by SET.NAME, WHILE, BREAK, and REFTEXT, TEXTREF, INDIRECT and GET.DEF, each result written into LW's G
        // column. The runner writes the same.
        const string folder = "Excel 1.5/Macro Loops/";
        var macros = Load(folder + "LM saved");
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Macro Loops Input")));
        var excel = Load(folder + "LW saved");
        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel150)
        {
            MacroError = TestData.Continue,
            ActiveDocument = sheet,
            DocumentResolver = name => name == "LM saved" ? macros : null,
        };
        runner.Windows.AddRange(["LW", "LM saved", "Driver", "Worksheet1"]);
        Assert.True(runner.Run("Go"));
        for (int row = 0; row < 45; row++)
        {
            var theirs = excel.Cells.Find(row, 6);
            var ours = sheet.Cells.Find(row, 6);
            Assert.Equal(theirs is { HasValue: true } ? theirs.Value.ToString() : null, ours is { HasValue: true } ? ours.Value.ToString() : null);
        }

        // Go2 stored the errors and the rest in Y20:Y37 with the active cell G50, then activated LM and saved it, which
        // the runner does not do: the run stops before ACTIVATE.
        int activate = Enumerable.Range(0, 40).First(row => macros.Cells.Find(row, 3)?.Formula?.ToText(macros).StartsWith("=ACTIVATE", StringComparison.Ordinal) == true);
        macros.Cells[activate, 3].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        Assert.True(runner.Run("Go2"));
        for (int row = 19; row <= 36; row++)
        {
            Assert.Equal(macros.Cells[row, 24].Value.ToString(), runner.GetMacroValue(new ExcelCellAddress(row, 24)).ToString());
        }
    }

    [Fact]
    public void MacroGetFunctions_AreWhatExcel15Gave()
    {
        // Excel 1.5 stored GET.CELL, GET.DOCUMENT, GET.WINDOW and GET.WORKSPACE of every type in GM's cells
        // (tests/Data/macro-get.txt). Each step runs here on its own, after the SELECT before it, and gives what Excel
        // stored. The ones the runner does not carry out are what only Excel knows: folders, changes, the window's
        // place and the screen.
        const string folder = "Excel 1.5/Macro Get/";
        var excelMacros = Load(folder + "GM saved");
        // GET.DOCUMENT of GM ran before Get filled column AF.
        var macrosThen = Load(folder + "GM saved");
        for (int row = 0; row < 20; row++)
        {
            macrosThen.Cells.Find(row, 31)?.Clear();
        }

        string select = "=SELECT(!$E$1)";
        int matched = 0;
        var unsupported = new List<string>();
        for (int row = 0; row < 300; row++)
        {
            if (excelMacros.Cells.Find(row, 2)?.Formula?.ToText(excelMacros) is not { } text)
            {
                continue;
            }

            if (text.StartsWith("=SELECT(", StringComparison.Ordinal))
            {
                select = text;
                continue;
            }

            if (!text.StartsWith("=SET.VALUE(", StringComparison.Ordinal))
            {
                continue;
            }

            var target = ExcelCellAddress.Parse(text["=SET.VALUE(".Length..text.IndexOf(',')]);
            var macros = ExcelDocument.CreateMacroSheet();
            macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
            var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
            go.SetDefinition("=$C$1", default, macros);
            macros.Names.Add(go);
            macros.Cells["C1"].SetFormula(ExcelFormula.Parse(select, macros, ExcelVersion.Excel150));
            macros.Cells["C2"].SetFormula(ExcelFormula.Parse(text, macros, ExcelVersion.Excel150));
            macros.Cells["C3"].SetFormula(ExcelFormula.Parse("=RETURN()", macros, ExcelVersion.Excel150));
            var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Macro Get Input")));
            new ExcelCalculator(sheet, ExcelVersion.Excel150).Recalculate();   // as Excel did on opening it (its recalc flag)
            var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel150)
            {
                MacroError = TestData.Continue,
                ActiveDocument = sheet,
                DocumentResolver = name => name == "GM saved" ? macrosThen : null,
            };
            runner.Windows.AddRange(["GW", "GM saved", "Driver"]);
            if (!runner.Run("Go"))
            {
                unsupported.Add(text);
                continue;
            }

            string theirs = excelMacros.Cells[target].Value.ToString(), ours = runner.GetMacroValue(target).ToString();
            if (text.Contains("GET.WINDOW(15)", StringComparison.Ordinal))
            {
                // Excel adds up the macro sheet's column widths, all 75 pixels, where the window's sheet has E at 150
                // (Excel bugs): 6 for the 5 columns A to E showing.
                (theirs, ours) = ("6 from the macro sheet's widths", ours == "5" ? "6 from the macro sheet's widths" : ours);
            }

            Assert.True(theirs == ours, $"{text}: Excel {theirs}, the runner {ours}");
            matched++;
        }

        Assert.All(unsupported, text => Assert.Matches(@"GET\.(DOCUMENT\((2|4|5|8|18)[,)]|WINDOW\((7|1[12]|1[5-9])\)|WORKSPACE\(([35-9]|1[0-9])\))", text));
        Assert.Equal(225, matched + unsupported.Count);
    }

    // Excel 1.00 and 1.5 ran Go (tests/Data/macro-errors-*.txt) with error checking on, answering each "Macro error at
    // cell" and "Illegal reference argument at" with Continue; an ALERT names each test before it runs. The runner,
    // answered the same way, reports the same failures after the same tests, and leaves each cell of the macro sheet as
    // Excel saved it, a failed command's #VALUE! or #REF! included.
    [Theory]
    [InlineData("1", "1.00")]
    [InlineData("2", "1.00")]
    [InlineData("2", "1.5")]
    [InlineData("3", "1.00")]
    [InlineData("3", "1.5")]
    [InlineData("4", "1.00")]
    [InlineData("4", "1.5")]
    public void MacroErrors_ReportTheFailuresExcelDid(string run, string release)
    {
        var version = release == "1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        string input = $"Macro Errors {run} Input" + (release == "1.5" ? " 1.5" : string.Empty);
        var macros = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", input)));
        var excel = Load($"Excel {release}/Macro Errors {run}/EM saved");
        string prefix = $"excel {release}: ";
        string expected = File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", $"macro-errors-{run}.txt"))
            .Single(line => line.StartsWith(prefix, StringComparison.Ordinal))[prefix.Length..];
        var reported = new List<string>();
        string test = string.Empty;
        var runner = new ExcelMacroRunner(macros, version)
        {
            ActiveDocument = macros,
            DeleteFile = _ => false,                    // no Test:Nope to delete
            Input = (_, _, _) => null,                  // INPUT answered with Cancel
            Alert = (message, _) =>
            {
                test = message.Split(' ')[0];
                return true;
            },
            MacroError = error =>
            {
                reported.Add(test + (error.Kind == ExcelMacroErrorKind.IllegalReference ? " R" : " F"));
                return true;
            },
        };
        runner.Windows.AddRange(["EM", "Driver", "Worksheet1"]);
        Assert.True(runner.Run("Go"), $"stopped after {test}");
        Assert.Equal(expected, string.Join(", ", reported));
        var differences = new List<string>();
        foreach (var entry in excel.Cells.NonEmptyCells)
        {
            var address = new ExcelCellAddress(entry.Row, entry.Column);
            if (entry.GetCell().Formula is not null && excel.Cells[address].Value.ToString() is var theirs && runner.GetMacroValue(address).ToString() is var ours && theirs != ours)
            {
                differences.Add($"{address}: Excel {theirs}, the runner {ours}");
            }
        }

        Assert.Empty(differences);
    }

    [Theory]
    [InlineData("1.00")]
    [InlineData("1.5")]
    public void FormulaGaps_AreWhatExcelGave(string release)
    {
        // Excel 1.00 and 1.5 ran Go (tests/Data/formula-gaps.txt): GET.FORMULA of array, table and constant cells (1.5
        // gives a date constant as 1/2/1984), INPUT of type 0 answered 5 and abc, and in 1.5 GET.CELL(6), CELL("format")
        // of custom formats and GET.WINDOW with frozen panes. The runner, given the same answers, leaves every cell of
        // the macro sheet as Excel saved it.
        var version = release == "1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        string input = "Formula Gaps Input" + (release == "1.5" ? " 1.5" : string.Empty);
        var macros = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", input)));
        var excel = Load($"Excel {release}/Formula Gaps/EM saved");
        var answers = new Queue<string>(["5", "abc"]);
        var runner = new ExcelMacroRunner(macros, version)
        {
            MacroError = TestData.Continue,
            ActiveDocument = macros,
            Input = (_, _, _) => answers.Dequeue(),
            TimeProvider = new FixedClock(new DateTime(2026, 1, 1)),
        };
        runner.Windows.AddRange(["EM", "Driver", "Worksheet1"]);
        bool ran = runner.Run("Go");
        var differences = new List<string>();
        foreach (var entry in excel.Cells.NonEmptyCells)
        {
            var address = new ExcelCellAddress(entry.Row, entry.Column);
            if (entry.GetCell().Formula is not null && excel.Cells[address].Value.ToString() is var theirs && runner.GetMacroValue(address).ToString() is var ours && theirs != ours)
            {
                differences.Add($"{address}: Excel {theirs}, the runner {ours}");
            }
        }

        Assert.Empty(differences);
        Assert.True(ran);
    }

    [Fact]
    public void MacroOpenItems_AreWhatExcel15Gave()
    {
        // Excel 1.5 ran Go (tests/Data/macro-open-items.txt) on OW: 16 INPUTs answered by the harness and an ALERT
        // answered OK, then FOR loops whose counter SET.NAME changes, then MOVE, SIZE and GET.WINDOW, storing each
        // result in OM's cells. The runner, given the same answers, stores the same.
        const string folder = "Excel 1.5/Macro Open Items/";
        string[] answers = ["12.5", "12", "true", "1/2/84", "=1+2", "=1+2", "abc", "5", "$E$1", "=E1*2", "#N/A", "{1,2}", "12%", " 7 ", "1", "abc", "9"];
        var excel = Load(folder + "OM saved");
        ExcelMacroRunner Runner(ExcelDocument macros)
        {
            var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Macro Open Items Input")));
            var queue = new Queue<string>(answers);
            var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel150)
            {
                MacroError = TestData.Continue,
                ActiveDocument = sheet,
                DocumentResolver = name => name == "OM saved" ? macros : null,
                Input = (_, _, _) => queue.Dequeue(),
                Alert = (_, _) => true,
            };
            runner.Windows.AddRange(["OW", "OM saved", "Driver", "Worksheet1"]);
            return runner;
        }

        int Row(ExcelDocument macros, string start)
            => Enumerable.Range(0, 100).First(row => macros.Cells.Find(row, 2)?.Formula?.ToText(macros).StartsWith(start, StringComparison.Ordinal) == true);

        void Same(ExcelMacroRunner runner, string cell)
        {
            var address = ExcelCellAddress.Parse(cell);
            Assert.Equal(excel.Cells[address].Value.ToString(), runner.GetMacroValue(address).ToString());
        }

        // INPUT and ALERT, the macro cut before the first FOR.
        var macros = Load(folder + "OM saved");
        macros.Cells[Row(macros, "=FOR(\"r\""), 2].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var runner = Runner(macros);
        Assert.True(runner.Run("Go"));
        for (int row = 1; row <= 17; row++)
        {
            Same(runner, "Y" + row);
        }

        // The loops, from the first FOR to MOVE. Excel refuses r and r2 as names to set, reading them as references, so
        // their FOR starts no loop, the body runs once and the names stay #N/A; s counts 1 to 3, and t, set to 2 each
        // time, runs until its BREAK.
        macros = Load(folder + "OM saved");
        macros.Cells[Row(macros, "=MOVE("), 2].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        foreach (string counter in new[] { "Z1", "Z4", "Z7", "Z10" })
        {
            macros.Cells[counter].SetNumber(0);                            // as built, before Excel's run counted
        }

        runner = Runner(macros);
        Assert.True(runner.Run(new ExcelCellAddress(Row(macros, "=FOR(\"r\""), 2)));
        foreach (string cell in new[] { "Z1", "Z2", "Z3", "Z4", "Z5", "Z6", "Z7", "Z8", "Z9", "Z10", "Z11" })
        {
            Same(runner, cell);
        }

        // GET.WINDOW after MOVE(30,60) and SIZE(300,200), type by type; the types only Excel knows are not carried out.
        var unsupported = new List<int>();
        for (int type = 1; type <= 19; type++)
        {
            macros = Load(folder + "OM saved");
            int move = Row(macros, "=MOVE(");
            macros.Cells[move + 2, 2].SetFormula(ExcelFormula.Parse($"=SET.VALUE(AA{type},GET.WINDOW({type}))", macros, ExcelVersion.Excel150));
            macros.Cells[move + 3, 2].SetFormula(ExcelFormula.Parse("=RETURN()", macros, ExcelVersion.Excel150));
            runner = Runner(macros);
            if (!runner.Run(new ExcelCellAddress(move, 2)))
            {
                unsupported.Add(type);
                continue;
            }

            Same(runner, "AA" + type);
        }

        Assert.Empty(unsupported);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    [InlineData(5)]
    [InlineData(6)]
    [InlineData(7)]
    [InlineData(8)]
    [InlineData(9)]
    [InlineData(10)]
    [InlineData(11)]
    [InlineData(12)]
    public void DialogBox_IsWhatExcel15Gave(int run)
    {
        // Excel 1.5 ran Go (tests/Data/dialog-box-<run>.txt) on DW, each DIALOG.BOX answered by the harness: Return, or
        // the text typed and the items clicked the list names. Go stores what DIALOG.BOX gave in Y, and DIALOG.BOX writes
        // its items into K. The runner, answered the same way, gives and writes the same.
        string number = run == 1 ? "" : run.ToString(System.Globalization.CultureInfo.InvariantCulture);
        ExcelDocument Input(string name) => ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Dialog Box", $"{name}{number} Input")));
        var macros = Input("DM");
        var excel = Load($"Excel 1.5/Dialog Box/DM{number} saved");
        var typed = new Queue<string>(["abc", "7"]);
        var asked = new List<string>();
        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel150)
        {
            MacroError = TestData.Continue,
            ActiveDocument = Input("DW"),
            DocumentResolver = name => name == "DM saved" ? macros : null,
            DialogBox = dialog =>
            {
                asked.Add(dialog.Title);
                ExcelDialogItem Item(string text) => dialog.Items.First(item => item.Text == text);
                int? Return() => dialog.Items.First(item => item.Type is ExcelDialogItemType.DefaultOkButton or ExcelDialogItemType.DefaultCancelButton).Position;
                switch ((run, dialog.Title))
                {
                    case (1, "Dlg One") or (2, "E9"):
                        dialog.Focus!.EditText = run == 1 ? "typed" : "foc";
                        return Return();
                    case (1, "Dlg Four"):
                        Item("Tick").IsChecked = true;
                        Item("Pick").Selected = 2;                     // Qq, its second option button
                        return Return();
                    case (1, "Dlg Two"):
                        return Item("Stop").Position;
                    case (2, "E11"):
                        return Item("Fine").Position;
                    case (4, "Vb"):
                        dialog.Focus!.EditText = typed.Dequeue();     // abc, which Excel refuses, and then 7
                        return Return();
                    default:
                        return Return();
                }
            },
        };
        runner.Windows.AddRange(["DW", "DM saved", "Driver"]);
        runner.WriteFile = (_, _) => true;
        bool ran = runner.Run("Go");

        for (int row = 0; row < 545; row++)
        {
            foreach (int column in new[] { 10, 18, 24 })
            {
                var address = new ExcelCellAddress(row, column);
                var theirs = excel.Cells.Find(row, column)?.Value ?? ExcelValue.Empty;
                var ours = runner.GetMacroValue(address);
                Assert.True(theirs.Kind == ours.Kind && theirs.ToString() == ours.ToString(), $"{address}: Excel {theirs.Kind} {theirs}, the runner {ours.Kind} {ours}");
            }
        }

        string[] titles = run switch
        {
            1 => ["Dlg One", "Dlg Four", "Dlg Two"],
            2 => ["Lists", "E9", "E10", "E11"],
            3 => ["La", "Lb", "Lc", "Ld"],
            4 => ["Vb", "Vb"],                                  // Va's table ends in a blank row, so #VALUE!
            5 => ["Ca", "Cb", "Cc", "Cd"],
            6 => ["Sa", "Sb", "Sc", "Sd"],
            7 => ["Va", "Vc", "Ve"],
            8 => ["L64", "G63", "U64", "B63", "Fl", "Big"],          // 64 items at most, groups' frames among them
            9 => ["Ints"],
            10 => ["Nk", "Ns"],
            11 => ["Fmt"],
            _ => [],                                            // =1/0, which brought up no alert with alerts on
        };
        Assert.Equal(titles, asked);
        Assert.True(ran);
    }

    [Theory]
    [InlineData("TTY Basic", "1.00")]
    [InlineData("TTY Layout", "1.00")]
    [InlineData("TTY Setup", "1.00")]
    [InlineData("TTY Edges", "1.00")]
    [InlineData("TTY Formulas", "1.00")]
    [InlineData("TTY Run Back", "1.00")]
    [InlineData("TTY Layout", "1.03")]
    [InlineData("TTY Setup", "1.03")]
    [InlineData("TTY Layout", "1.5")]
    [InlineData("TTY Setup", "1.5")]
    [InlineData("TTY Edges", "1.5")]
    [InlineData("TTY Formulas", "1.5")]
    [InlineData("TTY Run Back", "1.5")]
    public void TtyPrinter_SendsWhatExcelSent(string name, string release)
    {
        // Each release printed each sheet to a TTY printer, PRINTER.SETUP(2,1,6) and PRINT(1,,,1,1), in MAME with CTS
        // raised on the printer port once Excel opened it (excel-test run --tty); tests/Data/TTY holds every byte it sent
        // out of the port. Basic and Layout have no print record (Excel's own settings: left margin 10, width 80, top
        // margin 4, length 57): alignments, values fitted into a column less a character, #s, a Fill, accented letters,
        // text running both ways and two bands of two pages. Setup has PAGE.SETUP's TTY settings, print titles and a
        // printer message that changes the line ending; Edges runs Fills and text across bands and a hidden column,
        // with no footer and no top margin; Formulas shows formulas in R1C1 style; Run Back has text from a later band
        // running back. 1.03 prints as 1.00, &f without the volume; 1.5 keeps text from running left within a page or
        // in from an earlier one. The printer sends the same.
        var (sample, title, version) = release switch
        {
            "1.00" => ("Excel 1.00/TTY Printing/" + name, "Test:" + name, ExcelVersion.Excel100),
            "1.03" => ($"Excel 1.03/{name} 1.03", name, ExcelVersion.Excel103),
            _ => ($"Excel 1.5/{name} 1.5", name, ExcelVersion.Excel150),
        };

        byte[] expected = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "TTY", name + (release == "1.00" ? "" : " " + release) + ".tty"));
        Assert.Equal(expected, ExcelTtyPrinter.Print(Load(sample), new ExcelPrintPreviewOptions { Title = title, Version = version }));
    }

    [Theory]
    [InlineData(true, "Page Setup Gridlines On", "VRAI")]
    [InlineData(false, "Page Setup Gridlines Off", "FAUX")]
    public void PageSetup_InTheFrench101StoresTheGridlinesInFrench(bool gridlines, string sample, string message)
    {
        // The French Excel 1.01 ran =PAGE.SETUP("","",0.75,0.75,1,1,FALSE,gridlines) on a blank sheet: the printer message
        // it stores for the gridlines is the logical value as French text. The runner, given the French language, does
        // the same.
        var excel = Load($"Excel 1.01/{sample}").PrintSetup!;
        Assert.Equal(message, excel.PrinterMessage);

        var macros = ExcelDocument.CreateMacroSheet(ExcelLanguage.French);
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        macros.Cells[0, 0].SetFormula(ExcelFormula.Parse($"=PAGE.SETUP(\"\",\"\",0.75,0.75,1,1,FALSE,{(gridlines ? "TRUE" : "FALSE")})", macros, ExcelVersion.Excel101, language: ExcelLanguage.English));
        macros.Cells[1, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros, ExcelVersion.Excel101, language: ExcelLanguage.English));
        var sheet = ExcelDocument.CreateWorksheet(ExcelLanguage.French);
        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel101, ExcelLanguage.French) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run("Go"));

        var setup = sheet.PrintSetup!;
        Assert.Equal((excel.Header, excel.Footer, excel.PrinterMessage, excel.PrintHeadings, excel.PrintGridlines, excel.LeftMargin, excel.RightMargin, excel.TopMargin, excel.BottomMargin),
            (setup.Header, setup.Footer, setup.PrinterMessage, setup.PrintHeadings, setup.PrintGridlines, setup.LeftMargin, setup.RightMargin, setup.TopMargin, setup.BottomMargin));
    }

    [Fact]
    public void PageSetup_WithATtyPrinterSetsTheTtySettings()
    {
        // Excel 1.00 ran tests/Data/TTY/TTY Setup.commands on TTY Setup Input: with a TTY printer chosen, PAGE.SETUP's
        // third to sixth arguments are the TTY left margin, print width, top margin and print length, and its eighth the
        // printer message, leaving the margins in inches and the gridlines as they were. The runner sets the same and
        // hands its host a TTY job that sends what Excel sent.
        string folder = Path.Combine(AppContext.BaseDirectory, "Data", "TTY");
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        string[] commands = File.ReadAllLines(Path.Combine(folder, "TTY Setup.commands"));
        for (int i = 0; i < commands.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(commands[i], macros));
        }

        macros.Cells[commands.Length, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(folder, "TTY Setup Input")));
        var jobs = new List<ExcelPrintJob>();
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet, Print = jobs.Add };
        runner.Windows.Add("Test:TTY Setup");
        Assert.True(runner.Run("Go"));

        var excel = Load("Excel 1.00/TTY Printing/TTY Setup").PrintSetup!;
        var setup = sheet.PrintSetup!;
        Assert.Equal((excel.Header, excel.Footer, excel.PrinterMessage, excel.PrintHeadings, excel.PrintGridlines),
            (setup.Header, setup.Footer, setup.PrinterMessage, setup.PrintHeadings, setup.PrintGridlines));
        Assert.Equal((excel.TtyLeftMargin, excel.TtyPrintWidth, excel.TtyTopMargin, excel.TtyPrintLength, excel.LeftMargin, excel.BottomMargin),
            (setup.TtyLeftMargin, setup.TtyPrintWidth, setup.TtyTopMargin, setup.TtyPrintLength, setup.LeftMargin, setup.BottomMargin));
        var job = Assert.Single(jobs);
        Assert.Equal(ExcelPrinterType.Tty, job.Printer);
        Assert.Throws<InvalidOperationException>(() => job.GetPicture(job.Pages[0]));
        Assert.Equal(File.ReadAllBytes(Path.Combine(folder, "TTY Setup.tty")), job.GetTtyOutput());
    }

    [Fact]
    public void PrintMacro_HandsTheHostExcelsPages()
    {
        // Excel 1.5 ran Go (tests/Data/print-macro.txt) on PW, three pages: PRINT previewed every page, then pages 2 to
        // 3, then pages 5 to 9, which brought up nothing, each giving TRUE. The pictures of pages 1 to 3 are Excel's,
        // cut out of the Mac's memory as each preview came up. The runner hands its host the same pages, byte for byte.
        ExcelDocument Input(string name) => ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Print Macro", name + " Input")));
        var macros = Input("PM");
        var excel = Load("Excel 1.5/Print Macro/PM saved");
        var jobs = new List<(ExcelPrintJob Job, byte[][] Pictures)>();
        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel150)
        {
            MacroError = TestData.Continue,
            ActiveDocument = Input("PW"),
            DocumentResolver = name => name == "PM saved" ? macros : null,
            WriteFile = (_, _) => true,
            Print = job => jobs.Add((job, [.. job.Pages.Select(job.GetPicture)])),
        };
        runner.Windows.AddRange(["PW", "PM saved", "Driver"]);
        Assert.True(runner.Run("Go"));

        foreach (string cell in new[] { "Y1", "Y2", "Y3" })
        {
            Assert.Equal(excel.Cells[cell].Value.ToString(), runner.GetMacroValue(ExcelCellAddress.Parse(cell)).ToString());
        }

        Assert.Equal([[1, 2, 3], [2, 3]], jobs.Select(job => job.Job.Pages.Select(page => page.Number).ToArray()));
        foreach (var (job, pictures) in jobs)
        {
            Assert.True(job.Preview);
            Assert.Equal((1, false, "PW"), (job.Copies, job.ManualFeed, job.Title));
            for (int i = 0; i < pictures.Length; i++)
            {
                var expected = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Pictures", $"Print Macro {job.Pages[i].Number} 1.5.pict"));
                Assert.Equal(expected, pictures[i]);
            }
        }
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public void SplitWindows_GiveEachPanesValues(int sheet)
    {
        // Excel 1.5 split PW1 across and down, PW2 across and PW3 down, then stored GET.WINDOW 13 to 16 in array
        // formulas, one value for each pane, and 17 to 19 (tests/Data/split-windows.txt). The runner, given the window
        // as Excel saved it, works out each pane's value the same.
        const string folder = "Excel 1.5/Split Windows/";
        var excel = Load(folder + "PM saved");
        var sheetDocument = Load(folder + $"PW{sheet} saved");
        int first = 3 + 11 * (sheet - 1);
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$C$1", default, macros);
        macros.Names.Add(go);
        var cells = new List<(ExcelCellAddress Ours, ExcelCellAddress Theirs)>();
        int row = 0;
        for (int type = 13; type <= 19; type++)
        {
            for (int pane = 1; pane <= (type <= 16 ? 4 : 1); pane++)
            {
                var theirs = new ExcelCellAddress(first + type - 13, pane);
                if (excel.Cells.Find(theirs)?.Value is not { Kind: not ExcelValueKind.Error })
                {
                    continue;                                              // past the panes: #N/A
                }

                string formula = type <= 16 ? $"=INDEX(GET.WINDOW({type}),{pane})" : $"=GET.WINDOW({type})";
                macros.SetArrayFormula(new ExcelRange(new ExcelCellAddress(row, 2), new ExcelCellAddress(row, 2)), formula, ExcelVersion.Excel150);
                cells.Add((new ExcelCellAddress(row, 2), theirs));
                row++;
            }
        }

        macros.Cells[row, 2].SetFormula(ExcelFormula.Parse("=RETURN()", macros, ExcelVersion.Excel150));
        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel150) { MacroError = TestData.Continue, ActiveDocument = sheetDocument };
        runner.Windows.Add($"PW{sheet}");
        Assert.True(runner.Run("Go"));
        Assert.All(cells, cell => Assert.Equal(excel.Cells[cell.Theirs].Value.ToString(), runner.GetMacroValue(cell.Ours).ToString()));
    }

    [Theory]
    [InlineData("Excel 1.00/Grow Hidden")]
    [InlineData("Excel 1.00/Grow Row")]
    [InlineData("Excel 1.00/Grow Isref")]
    [InlineData("Excel 1.00/Grow Areas")]
    [InlineData("Excel 1.00/Grow Columns")]
    [InlineData("Excel 1.00/Grow Volatile")]
    [InlineData("Excel 1.00/Grow Index")]
    [InlineData("Excel 1.00/Grow Mixed")]
    [InlineData("Excel 1.5/Grow Cell 1.5")]
    [InlineData("Excel 1.5/Grow Hidden 1.5")]
    [InlineData("Excel 1.5/Grow Row 1.5")]
    [InlineData("Excel 1.5/Grow Isref 1.5")]
    [InlineData("Excel 1.5/Grow Areas 1.5")]
    [InlineData("Excel 1.5/Grow Plain 1.5")]
    public void TableSize_CoversTheReferencesExcelCounts(string sample)
    {
        // Each sheet's one formula, in B4, refers to D20, and the library wrote its table grown to cover it. Excel kept
        // the table for =D20 (in a hidden column too), ROW(D20) and ISREF(D20), and shrank it back for a volatile
        // formula: AREAS, COLUMNS, INDEX, CELL, or NOW or ROWS beside D20 (spec §6.1). The library, saving the sheet with
        // its formula entered again, gives the same size.
        var document = Load(sample);
        int rows = document.Cells.RowCount, columns = document.Cells.ColumnCount;
        document.Cells["B4"].SetFormula(document.Cells["B4"].Formula!);
        var saved = ExcelDocument.Read(document.ToArray());
        Assert.Equal((rows, columns), (saved.Cells.RowCount, saved.Cells.ColumnCount));
    }

    [Fact]
    public void MacroInformation_IsWhatExcelGave()
    {
        // Excel 1.00 ran Info (tests/Data/macro-info.txt) on IW with Driver, IM, Zed, Alpha and Worksheet1 open:
        // DOCUMENTS in name order, WINDOWS front to back, LINKS of IW and of documents with none, and SET.NAME with a
        // value, a range, text, a reference to IW, a deleted name and one set inside a function macro, each written
        // into IW's G and H columns. The runner, told the windows, writes the same.
        const string folder = "Excel 1.00/Macro Info/";
        var macros = Load(folder + "IM saved");
        var documents = new Dictionary<string, ExcelDocument>(StringComparer.OrdinalIgnoreCase)
        {
            ["Test:IM saved"] = macros,
            ["Test:Zed saved"] = Load(folder + "Zed saved"),
            ["Test:Alpha saved"] = Load(folder + "Alpha saved"),
        };
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Macro Info Input")));
        var excel = Load(folder + "IW saved");
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet, DocumentResolver = documents.GetValueOrDefault };
        runner.Windows.AddRange(["Test:IW", "Test:Alpha saved", "Test:Zed saved", "Test:IM saved", "Driver", "Worksheet1"]);
        Assert.True(runner.Run("Info"));

        for (int row = 0; row < 40; row++)
        {
            for (int column = 4; column <= 8; column++)
            {
                var theirs = excel.Cells.Find(row, column);
                var ours = sheet.Cells.Find(row, column);
                Assert.Equal(theirs is { HasValue: true } ? theirs.Value.ToString() : null, ours is { HasValue: true } ? ours.Value.ToString() : null);
            }
        }
    }

    [Fact]
    public void Tables_AreWorkedOutAsExcelDid()
    {
        // Four tables the TABLE command made in Excel 1.00 (tests/Data/tables-1.00.txt): a column input, a row input,
        // both, and an input cell holding a formula. Text in an input gives #VALUE! where the formula uses it, a blank
        // 0, TRUE 1, and a constant where the formula belongs fills its column.
        var document = Load("Tables");
        var calculator = new ExcelCalculator(document);
        int tables = 0;
        foreach (var entry in document.Cells.NonEmptyCells)
        {
            if (entry.GetCell().Formula is not { IsTable: true } formula)
            {
                continue;
            }

            Assert.True(calculator.TryEvaluate(new ExcelCellAddress(entry.Row, entry.Column), out var value));
            Assert.Equal(formula.Result, value);
            tables++;
        }

        Assert.Equal(36 + 12 + 9 + 2, tables);
        Assert.Equal("txt", document.Cells["G13"].Formula!.Result.Text);
        Assert.Equal(ExcelError.Value, document.Cells["E13"].Formula!.Result.Error);
    }

    [Fact]
    public void TextTwoExponents_ExcelRefusesTwoExponentsInTheFirstSection()
    {
        // TEXT(1234.5678,"0E+00 0:0E+00 0") gave #VALUE!; with the two exponents in a later section TEXT crashes Excel
        // 1.00 instead (docs/ExcelBugs.md). The library refuses the format, as FORMAT.NUMBER does.
        var document = Load("TEXT Two Exponents");
        Assert.Equal("0E+00 0:0E+00 0", document.Cells[0, 0].TextValue);
        Assert.Equal(ExcelError.Value, document.Cells[0, 2].Value.Error);
        Assert.Throws<FormatException>(() => ExcelNumberFormat.Parse("0E+00 0:0E+00 0"));
    }

    public static TheoryData<string> TextFormatSheets()
    {
        var data = new TheoryData<string>();
        for (int i = 1; i <= 23; i++)
        {
            data.Add($"TEXT Formats {i:00}");
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(TextFormatSheets))]
    public void TextFormats_LibraryShowsEachValueAsExcelsTextDid(string sample)
    {
        // Random formats in column A, a value in B and =TEXT(B,A) in C, recalculated by Excel 1.00; the formats were
        // not the ones the display engine was written from. The library agrees on every one except formats whose
        // exponent count Excel's compiler misplaced (spec §7), where Excel shows a count left over from memory.
        string[] misplacedCount = ["-0,0+0E+0#.##", "0,0\"N\"0E-000", "0,00.00E+00+", "0,0:.##0.00.00E+00", "0E+0#.#;)0,00E+0#.#0%;)#.##0.000,00%"];
        var document = Load(sample);
        int compared = 0;
        for (int row = 0; row < 40 && document.Cells.Find(row, 0) is { Type: ExcelCellType.Text } formatCell; row++)
        {
            string text = formatCell.TextValue;
            if (document.Cells[row, 2].Value is not { Kind: ExcelValueKind.Text } excel || misplacedCount.Contains(text))
            {
                continue;
            }

            ExcelNumberFormat format;
            try
            {
                format = ExcelNumberFormat.Parse(text);
            }
            catch (FormatException)
            {
                continue;
            }

            Assert.Equal(excel.Text, format.Format(document.Cells[row, 1].NumberValue));
            compared++;
        }

        Assert.True(compared > 20);
    }

    public static TheoryData<string, string, string> NameCharacters()
    {
        var data = new TheoryData<string, string, string>();
        foreach (string line in File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "name-characters-1.00.txt")).Where(l => !l.StartsWith('#')))
        {
            var fields = line.Split('\t');
            data.Add(fields[0], fields[1], fields[2]);
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(NameCharacters))]
    public void NameCharacters_MatchExcelsComparison(string code, string character, string excel)
    {
        // Excel 1.00 took each Mac OS Roman character in a name as the letters it equals, or refused it
        // (tests/Data/name-characters-1.00.txt, spec §11). The library's comparison treats the accepted ones alike.
        Assert.Equal(code, MacRoman.GetBytes(character, ExcelDocument.TextVariant)[0].ToString("X2"));
        if (excel != "refused")
        {
            var document = ExcelDocument.CreateWorksheet();
            document.Names.Add(new ExcelDefinedName("a" + excel + "x"));
            Assert.Same(document.Names[^1], document.FindName("a" + character + "x"));
        }
    }

    // The label spaces of the samples saved from windows too small for 10 intervals (Display.md).
    private static readonly Dictionary<string, int> s_scaleLabelSpaces = new()
    {
        // Under System 3.2, which has no New York, Excel 1.03 and 1.5 draw the New York 18 labels in Geneva 18 and fit
        // 4 to 7 of them where 1.00 fits 8 to 10.
        ["Font Codes H4 1.03"] = 7, ["Font Codes H4 1.5"] = 7,
        // Tick labels in Geneva 24, Monaco 24 and Geneva 18 (Geneva 18 fits one fewer under System 3.2).
        ["Draw Labels Font Geneva 24"] = 5, ["Draw Labels Font Monaco 24"] = 5, ["Draw Labels Font Geneva 18"] = 7,
        ["Draw Labels Font Geneva 18 1.5"] = 6,
        // The five smallest Geneva 9 windows captured on screen (SIZE heights 161 to 205; the library's own count agrees).
        ["Draw Geneva 9 Window 01"] = 6, ["Draw Geneva 9 Window 02"] = 6, ["Draw Geneva 9 Window 03"] = 7,
        ["Draw Geneva 9 Window 04"] = 8, ["Draw Geneva 9 Window 05"] = 9,
        // Small windows of nine or ten series (the library's own count agrees).
        ["Draw Colour Lines No Markers 1.5"] = 8, ["Draw Colour Markers 1.5"] = 8, ["Draw Markers Ten 1.5"] = 8,
        ["Draw Colour Lines No Markers 1.5 Depth 4"] = 8, ["Draw Colour Lines No Markers 1.5 Depth 2"] = 8,
        ["Draw Colour Lines No Markers 1.5 Depth 1"] = 8, ["Draw Lines No Markers 1.5"] = 8,
        ["Scale Window 70"] = 1,
        ["Scale Window 130"] = 2,
        ["Scale Window 160"] = 4,
        ["Scale Window 200"] = 6,
        ["Scale Window 250"] = 9,
        ["Scale Bar Window 120"] = 4,
        ["Scale Bar Window 200"] = 7,
        ["Scale Bar Window 180"] = 6,
        ["Scale Window Geneva 9"] = 6,
        ["Scale Window New York 9"] = 5,
        ["Labels Small Window"] = 7,
        ["Layout Legend Corner Categories"] = 6,
        ["Draw Zero Stacked Area"] = 8,
        ["Font Codes H3"] = 7,
        // MOVE and SIZE: charts sized 40 pixels high, whose plot area Excel stops at a quarter of the chart area, and
        // 82 high (`Move And Size`).
        ["Chart Size Zero"] = 1, ["Chart Size Small"] = 1, ["Chart Size Fractions"] = 1, ["Chart Size Zero Height"] = 1,
        ["Chart Size Height Only"] = 3, ["Chart Size Short"] = 3,
        // The chart sweep's SIZE calls leave Chart 09 40 pixels high, with room for one interval (`Chart Sweep`);
        // keyed by sample, as the Gallery probes' charts of the same name have room for 10.
        ["Excel 1.00/Chart Sweep/Chart 09 saved"] = 1, ["Excel 1.5/Chart Sweep/Chart 09 saved"] = 1,
    };

    public static TheoryData<string> AxisCharts() => new(AllSamples()
        .Where(path => File.ReadAllBytes(SampleFile(path))[0] == 0x01 && ChartDocument.Load(SampleFile(path)).MainChart.Type != ChartType.Pie));

    [Theory]
    [MemberData(nameof(AxisCharts))]
    public void Scale_AutomaticValuesAreExcels(string path)
    {
        // Every chart Excel saved holds in its scale records the automatic values Excel worked out when it last drew
        // it (37.0a), and the library works out the same doubles from the series: Excel's own samples from 1.00,
        // 1.03 and 1.5, and the "Scale" samples, library charts with chosen data, fixed fields and window sizes that
        // Excel 1.00 drew and saved. Most had room for 10 intervals; s_scaleLabelSpaces lists the others.
        // With an overlay, Excel first works out whether it shares each axis (37.34) and both charts then plot on the
        // range of their data together (37.2f).
        var document = ChartDocument.Load(SampleFile(path));
        // A later release's save of a 1.00 sample has the same room as the 1.00 chart it was, or under System 3.2 as
        // 1.03's save of it.
        // The table's keys separate folders with '/', where Windows gives the path with backslashes.
        string file = Path.GetFileName(path);
        var origin = SampleOrigin(path);
        int labelSpaces = s_scaleLabelSpaces.TryGetValue(path.Replace('\\', '/'), out int spaces) || s_scaleLabelSpaces.TryGetValue(file, out spaces) ? spaces
            : origin.UnderSystem32 && s_scaleLabelSpaces.TryGetValue(origin.Original + " 1.03", out spaces) ? spaces
            : s_scaleLabelSpaces.GetValueOrDefault(origin.Original, 10);
        var saved = Scales(document);
        document.UpdateAutomaticScales(labelSpaces);
        Assert.Equal(saved, Scales(document));

        static List<object> Scales(ChartDocument document)
        {
            var fields = new List<object>();
            foreach (var chart in document.Charts)
            {
                foreach (var scale in chart.XScale is null ? [chart.ValueScale] : new[] { chart.ValueScale, chart.XScale })
                {
                    fields.AddRange([scale.Minimum, scale.Maximum, scale.MajorUnit, scale.MinorUnit, scale.CrossesAt, scale.IsLogarithmic, scale.ValuesInReverseOrder]);
                }

                fields.AddRange([chart.SharesValueAxisScale, chart.SharesXAxisScale, chart.CategoriesInReverseOrder, chart.ValueAxisCrossesBetweenCategories]);
            }

            return fields;
        }
    }

    // Charts Excel last drew in a window: not those saved after COPY.CHART(2), whose scales the layout after the copy
    // decides (CopyChartAsPrinted_WritesBackWhatExcelSaves).
    public static TheoryData<string> AxisChartsOnScreen() => new(AllSamples()
        .Where(path => File.ReadAllBytes(SampleFile(path))[0] == 0x01 && !IsCopiedAsPrinted(path) && ChartDocument.Load(SampleFile(path)).MainChart.Type != ChartType.Pie));

    private static bool IsCopiedAsPrinted(string path)
        => Path.GetFileName(path).StartsWith("Copy Printed", StringComparison.Ordinal) || Path.GetFileName(path) == "Copy Chart As Printed";

    [Theory]
    [MemberData(nameof(AxisChartsOnScreen))]
    public void Scale_LabelSpacesAreExcels(string path)
    {
        // Needs Excel's fonts (MACEXCEL_SYSTEM). The number of tick labels that fit, worked back from the layout Excel
        // saved and the axes' fonts (37.0a, 37.09, 37.0e), gives Excel's scales for every chart sample Excel last drew
        // in its window, the windows too small for 10 intervals and the Geneva 9 and New York 9 labels among them.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        // The later releases' saves of the 1.00 samples ("… 1.01" to "… 1.5") were drawn under System 3.2, with its
        // fonts: 1.03's from its own disk, the others' from Excel 1.04's.
        var origin = SampleOrigin(path);
        var version = origin.Version;
        if (origin.UnderSystem32)
        {
            if ((SampleRelease(path) == "1.03" ? System103Fonts : System15Fonts).Value is not { } system32)
            {
                return;
            }

            fonts = system32;
        }

        var document = ChartDocument.Load(SampleFile(path));
        var saved = document.Charts.SelectMany(c => c.XScale is null ? [c.ValueScale] : new[] { c.ValueScale, c.XScale })
            .Select(s => (s.Minimum, s.Maximum, s.MajorUnit, s.MinorUnit, s.CrossesAt)).ToList();
        document.UpdateAutomaticScales(fonts, version);
        Assert.Equal(saved, document.Charts.SelectMany(c => c.XScale is null ? [c.ValueScale] : new[] { c.ValueScale, c.XScale })
            .Select(s => (s.Minimum, s.Maximum, s.MajorUnit, s.MinorUnit, s.CrossesAt)));
    }

    [Theory]
    [InlineData("Scale Window 130", 2)]
    [InlineData("Scale Window 200", 6)]
    [InlineData("Scale Window Geneva 9", 6)]
    [InlineData("Scale Window New York 9", 5)]
    [InlineData("Scale Bar Window 120", 4)]
    [InlineData("Scale Bar Window 180", 6)]
    [InlineData("Library Line", 11)]
    [InlineData("Draw Zero Stacked Area", 8)]
    [InlineData("Font Codes H3", 7)]
    public void Scale_LabelSpaces(string name, int expected)
    {
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var document = ChartDocument.Load(SamplePath(name));
        Assert.Equal(expected, document.GetLabelSpaces(document.MainChart, fonts));
    }

    public static TheoryData<string> PlainCharts() => new(AllSamples().Where(path => File.ReadAllBytes(SampleFile(path))[0] == 0x01).Where(path =>
    {
        var document = ChartDocument.Load(SampleFile(path));
        var chart = document.MainChart;
        return document.Series.Count > 0 && path.StartsWith("Excel 1.00", StringComparison.Ordinal) && !IsLayoutNotScreens(path)
            && !s_layoutNeedsSource.Contains(Path.GetFileName(path));
    }));

    private static bool IsLayoutNotScreens(string path)
        => s_layoutNotScreens.Contains(Path.GetFileName(path)) || Path.GetFileName(path).StartsWith("Copy Printed", StringComparison.Ordinal);

    // Charts whose labels take formats from their source sheet: PROFIT CHART's user format, which
    // LayOut_UsesTheSourceSheetsUserFormat gives it, and the cells' own formats of those whose values' formats differ
    // (format 63), which LayOut_GivesMixedFormatsTheFirstPointsCellFormat gives them.
    private static readonly HashSet<string> s_layoutNeedsSource = ["PROFIT CHART", "Value Formats", "Mixed Value Formats"];

    // Charts whose saved layout is not the screen's the library lays out: the last drawn as printed, by COPY.CHART(2).
    private static readonly HashSet<string> s_layoutNotScreens = ["Copy Chart As Printed", "Select And Copy Chart", "Formats Out Of Range"];

    [Fact]
    public void CopyChartAsPrinted_LeavesThePrintedLayout()
    {
        // Excel 1.00 drew a new chart for COPY.CHART(2), as shown when printed, and saved that drawing's plot area,
        // taller and wider than the screen's; COPY.CHART(1), as shown on screen, left the screen's (`Copy Chart As
        // Shown`, which LayOut_IsExcels covers).
        var (shown, printed) = (ChartDocument.Load(SampleFile("Excel 1.00/Chart Commands/Copy Chart As Shown")),
            ChartDocument.Load(SampleFile("Excel 1.00/Chart Commands/Copy Chart As Printed")));
        Assert.Equal(new ChartBox(376, 356, 2773, 5061), shown.MainChart.PlotArea.Box);
        Assert.Equal(new ChartBox(259, 280, 2949, 5137), printed.MainChart.PlotArea.Box);
        Assert.Equal(shown.MainChart.ChartArea.Box, printed.MainChart.ChartArea.Box);
    }

    public static TheoryData<string> ChartsCopiedAsPrinted() => new(AllSamples().Where(IsCopiedAsPrinted));

    [Theory]
    [MemberData(nameof(ChartsCopiedAsPrinted))]
    public void CopyChartAsPrinted_SavesTheLayoutItLeaves(string path)
    {
        // Needs Excel's fonts. COPY.CHART(2) draws the chart as the ImageWriter prints it (the charts had no page setup,
        // so Page Setup's defaults: US Letter, Fit to Page), then lays it out again with the printer's dots still mapped
        // onto the drawing but its fonts back at their own sizes, and Excel saves that layout: column, line and bar
        // charts, labels in five fonts, a title and legend, axis titles, and two window sizes.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var document = ChartDocument.Load(SampleFile(path));
        var chart = document.MainChart;
        var layout = document.LayOutAfterCopyAsPrinted(chart, fonts, ChartPrinting.Create(document, fonts));
        Assert.Equal(chart.ChartArea.Box, layout.ChartArea);
        Assert.Equal(chart.PlotArea.Box, layout.PlotArea);
        Assert.Equal(chart.ValueAxis.TickLength, layout.TickLength);
        Assert.Equal(chart.GapAbovePlot, layout.GapAbovePlot);
    }

    [Theory]
    [MemberData(nameof(ChartsCopiedAsPrinted))]
    public void CopyChartAsPrinted_WritesBackWhatExcelSaves(string path)
    {
        // Needs Excel's fonts. Drawn for the printer and laid out again after the copy, every chart Excel 1.00 saved
        // after COPY.CHART(2) comes out byte for byte as saved: the scales the second layout's labels decide, its boxes,
        // and the title where the printed drawing put it. The charts had no page setup when copied, and Excel saved the
        // one Page Setup's defaults give them, 7 by 9 inches to print in (spec §16.6).
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var saved = File.ReadAllBytes(SampleFile(path));
        var document = ChartDocument.Read(saved);
        var printing = ChartPrinting.Create(document, fonts);
        document.UpdateLayoutAfterCopyAsPrinted(fonts, printing);
        Assert.Equal(saved, document.ToArray());
    }

    [Fact]
    public void CopyChartAsPrinted_DrawsInThePrintersDots()
    {
        // Needs Excel's fonts. The picture COPY.CHART(2) put on the Clipboard for a chart in a 310 by 200 window: the
        // drawing's 5880 by 3320 twips fill the ImageWriter's printable rectangle (72 by 80 dots an inch, US Letter
        // less Page Setup's default margins) with the window's proportions, 560 by 284 dots, centred; the title, the
        // System font at 12, is drawn in Chicago 19 and the labels, Geneva 9, in Geneva 14, the largest sizes whose
        // line heights and widest characters fit the dots their screen sizes cover.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var document = ChartDocument.Load(SampleFile("Excel 1.00/Chart Print/Copy Printed Title"));
        var printing = ChartPrinting.Create(document, fonts);
        Assert.Equal(ChartPrinterKind.ImageWriter, printing.Printer);
        Assert.True(printing.FitToPage);
        Assert.Equal((218, 40, 502, 600), printing.Rectangle);
        var picture = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Pictures", "Copy Printed Title.pict"));
        // The picture's frame: 0, 0, 284, 560.
        Assert.Equal([0, 0, 0, 0, 1, 0x1C, 2, 0x30], picture[2..10]);
        Assert.Equal(19, printing.FontSize(0, 12));
        Assert.Equal(14, printing.FontSize(3, 9));
        Assert.Equal(14, printing.FontSize(1, 9));

        // The title was placed as printed: on the printed layout's gap above its plot area, centred over it at the
        // width 'Sales' takes in Chicago 19 (53 dots and one each side, 577 twips); the layout Excel saved afterwards
        // resized its box but did not move it.
        var chart = document.MainChart;
        var printed = document.LayOut(chart, fonts, printing);
        var title = chart.Texts.Single(t => t.Kind == ChartTextKind.ChartTitle).Area.Box;
        Assert.Equal(printed.PlotArea.Top + printed.PlotArea.Height + printed.GapAbovePlot + printed.ChartArea.Height * 5 / 100, title.Top);
        Assert.Equal((2 * printed.PlotArea.Left + printed.PlotArea.Width) / 2 - (577 >> 1), title.Left);

        // The picture itself: the chart laid out for the printer and recorded as Excel draws it, each tick label erased
        // and clipped to its box, comes out as Excel's byte for byte.
        Assert.Equal(picture, ChartRenderer.GetPrintedPicture(document, fonts, printing));
    }

    [Theory]
    [InlineData("Copy Printed Pie")]
    [InlineData("Copy Printed Pie Legend")]
    [InlineData("Copy Printed Pie Labels")]
    [InlineData("Copy Printed Area")]
    [InlineData("Copy Printed Stacked Area")]
    [InlineData("Copy Printed Area Legend")]
    [InlineData("Copy Printed Markers")]
    [InlineData("Copy Printed Scatter")]
    public void CopyChartAsPrinted_RecordsShapesAsExcelDoes(string name)
    {
        // Needs Excel's fonts. The pictures COPY.CHART(2) put on the Clipboard, read from the Mac's memory: pie slices
        // as arcs (FillArc with the slice's pattern where it is filled, then FrameArc), areas as polygons, line and scatter markers as
        // CopyBits of their 8 by 8 mask (srcBic) and image (srcOr), a pie laid out in the square left after its labels'
        // room, the legend's keys and entries, the stacked area's legend in reverse, and data labels drawn last. Each
        // comes out byte for byte.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var document = ChartDocument.Load(SampleFile($"Excel 1.00/Chart Print/{name}"));
        var expected = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Pictures", $"{name}.pict"));
        Assert.Equal(expected, ChartRenderer.GetPrintedPicture(document, fonts, ChartPrinting.Create(document, fonts)));
    }

    [Fact]
    public void Pie_PlotsOnlyItsFirstSeries()
    {
        // A pie chart plots one series (37.13): Excel 1.00 made a chart of three series a pie and drew one pie, the
        // first series', under the automatic title a chart of one series takes.
        var document = ChartDocument.Load(SampleFile("Excel 1.00/Chart Commands/Main Pie Of Three Series"));
        Assert.Equal(3, document.Series.Count);
        Assert.Equal([document.Series[0]], document.GetSeries(document.MainChart));
    }

    [Theory]
    [InlineData("Print Basic", "Test:S", 1, "Print Basic Spooled")]
    [InlineData("Print Header", "Test:S", 1, "Print Header Spooled")]
    [InlineData("Print Spool/Spool Cut Text", "Test:S1", 1, "Spool Cut Text")]
    [InlineData("Print Spool/Spool Cut Text Plain", "Test:S2", 1, "Spool Cut Text Plain")]
    [InlineData("Print Spool/Spool Past The Page", "Test:S3", 1, "Spool Past The Page 1")]
    [InlineData("Print Spool/Spool Past The Page", "Test:S3", 2, "Spool Past The Page 2")]
    public void PrintedPage_IsWhatTheImageWriterSpooled(string sample, string title, int page, string picture)
    {
        // Each sheet printed with PRINT() in Excel 1.00, its pages as the ImageWriter driver spooled them, read from the
        // Mac's memory: the page's clip first, then a clip only before a drawing it cuts differently from the clip
        // the picture has, and no drawing the clip hides. Spool Cut Text has text cut off by its neighbours on the right,
        // the left and both sides and text that fits or runs on; Plain the same with no headings or gridlines and a
        // header and footer; Past The Page text in the last column running past the pane, cut alike by its row and
        // the recorded pane, which records nothing, and on page 2 running in from the left, where the text from E,
        // which ends before the page's first column, is left out (Print Preview draws it, below).
        var expected = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Pictures", picture + ".pict"));
        Assert.Equal(expected, ExcelPrintPreview.GetPrintedPage(Load("Excel 1.00/" + sample), page, new ExcelPrintPreviewOptions { Title = title }));
    }

    [Fact]
    public void PagePicture_DrawsTextThePrinterLeavesOut()
    {
        // Print Preview's page 2 of the same sheet (PRINT?() with Preview ticked, read from the Mac's memory) draws the
        // text from E that runs on over blank cells, though it ends before the page's first column, under the clip of
        // its row: Excel draws it, and the ImageWriter driver leaves it out when spooling.
        var expected = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Pictures", "Spool Past The Page Preview 2.pict"));
        Assert.Equal(expected, ExcelPrintPreview.GetPagePicture(Load("Excel 1.00/Print Spool/Spool Past The Page"), 2, new ExcelPrintPreviewOptions { Title = "Test:S3" }));
    }

    [Fact]
    public void PrintChart_SpoolsExcelsPage()
    {
        // Needs Excel's fonts. The page Excel 1.00 printed for the same chart with PRINT(), as the ImageWriter driver
        // spooled it (read from the Mac's memory): the header 'Test:Q3' (&f, the window's title with its volume) in
        // Geneva 12, the drawing COPY.CHART(2) copies moved to the rectangle's corner, and the footer 'Page 1' (51.34).
        // The spooled page keeps the page's clip throughout and scales its text by the page over itself.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var document = ChartDocument.Load(SampleFile("Excel 1.00/Chart Print/Print Chart"));
        var expected = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Pictures", "Print Chart.pict"));
        Assert.Equal(expected, ChartRenderer.GetPrintedPage(document, fonts, ChartPrinting.Create(document, fonts), "Test:Q3", default));
    }

    [Theory]
    [MemberData(nameof(PlainCharts))]
    public void UpdateLayout_SavesWhatExcelSaves(string path)
    {
        // Needs Excel's fonts. Drawing a chart writes back what the drawing worked out (37.03, 37.10, 33.05, 57.04): the
        // areas and margins, the gap above the plot area, the tick lengths, the axes' lines, the scales and the title,
        // axis title and legend boxes. Laid out and written back so, every chart Excel 1.00 saved without an overlay
        // comes out byte for byte as Excel saved it.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        if (Path.GetFileName(path) == "Print Chart")
        {
            return;
        }

        var saved = File.ReadAllBytes(SampleFile(path));
        var document = ChartDocument.Read(saved);
        document.UpdateLayout(fonts);
        Assert.Equal(saved, document.ToArray());
    }

    [Fact]
    public void PrintChart_LeavesTheTitleWherePrinted()
    {
        // Needs Excel's fonts. After printing, Excel 1.00 lays the chart out again for its window and saves that, but the
        // title stays where the printed drawing placed it (33.05), only its size the window's: 2728 and 2639 where the
        // screen would place it at 2695 and 2616.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var saved = File.ReadAllBytes(SampleFile("Excel 1.00/Chart Print/Print Chart"));
        var document = ChartDocument.Read(saved);
        var printed = ChartDocument.Read(document.ToArray());
        printed.UpdateLayout(fonts, ChartPrinting.Create(document, fonts));
        document.UpdateLayout(fonts);
        var title = document.MainChart.Texts.Single(t => t.Kind == ChartTextKind.ChartTitle);
        var placed = printed.MainChart.Texts.Single(t => t.Kind == ChartTextKind.ChartTitle).Area.Box;
        Assert.Equal((2695, 2616), (title.Area.Box.Top, title.Area.Box.Left));
        title.Area.Box = title.Area.Box with { Top = placed.Top, Left = placed.Left };
        Assert.Equal(saved, document.ToArray());
    }

    [Theory]
    [MemberData(nameof(AllChartsWithTitles))]
    public void ChartTitle_StandsOnTheGapAbovePlot(string path)
    {
        // Excel places a chart's title each time it draws it (33.05): centred over the plot area, its box's foot the
        // gap above the plot area (spec §16.5 word 6) and 5% of the chart area's height above the plot area's top, and
        // half its shadow higher. COPY.CHART(2) places it as printed and then only resizes it (Copy Printed Title).
        var document = ChartDocument.Load(SampleFile(path));
        foreach (var chart in document.Charts)
        {
            foreach (var text in chart.Texts)
            {
                if (text.Kind != ChartTextKind.ChartTitle || text.Area.Box.Height == 0)
                {
                    continue;
                }

                var (plot, area, box) = (chart.PlotArea.Box, chart.ChartArea.Box, text.Area.Box);
                int gap = document.Charts.Max(c => (int)c.GapAbovePlot);
                int shadow = text.Area.HasShadow ? Math.Min(area.Width, area.Height) / 40 : 0;
                Assert.Equal(plot.Top + plot.Height + gap + area.Height * text.HorizontalPosition / 100 + (shadow >> 1), box.Top);
                Assert.Equal((2 * plot.Left + plot.Width) / 2 - (box.Width >> 1), box.Left);
            }
        }
    }

    public static TheoryData<string> AllChartsWithTitles() => new(AllSamples().Where(path => File.ReadAllBytes(SampleFile(path))[0] == 0x01
        && !Path.GetFileName(path).StartsWith("Copy Printed", StringComparison.Ordinal) && Path.GetFileName(path) != "Print Chart"
        && ChartDocument.Load(SampleFile(path)).Charts.Any(c => c.Texts.Any(t => t.Kind == ChartTextKind.ChartTitle && t.Area.Box.Height > 0))));

    public static TheoryData<string> PlainCharts103And15() => new(AllSamples().Where(path => File.ReadAllBytes(SampleFile(path))[0] == 0x01).Where(path =>
    {
        var document = ChartDocument.Load(SampleFile(path));
        return document.MainChart.Type != ChartType.Pie && document.Series.Count > 0
            && SampleRelease(path) != "1.00"
            && !s_layoutNeedsSource.Contains(Path.GetFileName(path)) && !IsLayoutNotScreens(path);
    }));

    [Theory]
    [MemberData(nameof(PlainCharts103And15))]
    public void LayOut_IsExcel103sAnd15s(string path)
    {
        // Laid out as Excel 1.03 or 1.5 does with System 3.2's fonts (an automatic title in Geneva 10, New York drawn in
        // Geneva, vertical text in columns as wide as a W, and in 1.5 a legend at the side 120 twips wider), every
        // sample those releases saved comes out as they saved it.
        if (System15Fonts.Value is not { } fonts)
        {
            return;
        }

        var document = ChartDocument.Load(SampleFile(path));
        var chart = document.MainChart;
        var layout = document.LayOut(chart, fonts, SampleOrigin(path).Version);
        Assert.Equal(chart.PlotArea.Box, layout.PlotArea);
        Assert.Equal(chart.ValueAxis.TickLength, layout.TickLength);
        Assert.Equal(chart.ChartArea.Box, layout.ChartArea);
    }

    [Fact]
    public void LayOut_UsesTheSourceSheetsUserFormat()
    {
        // PROFIT CHART's values take format 21, BREAKEVEN's 0.0%: Excel 1.5 saved the chart with the sheet open, its
        // value labels "-40.0%" and so on, and lays it out so only with the sheet's formats.
        if (System15Fonts.Value is not { } fonts)
        {
            return;
        }

        var document = ChartDocument.Load(SamplePath("PROFIT CHART"));
        var chart = document.MainChart;
        Assert.Equal(996, document.LayOut(chart, fonts, ExcelVersion.Excel150).PlotArea.Left);
        document.NumberFormatSource = Load("BREAKEVEN");
        Assert.Equal(chart.PlotArea.Box, document.LayOut(chart, fonts, ExcelVersion.Excel150).PlotArea);
    }

    [Theory]
    [InlineData("Value Formats", "New Charts Input", "B38", "$#,##0.00 ;($#,##0.00)", "C38", "0.00")]
    [InlineData("Mixed Value Formats", "New Chart Types Input", "B24", "0.00", "D24", "0.00")]
    public void LayOut_GivesMixedFormatsTheFirstPointsCellFormat(string sample, string input, string first, string firstFormat, string other, string otherFormat)
    {
        // Needs Excel's fonts (MACEXCEL_SYSTEM). A new chart of cells whose formats differ saves format 63, and Excel
        // 1.00 labels each point in its own cell's format while the sheet is open (37.3d): the value axis in the first
        // series' first cell's, "$2.00 " in `Value Formats` and "2.00" in `Mixed Value Formats`, whose C24 is blank.
        // Without the sheet the labels are General and the plot area comes out wider than Excel saved it.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var document = ChartDocument.Load(SamplePath(sample));
        var chart = document.MainChart;
        Assert.Equal(ChartSeries.MixedFormats, document.Series[0].GetValueFormat(document.OpenedVersion));
        Assert.True(document.LayOut(chart, fonts).PlotArea.Width > chart.PlotArea.Box.Width);

        // The sheet as the Driver left it when NEW(2) charted it (tests/Data/new-charts.txt, new-chart-types.txt).
        var sheet = ExcelDocument.Load(Path.Combine(AppContext.BaseDirectory, "Data", input));
        sheet.Cells[first].NumberFormat = sheet.AddNumberFormat(firstFormat);
        sheet.Cells[other].NumberFormat = sheet.AddNumberFormat(otherFormat);
        document.NumberFormatSource = sheet;
        var layout = document.LayOut(chart, fonts);
        Assert.Equal(chart.PlotArea.Box, layout.PlotArea);
        Assert.Equal(chart.ValueAxis.TickLength, layout.TickLength);
    }

    [Theory]
    [MemberData(nameof(PlainCharts))]
    public void LayOut_IsExcels(string path)
    {
        // Needs Excel's fonts (MACEXCEL_SYSTEM). Laid out from its chart area as Excel 1.00 draws it (37.03-37.10):
        // the border, the title, the legend, the tick length, the axis titles, and the plot area left when the labels
        // have taken their room come out as Excel 1.00 saved them, for every chart it saved without an overlay. The
        // "Layout" samples are library charts with legends in every position and axis titles.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var document = ChartDocument.Load(SampleFile(path));
        var chart = document.MainChart;
        var layout = document.LayOut(chart, fonts);
        Assert.Equal(chart.PlotArea.Box, layout.PlotArea);
        Assert.Equal(chart.ValueAxis.TickLength, layout.TickLength);
        Assert.Equal(chart.ChartArea.Box, layout.ChartArea);
        Assert.Equal(chart.GapAbovePlot, layout.GapAbovePlot);
    }

    [Theory]
    [InlineData("Library Line")]
    [InlineData("Library Scatter")]
    [InlineData("Library Column")]
    [InlineData("Layout Legend Corner Five")]
    [InlineData("Layout Legend Categories")]
    [InlineData("Layout Bar Titles")]
    [InlineData("Layout Title Legend And Value Title")]
    public void LayOut_OfANewChart_IsExcels(string name)
    {
        // A chart the library builds has no layout until Excel draws it. Laid out from the default chart area, 15/16
        // of the drawing's width by 23/25 of its height, it comes out as Excel drew and saved the same chart, and so
        // do its automatic scales.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var saved = ChartDocument.Load(SamplePath(name));
        var built = ChartDocument.Create(saved.MainChart.Type);
        built.MainChart.IsBar = saved.MainChart.IsBar;
        built.MainChart.HasLegend = saved.MainChart.HasLegend;
        built.MainChart.LegendPosition = saved.MainChart.LegendPosition;
        built.MainChart.LegendArea.AutomaticSize = saved.MainChart.HasLegend;
        foreach (var series in saved.Series)
        {
            built.Series.Add(ChartSeries.Create(series.Name, series.Values.Select(v => v.ToDouble()), series.SourceDocument, series.ValuesReference));
        }

        foreach (var text in saved.MainChart.Texts)
        {
            built.MainChart.Texts.Add(ChartText.Create(text.Kind, text.Text!));
        }

        built.UpdateAutomaticScales(fonts);
        var layout = built.LayOut(built.MainChart, fonts);
        Assert.Equal(saved.MainChart.ChartArea.Box, layout.ChartArea);
        Assert.Equal(saved.MainChart.DrawingMargins, ((short)layout.TopMargin, (short)layout.LeftMargin));
        Assert.Equal(saved.MainChart.PlotArea.Box, layout.PlotArea);
        Assert.Equal(saved.MainChart.ValueAxis.TickLength, layout.TickLength);
        Assert.Equal(saved.MainChart.ValueScale.MajorUnit, built.MainChart.ValueScale.MajorUnit);
        Assert.Equal(saved.MainChart.ValueScale.Maximum, built.MainChart.ValueScale.Maximum);
    }

    [Theory]
    [InlineData("Labels Short", 1, 280)]
    [InlineData("Labels Long Word", 2, 520)]
    [InlineData("Labels Hyphens", 2, 520)]
    [InlineData("Labels Wrapped 4 Lines", 4, 1000)]
    [InlineData("Labels Wrapped 5 Lines", 5, 1240)]
    [InlineData("Labels Narrow Slots", 9, 2200)]
    public void TickLabels_WrapAsExcelLaysThemOut(string name, int lines, int height)
    {
        // Needs Excel's fonts (MACEXCEL_SYSTEM). Column charts Excel 1.00 made with NEW from text categories, in the same
        // window: each category label wraps to its slot a word at a time (a word runs to the next space or hyphen),
        // and a word too wide for a line breaks between characters (33.1d). Each line of Geneva 9 is 12 pixels, so the
        // label box is lines × 240 + 40 twips, and the saved plot area is that much shorter: the plot height and the
        // label height add up to the same in every chart. "Labels Narrow Slots" has ten categories 24 pixels wide.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var document = ChartDocument.Load(SamplePath(name));
        var (labelHeight, _) = document.GetTickLabelSize(document.MainChart, fonts, ChartAxisKind.Category);
        Assert.Equal(height, labelHeight);
        Assert.Equal((lines * 12 + 2) * 20, labelHeight);
        Assert.Equal(3053, document.MainChart.PlotArea.Box.Height + labelHeight);
    }

    [Theory]
    [InlineData("Labels Bar Short", 140)]
    [InlineData("Labels Bar Wrapped", 1680)]
    public void TickLabels_WrapInABarChart(string name, int width)
    {
        // Needs Excel's fonts (MACEXCEL_SYSTEM). A bar chart's category labels lie along the left and wrap to a third
        // of the chart area's width, so the saved plot area is narrower by the label box (37.0e): the plot width and
        // the label width add up to the same in both charts.
        if (SystemFonts.Value is not { } fonts)
        {
            return;
        }

        var document = ChartDocument.Load(SamplePath(name));
        var (_, labelWidth) = document.GetTickLabelSize(document.MainChart, fonts, ChartAxisKind.Category);
        Assert.Equal(width, labelWidth);
        Assert.Equal(5051, document.MainChart.PlotArea.Box.Width + labelWidth);
    }

    [Theory]
    [InlineData("Scale Fixed Maximum Below Data", -5.5, 0.5)]
    [InlineData("Scale Fixed Maximum Far Below Data", -22, 2)]
    [InlineData("Scale Fixed Minimum Above Negative Data", 5, 0.5)]
    public void Scale_FixedEndBeyondTheData(string name, double minimum, double majorUnit)
    {
        // A fixed end beyond the data's other end makes the range negative: the major unit is worked out from its
        // size, and with data starting at 0 the test for starting at zero, which divides by 0, never does (37.0a).
        var scale = ChartDocument.Load(SamplePath(name)).MainChart.ValueScale;
        Assert.Equal(minimum, scale.Minimum);
        Assert.Equal(majorUnit, scale.MajorUnit);
    }

    [Theory]
    [InlineData("Scale Stacked Area", 0, 9)]
    [InlineData("Scale Stacked Negative", 0, 9)]
    [InlineData("Scale Stacked 100", 0, 100)]
    [InlineData("Scale Three Series", -8, 40)]
    [InlineData("Scale Log Negative", 3000, 3000)]
    public void Scale_DataRange(string name, double min, double max)
    {
        // Stacked charts total each category's values counted positive, from 0; 100% charts run 0 to 100; a
        // logarithmic axis leaves out values that are not positive (37.16).
        var document = ChartDocument.Load(SamplePath(name));
        Assert.Equal((min, max), document.GetDataRange(document.MainChart));
    }

    [Theory]
    [InlineData("Font Codes H1", 1, 2, 0x10, 1)]
    [InlineData("Font Codes H2", 0, 1, 0x81, 0)]
    [InlineData("Font Codes H3", 32, 2, 0x50, 2)]
    [InlineData("Font Codes H4", 0x0F, 0, 0x1F, 2)]
    public void FontCodes_OpenAsExcelConvertsThem(string name, int categoryCode, int categoryIndex, int valueCode, int valueIndex)
    {
        // Library charts of version 8, without the hidden fonts, with these codes in the axes' font descriptors,
        // opened and saved by Excel 1.00: Excel converted the codes back as the library does, any code below 16 to
        // Geneva and index 2 to 18 points (24 for the System font), with 0x80 bold and 0x40 italic, and saved the
        // result hidden and in the style bits (spec §16.4).
        var library = ChartDocument.Create(ChartType.ColumnOrBar);
        library.Version = 8;
        (library.MainChart.CategoryAxis.Font.FontCode, library.MainChart.CategoryAxis.Font.SizeIndex) = ((byte)categoryCode, (byte)categoryIndex);
        (library.MainChart.ValueAxis.Font.FontCode, library.MainChart.ValueAxis.Font.SizeIndex) = ((byte)valueCode, (byte)valueIndex);
        var excel = ChartDocument.Load(SamplePath(name));
        Assert.Equal(library.GetLabelFont(library.MainChart.CategoryAxis), excel.GetLabelFont(excel.MainChart.CategoryAxis));
        Assert.Equal(library.GetLabelFont(library.MainChart.ValueAxis), excel.GetLabelFont(excel.MainChart.ValueAxis));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    [InlineData(5)]
    [InlineData(8)]
    [InlineData(12)]
    [InlineData(13)]
    [InlineData(16)]
    [InlineData(28)]
    public void ChartVersion_DecidesWhereFontsComeFrom(int version)
    {
        // Library charts of each version with Geneva 9 hidden in the axes and New York, index 1, in their codes,
        // opened and saved by Excel 1.00 (`Chart Version` samples): a version with bit 2 set, or 2 or 3, which Open
        // takes as 12, keeps the hidden fonts; the others convert the codes to New York 12. Excel refused version 1
        // (spec §16.2, §16.4).
        var library = ChartDocument.Create(ChartType.ColumnOrBar);
        library.Version = (ushort)version;
        foreach (var axis in new[] { library.MainChart.CategoryAxis, library.MainChart.ValueAxis })
        {
            axis.SavedFontNumber = 3;
            axis.SavedFontSize = 9;
            (axis.Font.FontCode, axis.Font.SizeIndex) = (16, 1);
        }
        var excel = ChartDocument.Load(SamplePath($"Chart Version {version:00}"));
        Assert.Equal(12, excel.Version);
        Assert.Equal(excel.GetLabelFont(excel.MainChart.CategoryAxis), library.GetLabelFont(library.MainChart.CategoryAxis));
        Assert.Equal(excel.GetLabelFont(excel.MainChart.ValueAxis), library.GetLabelFont(library.MainChart.ValueAxis));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    [InlineData(5)]
    [InlineData(6)]
    [InlineData(7)]
    public void FormatClass_GivesTheFormatExcelOpensWith(int formatClass)
    {
        // Line charts of version 4 (bit 3 clear) whose 16 series give the values format class `formatClass` and
        // sub-codes 0 to 15, opened and saved by Excel 1.00 (`Format Class` samples): Excel saved, in word 16, the
        // format the library derives (spec §16.9).
        var excel = ChartDocument.Load(SamplePath($"Format Class {formatClass}"));
        Assert.Equal(16, excel.Series.Count);
        for (int subCode = 0; subCode < 16; subCode++)
        {
            var series = ChartSeries.Create("S", [1, 2, 3], "Data", "R1C1:R1C3");
            (series.ValueFormatClass, series.ValueFormatSubCode) = (formatClass, subCode);
            Assert.Equal(excel.Series[subCode].GetValueFormat(excel.Version), series.GetValueFormat(4));
        }
    }

    [Theory]
    [InlineData("Format Count 17", 17, new[] { 0, 2, 9, 15, 16, 17, 18 })]
    [InlineData("Format Count 21", 21, new[] { 0, 2, 9, 16, 17, 18, 19, 20, 21, 22 })]
    public void BuiltInFormatCount_RenumbersAsExcelOpens(string name, int count, int[] stored)
    {
        // Library sheets whose header claims `count` built-in formats, with two user formats and a cell in each of
        // these indices, opened and saved by Excel 1.00: Excel kept the built-in indices it has, made those it lacks
        // General, and moved the user formats' indices to follow its own 19 (spec §7).
        var excel = Load(name);
        Assert.Equal(19, excel.BuiltInFormatCount);
        var library = ExcelDocument.CreateWorksheet();
        library.BuiltInFormatCount = (byte)count;
        for (int row = 0; row < stored.Length; row++)
        {
            Assert.Equal(excel.Cells[row, 0].NumberFormat, library.GetOpenedFormatIndex(stored[row]));
        }
    }

    [Fact]
    public void FormatPastTheList_IsKeptAndDrawnBlank()
    {
        // A cell whose format index is past the document's formats (21 with two user formats, 19 and 20): Excel 1.00
        // keeps the index and draws the number blank (Format Missing in tests/Data/Screens; docs/Display.md).
        var document = Load("Format Missing");
        Assert.Equal(21, document.Cells[2, 0].NumberFormat);
        Assert.Null(document.GetNumberFormat(21));
        Assert.Equal(string.Empty, ExcelValueFormatter.FormatCell(document.Cells[2, 0], document, 0));
    }

    [Theory]
    [InlineData("Excel 1.00/System Code 1", null)]
    [InlineData("Excel 1.01/System Code 1", (byte)0)]
    [InlineData("Excel 1.03/System Code 1", (byte)0)]
    public void SystemCode_IsTheReadersOwnWhenSaved(string sample, byte? code)
    {
        // A sheet with system code 1, opened with alerts on: Excel 1.01 and 1.03 warned (alert 0x106, "All predefined
        // output formats for this foreign file will be converted"), Excel 1.00 did not; each saved its own extra header,
        // none from 1.00 and code 0 from the later releases (spec §5).
        Assert.Equal(code, ExcelDocument.Load(SampleFile(sample)).SystemCode);
    }

    [Fact]
    public void ExtraHeader_FurtherBytesAreSkipped()
    {
        // A sheet with a 3-byte extra header (0, AA, BB) and a section table left two bytes short: Excel 1.00, 1.01
        // and 1.03 opened it and saved it as they saved the same sheet with a 1-byte header (spec §5), and so does
        // the library.
        var document = ExcelDocument.Load(Path.Combine(AppContext.BaseDirectory, "Data", "Extra Header Long"));
        Assert.Equal([0x00, 0xAA, 0xBB], document.ExtraHeader.ToArray());
        Assert.Equal(42, document.Cells["A1"].Value.Number);
        Assert.Equal("=A1*2", document.Cells["A2"].Formula!.ToText(document));
        Assert.Single(document.Windows);
    }

    [Theory]
    [InlineData("Fmt1", "Format Cells Input", "Format Cells")]
    [InlineData("Fmt2", "Format Array Input", "Format Array")]
    [InlineData("Fmt3", "Format Blank Input", "Font Monaco 9")]
    [InlineData("Fmt4", "Format Blank Input", "Font Geneva 12")]
    [InlineData("Fmt5", "Format Blank Input", "Format Settings")]
    public void FormatCommands_ChangeTheSheetAsExcelDid(string macro, string input, string result)
    {
        // Excel 1.00 ran each macro of FM (tests/Data/format-commands.txt) on its own worksheet: COLUMN.WIDTH, BORDER,
        // CELL.PROTECTION, DELETE.FORMAT, PASTE.SPECIAL, FORMULA.FILL, DATA.SERIES, CREATE.NAMES, SET.DATABASE and
        // SET.CRITERIA (Fmt1); FORMULA.ARRAY, DISPLAY and PROTECT.DOCUMENT (Fmt2); column widths then FONT (Fmt3, Fmt4);
        // PRECISION, CALCULATION and A1.R1C1 (Fmt5). The runner leaves each sheet as Excel saved it.
        var macros = Load("Excel 1.00/Format Commands/FM saved");
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", input)));
        var excel = Load("Excel 1.00/Format Commands/" + result);

        // Excel recalculated Format Cells Input, saved needing it, when it opened it, and left B4's =1 at 0 in the others.
        new ExcelCalculator(sheet).RecalculateOpened();
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run(macro));

        static string Show(ExcelDocument document, ExcelCell? cell)
            => cell is null || (!cell.HasValue && cell.NumberFormat == 0 && !cell.Bold && !cell.Italic && cell.Alignment == ExcelAlignment.General
                && !cell.LeftBorder && !cell.RightBorder && !cell.TopBorder && !cell.BottomBorder && cell.IsLocked && !cell.IsHidden)
                ? string.Empty
                : $"{cell.Formula?.ToText(document)}|{cell.Type}|{cell.Value}|{cell.NumberFormat}|{cell.Bold}|{cell.Italic}|{cell.Alignment}|"
                    + $"{cell.LeftBorder}{cell.RightBorder}{cell.TopBorder}{cell.BottomBorder}|{cell.IsLocked}|{cell.IsHidden}";

        var addresses = new HashSet<(int, int)>();
        foreach (var cell in sheet.Cells.NonEmptyCells)
        {
            addresses.Add((cell.Row, cell.Column));
        }

        foreach (var cell in excel.Cells.NonEmptyCells)
        {
            addresses.Add((cell.Row, cell.Column));
        }

        foreach (var (row, column) in addresses)
        {
            Assert.Equal($"{new ExcelCellAddress(row, column)} {Show(excel, excel.Cells.Find(row, column))}", $"{new ExcelCellAddress(row, column)} {Show(sheet, sheet.Cells.Find(row, column))}");
        }

        static string Names(ExcelDocument document)
            => string.Join(" ", document.Names.Where(n => !n.Definition.IsEmpty).OrderBy(n => n.Name, StringComparer.Ordinal).Select(n => n.Name + n.GetDefinitionText(document)));

        Assert.Equal(Names(excel), Names(sheet));
        Assert.Equal(excel.NumberFormats.Count, sheet.NumberFormats.Count);

        // The settings, protection, last visible column, column widths and font with its cached metrics.
        var (ours, theirs) = (sheet.State, excel.State);
        Assert.Equal(
            (theirs.CalculationMode, theirs.FullPrecision, theirs.Iteration, theirs.MaxIterations, theirs.MaxChange, theirs.ReferenceStyle, theirs.IsProtected),
            (ours.CalculationMode, ours.FullPrecision, ours.Iteration, ours.MaxIterations, ours.MaxChange, ours.ReferenceStyle, ours.IsProtected));
        Assert.Equal(theirs.LastVisibleColumn, ours.LastVisibleColumn);
        Assert.Equal(Convert.ToHexString(theirs.RawData[0x042..0x256]), Convert.ToHexString(ours.RawData[0x042..0x256]));
        var (window, excelWindow) = (sheet.Windows[0], excel.Windows[0]);
        Assert.Equal((excelWindow.DisplayFormulas, excelWindow.DisplayGridlines, excelWindow.DisplayHeadings), (window.DisplayFormulas, window.DisplayGridlines, window.DisplayHeadings));
    }

    [Theory]
    [InlineData("Format Commands/Font Monaco 9")]
    [InlineData("Format Commands/Font Geneva 12")]
    [InlineData("Fonts/Font Chicago 12")]
    [InlineData("Fonts/Font Geneva 5")]
    [InlineData("Fonts/Font Geneva 7")]
    [InlineData("Fonts/Font Geneva 11")]
    [InlineData("Fonts/Font Geneva 28")]
    [InlineData("Fonts/Font Monaco 12")]
    [InlineData("Fonts/Font Monaco 18")]
    [InlineData("Fonts/Font New York 6")]
    [InlineData("Fonts/Font New York 9")]
    [InlineData("Fonts/Font New York 14")]
    public void SetStandardFont_CachesWhatExcelDid(string sample)
    {
        // Excel 1.00's FONT on a new sheet, or on one whose columns COLUMN.WIDTH had set first (Format Commands): the
        // font's cached metrics (0x248–0x254, the widest character at 0x250 among them), the row height's floor (Geneva
        // 5's 8) and every column's width rescaled. Sizes the System has no bitmap for are scaled (New York 6, Geneva
        // 28, Monaco 18).
        var excel = Load("Excel 1.00/" + sample);
        var state = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Format Blank Input"))).State;
        if (sample.StartsWith("Format", StringComparison.Ordinal))
        {
            foreach (var (column, width) in new[] { (0, 1), (1, 2.5), (2, 3), (3, 7.3), (4, 0), (5, 33), (6, 1.4) })
            {
                Assert.True(state.SetColumnWidthInCharacters(column, column, width));
            }
        }

        Assert.True(state.SetStandardFont(excel.State.StandardFont, excel.State.StandardFontSize));
        Assert.Equal(excel.State.LastVisibleColumn, state.LastVisibleColumn);
        Assert.Equal(Convert.ToHexString(excel.State.RawData[0x042..0x256]), Convert.ToHexString(state.RawData[0x042..0x256]));
    }

    [Theory]
    [MemberData(nameof(TestData.AllSheets), MemberType = typeof(TestData))]
    public void CachedFontMetrics_AreTheFontsOwn(string path)
    {
        // Every sheet caches its standard font's metrics as FONT works them out (09.1c in 1.00), the widest character
        // at 0x250 as its width × 255 plus half the ascent; Expenses, saved by a build before 1.00, measured the widest
        // character without bold's pixel and caches 8 for the width of 0.
        byte[] bytes = File.ReadAllBytes(TestData.SampleFile(path));
        var saved = ExcelDocument.Read(bytes).State;
        var state = ExcelDocument.Read(bytes).State;
        Assert.True(state.SetStandardFont(saved.StandardFont, saved.StandardFontSize));
        path = path.Replace('\\', '/');
        if (path.EndsWith("/Expenses", StringComparison.Ordinal))
        {
            Assert.Equal((12, 8), (saved.MaxCharacterWidth, (int)saved.DigitWidth));
            return;
        }

        // Excel 1.5's Command Arguments set Geneva 99 under the System of the Excel 1.04 disk, which has Geneva only in
        // 9, 10 and 12, so the Font Manager scaled it from another size than 1.00's System, whose metrics the library
        // holds, would.
        if (path == "Excel 1.5/Command Arguments")
        {
            Assert.Equal((3, 99), ((int)saved.StandardFont, (int)saved.StandardFontSize));
            return;
        }

        // Font 1024, which no System has, set by Excel 1.5's import of `S Big Font`: the Font Manager gave it another
        // font's metrics.
        if (path == "Excel 1.5/Imports/S Big Font.slk saved")
        {
            Assert.Equal(1024, (int)saved.StandardFont);
            return;
        }

        // Saved on the Mac II under System 4.2, whose New York 18 is not 1.00's System's: measured with System 4.2's fonts.
        if (path == "Excel 1.5/Render Italic New York 18 1.5")
        {
            if (System42MacIIFonts.Value is not { } fonts)
            {
                return;
            }

            state = ExcelDocument.Read(bytes).State;
            Assert.True(state.SetStandardFont(saved.StandardFont, saved.StandardFontSize, fonts));
        }

        Assert.Equal(Convert.ToHexString(saved.RawData[0x248..0x256]), Convert.ToHexString(state.RawData[0x248..0x256]));
    }

    // A cell as the command tests compare it: formula, type, value, format and style.
    private static string ShowCell(ExcelDocument document, ExcelCell? cell)
        => cell is null || (!cell.HasValue && cell.NumberFormat == 0 && !cell.Bold && !cell.Italic && cell.Alignment == ExcelAlignment.General)
            ? string.Empty
            : $"{cell.Formula?.ToText(document)}|{cell.Type}|{cell.Value}|{cell.NumberFormat}|{cell.Bold}|{cell.Italic}|{cell.Alignment}";

    // A print setup the runner made against Excel's save of it, the driver's version leading the print record aside.
    private static void AssertSamePrintSetup(ExcelPrintSetup? excel, ExcelPrintSetup? ours, bool is15)
    {
        Assert.Equal(excel is null, ours is null);
        if (excel is { } expected && ours is { } actual)
        {
            // Page Setup's default print record comes from the printer driver, whose version leads it: 2 for the
            // ImageWriter driver of 1.00's System, 3 for the one 1.5 ran under.
            int version = is15 ? sizeof(ushort) : 0;
            Assert.Equal(Convert.ToHexString(expected.PrintRecord[version..]), Convert.ToHexString(actual.PrintRecord[version..]));
            Assert.Equal(
                (expected.Header, expected.Footer, expected.PrinterMessage, expected.LeftMargin, expected.RightMargin, expected.TopMargin, expected.BottomMargin),
                (actual.Header, actual.Footer, actual.PrinterMessage, actual.LeftMargin, actual.RightMargin, actual.TopMargin, actual.BottomMargin));
            Assert.Equal(
                (expected.PrintHeadings, expected.PrintGridlines, expected.PrintableArea, expected.TtyLeftMargin, expected.TtyPrintWidth, expected.TtyTopMargin, expected.TtyPrintLength),
                (actual.PrintHeadings, actual.PrintGridlines, actual.PrintableArea, actual.TtyLeftMargin, actual.TtyPrintWidth, actual.TtyTopMargin, actual.TtyPrintLength));
        }
    }

    private static void AssertSameCells(ExcelDocument excel, ExcelDocument ours, Func<int, int, bool>? skip = null)
    {
        var addresses = new HashSet<(int, int)>();
        foreach (var cell in ours.Cells.NonEmptyCells)
        {
            addresses.Add((cell.Row, cell.Column));
        }

        foreach (var cell in excel.Cells.NonEmptyCells)
        {
            addresses.Add((cell.Row, cell.Column));
        }

        foreach (var (row, column) in addresses)
        {
            if (skip?.Invoke(row, column) == true)
            {
                continue;
            }

            var address = new ExcelCellAddress(row, column);
            Assert.Equal($"{address} {ShowCell(excel, excel.Cells.Find(row, column))}", $"{address} {ShowCell(ours, ours.Cells.Find(row, column))}");
        }
    }

    [Theory]
    [InlineData("Sort1", "Sort Ascending")]
    [InlineData("Sort2", "Sort Descending")]
    [InlineData("Sort3", "Sort Two Keys")]
    [InlineData("Sort4", "Sort Columns")]
    public void SortCommand_OrdersTheSheetAsExcelDid(string macro, string result)
    {
        // Excel 1.00 ran SM's sorts (tests/Data/sort-commands.txt) on tests/Data/Sort Input: D1:H14 by E ascending and
        // descending, over numbers, text, TRUE, FALSE, errors, formulas of each and a blank; by H then D descending; and
        // D1:H3's columns by row 1. Formulas in the moved cells refer to their own row, to the next and absolutely. The
        // runner orders the cells as Excel did, ties included.
        var macros = Load("Excel 1.00/Sort Commands/SM saved");
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Sort Input")));
        var excel = Load("Excel 1.00/Sort Commands/" + result);
        new ExcelCalculator(sheet).Recalculate();
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run(macro));
        AssertSameCells(excel, sheet);
        Assert.Equal(excel.Windows[0].Selection, runner.Selection);
    }

    [Theory]
    [InlineData("SM saved", "Find", "Find Then Back")]
    [InlineData("SM saved", "Ext", "Extract Records")]
    [InlineData("SM saved", "Del", "Delete Records")]
    [InlineData("FD saved", "Find", "Find Records")]
    [InlineData("FD saved", "Find2", "Find Records Back")]
    public void DatabaseCommands_FindExtractAndDeleteAsExcelDid(string macroSheet, string macro, string result)
    {
        // Excel 1.00 ran these on tests/Data/Database Input, a database D1:F8 with criteria H1:H2 (Qty >5)
        // (tests/Data/database-commands.txt and sort-commands.txt): DATA.FIND, DATA.FIND.NEXT and DATA.FIND.PREV from D1 and from E6, FD's
        // macros writing where each landed and what each gave into column M or N; EXTRACT into J1:K1; DATA.DELETE. The
        // runner leaves the sheet, its names and the selection as Excel did.
        string folder = macroSheet == "SM saved" ? "Sort Commands" : "Database Commands";
        var macros = Load($"Excel 1.00/{folder}/{macroSheet}");
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Database Input")));
        var excel = Load("Excel 1.00/Database Commands/" + result);
        new ExcelCalculator(sheet).Recalculate();
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run(macro));
        AssertSameCells(excel, sheet);

        static string Names(ExcelDocument document)
            => string.Join(" ", document.Names.Where(n => !n.Definition.IsEmpty).Select(n => n.Name + n.GetDefinitionText(document)).Order(StringComparer.Ordinal));

        Assert.Equal(Names(excel), Names(sheet));
        var window = excel.Windows[0];
        Assert.Equal(window.Selection, runner.Selection);
        Assert.Equal(new ExcelCellAddress(window.ActiveRow, window.ActiveColumn), runner.ActiveCell);
    }

    [Theory]
    [InlineData("Rows", "Sort Input", "Sort Whole Rows")]
    [InlineData("Cols", "Sort Input", "Sort Whole Columns")]
    [InlineData("FindOut", "Database Input", "Find From Outside")]
    [InlineData("ExtF", "Extract Formulas Input", "Extract Formulas")]
    [InlineData("ExtU", "Extract Unique Input", "Extract Unique")]
    [InlineData("Comp", "Computed Criteria Input", "Computed Criteria")]
    [InlineData("Paste", "Paste Operations Input", "Paste Operations")]
    [InlineData("Dates", "Format Blank Input", "Date Series")]
    [InlineData("Find", "Formula Find Input", "Formula Find")]
    [InlineData("Miss", "Database Input", "Not Found")]
    [InlineData("Open Commands/RM saved/Prev", "Database Input", "Find Back From Outside")]
    [InlineData("Open Commands/RM saved/Paste", "Paste Formulas Input", "Paste Onto Formulas")]
    [InlineData("Open Commands/RM saved/Dates", "Format Blank Input", "Date Series Steps")]
    [InlineData("Open Commands/RM saved/Areas", "Formula Find Input", "Formula Find Areas")]
    [InlineData("Open Commands/RM saved/ExtFmt", "Database Input", "Extract Formats")]
    [InlineData("Open Commands/RM saved/ExtCase", "Extract Case Input", "Extract Unique Case")]
    [InlineData("Open Commands/RM saved/Border", "Border Names Input", "Border And Names")]
    [InlineData("Last Commands/LM saved/Paste", "Paste Logical Input", "Paste Logical Values")]
    [InlineData("Last Commands/LM saved/Dates", "Format Blank Input", "Date Series Fractions")]
    [InlineData("Last Commands/LM saved/Border", "Format Blank Input", "Border Outline")]
    [InlineData("Last Commands/LM saved/Names", "Label Names Input", "Names From Labels")]
    [InlineData("Last Commands/LM saved/Goto1", "Format Blank Input", "Goto Visible")]
    [InlineData("Last Commands/LM saved/Goto2", "Format Blank Input", "Goto Far")]
    [InlineData("Last Commands/LM saved/Goto3", "Format Blank Input", "Goto Range")]
    [InlineData("Last Commands/LM saved/Goto4", "Format Blank Input", "Goto Union")]
    [InlineData("Last Commands/LM saved/Goto5", "Format Blank Input", "Goto Nothing")]
    [InlineData("Last Commands/LM saved/Goto6", "Format Blank Input", "Goto Further")]
    [InlineData("Last Commands/LM saved/Goto7", "Format Blank Input", "Goto Back")]
    [InlineData("Goto Commands/GM saved/Acc", "Accented Names Input", "Names Accented")]
    [InlineData("Goto Commands/GM saved/Txt1", "Goto Name Input", "Goto Name Text")]
    [InlineData("Goto Commands/GM saved/Txt2", "Goto Name Input", "Goto R1C1 Text")]
    [InlineData("Goto Commands/GM saved/Txt3", "Goto Name Input", "Goto A1 Text")]
    [InlineData("Goto Commands/GM saved/Txt4", "Goto Name Input", "Goto Unknown Text")]
    [InlineData("Goto Commands/GM saved/Txt5", "Goto Name Input", "Goto Relative Text")]
    [InlineData("Goto Commands/GM saved/SplitA", "Split Both Input", "Goto Split Far")]
    [InlineData("Goto Commands/GM saved/SplitB", "Split Both Input", "Goto Split Visible")]
    [InlineData("Goto Commands/GM saved/SplitC", "Split Both Input", "Goto Split Lower")]
    public void EdgeCommands_DoWhatExcelDid(string macro, string input, string result)
    {
        // Excel 1.00 ran QM's macros (tests/Data/edge-commands.txt), each on its own sheet, each writing what every step
        // gave and where the active cell was into column Z: SORT of whole rows, and of whole columns with their widths;
        // DATA.FIND from outside the database and NEXT out of find mode; EXTRACT of formulas onto filled cells and of
        // unique records; DATA.FIND and DATA.DELETE with a computed criterion; PASTE.SPECIAL's operations on text,
        // blanks and formulas; date series by days, weekdays, months and years; FORMULA.FIND every way; and searches
        // that find nothing. RM's macros (tests/Data/open-commands.txt) did the same for the cases those left open:
        // DATA.FIND.PREV from outside; PASTE.SPECIAL operations with blanks, onto formulas, logical values and errors,
        // and of everything with formats; date series from a time, by fractions, back, and from a Saturday;
        // FORMULA.FIND in three ranges; EXTRACT over formatted cells and of "b" and "B"; BORDER on borders, and
        // CREATE.NAMES with a corner label. LM's (tests/Data/last-commands.txt) finished them: copied TRUE, FALSE and
        // errors pasted with operations, date series by fractions below 0, BORDER's outline over edges given FALSE,
        // CREATE.NAMES of labels that are not names, and FORMULA.GOTO near and far, its scroll checked too. GM's
        // (tests/Data/goto-commands.txt) did CREATE.NAMES of accented labels and FORMULA.GOTO of text and in a split
        // window. The runner leaves each sheet, its names, widths and selection as Excel did.
        string folder = macro.Contains('/') ? macro[..macro.LastIndexOf('/')] : "Edge Commands/QM saved";
        macro = macro[(macro.LastIndexOf('/') + 1)..];
        var macros = Load("Excel 1.00/" + folder);
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", input)));
        var excel = Load($"Excel 1.00/{folder[..folder.IndexOf('/')]}/{result}");
        if (sheet.State.RecalculationState != ExcelRecalculationState.Clean)
        {
            new ExcelCalculator(sheet).Recalculate();
        }

        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run(macro));

        AssertSameCells(excel, sheet);

        static string Names(ExcelDocument document)
            => string.Join(" ", document.Names.Where(n => !n.Definition.IsEmpty).Select(n => n.Name + n.GetDefinitionText(document)).Order(StringComparer.Ordinal));

        Assert.Equal(Names(excel), Names(sheet));
        Assert.Equal(Convert.ToHexString(excel.State.RawData[0x042..0x242]), Convert.ToHexString(sheet.State.RawData[0x042..0x242]));
        var window = excel.Windows[0];
        Assert.Equal(window.Selection, runner.Selection);
        Assert.Equal(new ExcelCellAddress(window.ActiveRow, window.ActiveColumn), runner.ActiveCell);
        if (result.StartsWith("Goto", StringComparison.Ordinal))
        {
            var ours = sheet.Windows[0];
            Assert.Equal(
                (window.TopRow, window.BottomRow, window.LeftColumn, window.RightColumn, window.LastWholeColumn, window.TopRowLowerPanes, window.LeftColumnRightPanes),
                (ours.TopRow, ours.BottomRow, ours.LeftColumn, ours.RightColumn, ours.LastWholeColumn, ours.TopRowLowerPanes, ours.LeftColumnRightPanes));
            Assert.Equal(
                (window.GetPatternPhase(0), window.GetPatternPhase(1), window.GetPatternPhase(2), window.GetPatternPhase(3)),
                (ours.GetPatternPhase(0), ours.GetPatternPhase(1), ours.GetPatternPhase(2), ours.GetPatternPhase(3)));
        }
    }

    [Fact]
    public void TableCommand_BuildsTheTablesExcelDid()
    {
        // Excel 1.00's TABLE made the four tables in Tables (tests/Data/tables-1.00.txt): column input only, row input
        // only, both, and a column input holding a formula. With their cells emptied, the runner's TABLE makes the same
        // records, but for the bytes Excel leaves over from memory (spec §12.6), and the same results.
        var excel = Load("Excel 1.00/Tables");
        var sheet = Load("Excel 1.00/Tables");
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        string[] steps = ["=SELECT(!$D$10:$J$16)", "=TABLE(,!$X$1)", "=SELECT(!$D$20:$H$23)", "=TABLE(!$X$2,)", "=SELECT(!$D$30:$G$33)", "=TABLE(!$X$2,!$X$1)", "=SELECT(!$D$40:$E$42)", "=TABLE(,!$X$5)", "=RETURN()"];
        for (int i = 0; i < steps.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(steps[i], macros));
        }

        var tables = new List<(int Row, int Column)>();
        foreach (var entry in sheet.Cells.NonEmptyCells)
        {
            if (entry.GetCell().Formula is { IsTable: true })
            {
                tables.Add((entry.Row, entry.Column));
            }
        }

        Assert.NotEmpty(tables);
        foreach (var (row, column) in tables)
        {
            sheet.Cells[row, column].Clear();
        }

        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run("Go"));
        foreach (var (row, column) in tables)
        {
            var ours = sheet.Cells[row, column].Formula!;
            var theirs = excel.Cells[row, column].Formula!;
            Assert.True(ours.IsTable);
            byte[] expected = theirs.Fixups.ToArray(), actual = ours.Fixups.ToArray();
            if (expected.Length > 3)
            {
                // The two list pointers (bytes 6–8, and 12–13 with bits 5–0 of byte 14) and, without a second input,
                // bytes 15–17 are left over from memory; Excel saved these tables with the pointers it had just made.
                expected.AsSpan(3 + 6, 3).Clear();
                expected[3 + 12] = expected[3 + 13] = 0xFF;
                expected[3 + 14] &= 0xC0;
                if ((expected[3 + 14] & 0x80) == 0)
                {
                    expected.AsSpan(3 + 15).Clear();
                }
            }

            Assert.Equal(Convert.ToHexString(expected), Convert.ToHexString(actual));

            // Row 16's input is D16, =1/0, which Excel saved without recalculating it (0; calc-differences.txt), while the
            // runner recalculates it first.
            if (row != 15)
            {
                Assert.Equal($"{new ExcelCellAddress(row, column)} {theirs.Result}", $"{new ExcelCellAddress(row, column)} {ours.Result}");
            }
        }
    }

    // The texts Excel entered with FORMULA in the typed-entry experiments, by sheet.
    private static readonly Dictionary<string, string> s_typedEntries = new()
    {
        ["Typed Formats"] = "1/31/84 12:00|12:00|12:00 PM|12:00:30|12:00:30 AM|1-Jan-84|1-Jan|Jan-84|1/31/84|1/31/84 12:00:30|1/31/84 3:00 PM|31-Jan-84 12:00",
        ["Typed Entries"] = "Jan 31, 1984|January 31, 1984|Jan 31 1984|31 Jan 1984|Jan 31|Jan 1984|31-January-1984|1/31/1984|1/31|$5|$1,234.50|-$5|($5)|(5)|12%|12.5%|0.5%|1,234|1,234.5|1E3|1.5E+3|+5|5-|.5| 12 |3 PM|12:00:30.5|1/31/84 12:00 AM|true|#n/a|$12%|1,23",
        ["Typed Entries 2"] = "$5.00|$5.5|$.5|$5.|12.0%|12.%|1.5E1%|$-5|-(5)|5%%|1,234%|$1,234|$1E3|Feb 29, 1984|Feb 30, 1984|Jan 31, 84|jan 31, 1984|Janu 31, 1984|Jax 1984|Jan, 1984|Dec 99|Jan 1|January 84|31 Jan|Jan 31,1984|Jan  31, 1984|1,234.|- 5|$ 5|5 %|1-1-84|Jan-31-84",
    };

    [Theory]
    [InlineData("Typed Formats", "1.00")]
    [InlineData("Typed Entries", "1.00")]
    [InlineData("Typed Entries 2", "1.00")]
    [InlineData("Typed Formats", "1.01")]
    [InlineData("Typed Entries", "1.01")]
    [InlineData("Typed Entries 2", "1.01")]
    [InlineData("Typed Formats", "1.03")]
    [InlineData("Typed Entries", "1.03")]
    [InlineData("Typed Entries 2", "1.03")]
    [InlineData("Typed Formats", "1.5")]
    [InlineData("Typed Entries", "1.5")]
    [InlineData("Typed Entries 2", "1.5")]
    public void FormulaCommand_GivesTypedEntriesTheirFormats(string name, string release)
    {
        // Each release entered each text with FORMULA into column E of tests/Data/<name> Input (Open Commands in 1.00):
        // Typed Formats dates and times, Typed Entries written dates, currency, percentages, commas, signs and the like.
        // A date gets the built-in format of the form it was typed in, a time h:mm or h:mm:ss with AM/PM when typed with
        // it, a date with a time m/d/yy h:mm, a currency amount and a percentage their formats; 1.03 gives two numbers
        // m/d/yy and 1.5 d-mmm, and the French 1.01 keeps `true` as text (docs/Calculation.md). The runner enters each
        // the same.
        string[] texts = s_typedEntries[name].Split('|');
        var version = release switch { "1.00" => ExcelVersion.Excel100, "1.01" => ExcelVersion.Excel101, "1.03" => ExcelVersion.Excel103, _ => ExcelVersion.Excel150 };
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < texts.Length; i++)
        {
            macros.Cells[2 * i, 0].SetFormula(ExcelFormula.Parse($"=SELECT(!$E${i + 1})", macros));
            macros.Cells[2 * i + 1, 0].SetFormula(ExcelFormula.Parse($"=FORMULA(\"{texts[i]}\")", macros));
        }

        macros.Cells[2 * texts.Length, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", name + " Input")));
        var excel = Load(release == "1.00" ? "Excel 1.00/Open Commands/" + name : $"Excel {release}/{name} {release}");
        new ExcelCalculator(sheet, version).RecalculateOpened();

        // Excel's clock read December 2026, the year `31 Jan` falls in.
        var runner = new ExcelMacroRunner(macros, version) { MacroError = TestData.Continue, ActiveDocument = sheet, TimeProvider = new FixedClock(new DateTime(2026, 12, 3)) };
        Assert.True(runner.Run("Go"));
        AssertSameCells(excel, sheet);
    }

    [Fact]
    public void TableWithOneArgument_TakesWhateverWasLeftOnTheStack()
    {
        // Excel 1.00's TABLE(!$Y$7) leaves its second input slot as an earlier procedure left it (4b.05; Excel bugs):
        // as the first TABLE of a run it made no table, and after TABLE(!$Y$7,!$X$5) it took W479 as a column input
        // (TM saved, tests/Data/last-commands.txt). The runner, which cannot know that slot, does not carry it out.
        Assert.DoesNotContain(Load("Excel 1.00/Last Commands/Table One Argument First").Cells.NonEmptyCells, e => e.GetCell().Formula is { IsTable: true });
        var after = Load("Excel 1.00/Last Commands/Table One Argument After");
        var second = after.Cells["E21"].Formula!;
        Assert.Equal((ExcelCellAddress.Parse("Y7"), ExcelCellAddress.Parse("W479")), (second.TableInputs!.Value.RowInput!.Value, second.TableInputs.Value.ColumnInput!.Value));

        var runner = new ExcelMacroRunner(Load("Excel 1.00/Last Commands/TM saved")) { MacroError = TestData.Continue, ActiveDocument = ExcelDocument.CreateWorksheet() };
        Assert.False(runner.Run("T1"));
    }

    [Theory]
    [InlineData("Far", "Frozen Panes Input", "Goto Frozen Far")]
    [InlineData("Near", "Frozen Panes Input", "Goto Frozen Near")]
    [InlineData("Inside", "Frozen Panes Input", "Goto Frozen Inside")]
    [InlineData("Back", "Frozen Panes Input", "Goto Frozen Back")]
    [InlineData("Far", "Split 1.5 Input", "Goto Split Far 1.5")]
    [InlineData("Back", "Split 1.5 Input", "Goto Split Back 1.5")]
    [InlineData("Far", "Blank 1.5 Input", "Goto Far 1.5")]
    [InlineData("Back", "Blank 1.5 Input", "Goto Back 1.5")]
    public void FormulaGoto_ScrollsAsExcel15Did(string macro, string input, string result)
    {
        // Excel 1.5 ran FZM's FORMULA.GOTOs (to Z100, A1, E9, and Z100 then D6; tests/Data/goto-frozen.txt) on Frozen
        // Panes, whose lower-right pane is active, on a split window and on a new one. The runner selects and scrolls
        // the same pane by the same rows, columns and pattern phases.
        var macros = Load("Excel 1.5/Goto Frozen/FZM saved");
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", input)));
        var excel = Load("Excel 1.5/Goto Frozen/" + result);
        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel150) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run(macro));
        var (window, ours) = (excel.Windows[0], sheet.Windows[0]);
        Assert.Equal(window.Selection, runner.Selection);
        Assert.Equal(new ExcelCellAddress(window.ActiveRow, window.ActiveColumn), runner.ActiveCell);
        Assert.Equal(
            (window.TopRow, window.BottomRow, window.LeftColumn, window.RightColumn, window.LastWholeColumn),
            (ours.TopRow, ours.BottomRow, ours.LeftColumn, ours.RightColumn, ours.LastWholeColumn));
        Assert.Equal(
            (window.TopRowLowerPanes, window.BottomRowLowerPanes, window.LeftColumnRightPanes, window.RightColumnRightPanes, window.LastWholeColumnRightPanes),
            (ours.TopRowLowerPanes, ours.BottomRowLowerPanes, ours.LeftColumnRightPanes, ours.RightColumnRightPanes, ours.LastWholeColumnRightPanes));
        Assert.Equal(
            (window.GetPatternPhase(0), window.GetPatternPhase(1), window.GetPatternPhase(2), window.GetPatternPhase(3)),
            (ours.GetPatternPhase(0), ours.GetPatternPhase(1), ours.GetPatternPhase(2), ours.GetPatternPhase(3)));
    }

    // The inputs of the recalculation experiments (tests/Data/recalculation.txt).
    public static TheoryData<string> RecalculationInputs()
        => new(File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "recalculation.txt")).Where(l => l.StartsWith("## ", StringComparison.Ordinal)).Select(l => l[3..]));

    [Theory]
    [MemberData(nameof(RecalculationInputs))]
    public void Recalculation_RecalculatesWhatExcelDid(string input)
    {
        // Excel 1.00 opened each input and changed its cells (tests/Data/recalculation.txt): it recalculated, for each
        // changed cell some formula refers to, the formulas that refer to its row from another column and those in its
        // column that refer to it, and their dependents in turn, and left every other formula's stored result, even a
        // wrong one, as it was; PRECISION recalculated everything, the other settings and formats nothing. Run in turn,
        // each command gives what Excel's gave and each file saved holds Excel's values.
        var lines = File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "recalculation.txt"))
            .SkipWhile(l => l != "## " + input).Skip(1).TakeWhile(l => !l.StartsWith("## ", StringComparison.Ordinal))
            .Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).ToArray();
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        var rows = new int[lines.Length];
        int row = 0;
        for (int i = 0; i < lines.Length; i++)
        {
            rows[i] = row;
            if (lines[i][0].Length > 0)
            {
                macros.Cells[row++, 0].SetFormula(ExcelFormula.Parse(lines[i][0], macros));
            }

            if (lines[i] is [_, _, { Length: > 0 } sample])
            {
                macros.Cells[row++, 0].SetFormula(ExcelFormula.Parse($"=SAVE.AS(\"Test:{sample}\")", macros));
            }
        }

        macros.Cells[row, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Recalculation", input)));

        // Precision is Excel's setting, not the sheet's: PX2 and PY2 opened with it as PX1 and PY1 left it, which had Excel
        // recalculate them.
        if (File.ReadLines(Path.Combine(AppContext.BaseDirectory, "Data", "recalculation.txt")).SkipWhile(l => l != "## " + input).Skip(1).TakeWhile(l => l.StartsWith('#'))
            .Any(l => l.StartsWith("# Opened with precision as displayed", StringComparison.Ordinal)))
        {
            sheet.State.FullPrecision = false;
        }

        new ExcelCalculator(sheet).RecalculateOpened();
        var saved = new Dictionary<string, byte[]>();
        var runner = new ExcelMacroRunner(macros)
        {
            MacroError = TestData.Continue,
            ActiveDocument = sheet,
            WriteFile = (name, bytes) => { saved[name] = bytes; return true; },
        };
        runner.Windows.AddRange(["Test:" + input, "Driver"]);
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < lines.Length; i++)
        {
            if (lines[i][0].Length > 0 && lines[i][1].Length > 0)
            {
                Assert.Equal($"{lines[i][0]} {lines[i][1]}", $"{lines[i][0]} {runner.GetMacroValue(new ExcelCellAddress(rows[i], 0))}");
            }
        }

        // NOW read the emulated Mac's clock: it matches when both were recalculated, or neither, keeping the input's 0.
        foreach (var sample in lines.Where(line => line.Length > 2).Select(line => line[2]))
        {
            var (excel, ours) = (Load("Excel 1.00/Recalculation/" + sample), ExcelDocument.Read(saved["Test:" + sample]));
            bool Now(int row, int column) => excel.Cells.Find(row, column)?.Formula?.ToText(excel).Contains("NOW()", StringComparison.Ordinal) == true;
            AssertSameCells(excel, ours, Now);
            foreach (var cell in excel.Cells.NonEmptyCells.Where(cell => Now(cell.Row, cell.Column)))
            {
                Assert.Equal((sample, cell.Row, cell.Column, excel.Cells[cell.Row, cell.Column].Value.Number == 0), (sample, cell.Row, cell.Column, ours.Cells[cell.Row, cell.Column].Value.Number == 0));
            }
        }
    }

    [Theory]
    [InlineData("window-commands.txt", "V")]
    [InlineData("window-select.txt", "S")]
    [InlineData("window-full.txt", "F")]
    [InlineData("window-zoom.txt", "Z")]
    [InlineData("window-new.txt", "N")]
    [InlineData("window-display.txt", "P")]
    [InlineData("window-message.txt", "M")]
    public void WindowCommands_DoWhatExcelDid(string list, string title)
    {
        // Excel 1.00's Driver ran the window commands on Window V Input (tests/Data/window-*.txt), saving it after most
        // (Window Commands): VLINE, HLINE, VPAGE and HPAGE either way, VSCROLL and HSCROLL inside and outside 0 to 1,
        // SHOW.ACTIVE.CELL, SELECT.LAST.CELL, SHOW.CLIPBOARD and CLOSE (V); SELECT of rows and columns out of view by wide
        // and narrow columns, and SHOW.ACTIVE.CELL after scrolling away (S); FULL either way and left out, on a sized and
        // moved window and on a second sheet (F), and scrolling a zoomed window (Z); NEW.WINDOW, ACTIVATE of numbered
        // windows and CLOSE of one of several (N). Run in turn on a 512-pixel Mac Plus, each command gives what Excel's
        // gave and each file saved holds the windows Excel's did: their places, rows, columns, row headings, pattern
        // phases and selections.
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Window V Input")));
        RunWindowList(list, sheet, title, sample => sample);
    }

    [Theory]
    [InlineData("Render Split Both", 0, "QA")]
    [InlineData("Render Split Both", 1, "QB")]
    [InlineData("Render Split Both", 2, "QC")]
    [InlineData("Render Split Both", 3, "QD")]
    [InlineData("Render Split H", 2, "QH")]
    [InlineData("Render Split V", 1, "QV")]
    public void SplitWindowCommands_ScrollTheActivePane(string input, int pane, string title)
    {
        // Excel 1.00's Driver ran tests/Data/window-split.txt on windows Excel split by dragging, saved with each pane
        // active (Window Commands, Q): lines, pages, VSCROLL, HSCROLL, FORMULA.GOTO, SELECT, SHOW.ACTIVE.CELL and
        // SELECT.LAST.CELL scroll the active pane, the pane beside it by the rows and the one above or below it by the
        // columns, and every pane's rows and columns, and the row headings, are worked out again after each.
        var sheet = Load("Excel 1.00/" + input);
        sheet.Windows[0].ActivePane = (byte)pane;
        RunWindowList("window-split.txt", sheet, title, sample => title + sample);
    }

    // Runs a window-*.txt list on a sheet titled Test:<title> in front of Driver and Worksheet1 on a 512-pixel Mac Plus:
    // each command gives what Excel's gave and each file saved holds the windows Excel's did, their places, rows,
    // columns, row headings, pattern phases and selections.
    private static void RunWindowList(string list, ExcelDocument sheet, string title, Func<string, string> sampleName)
    {
        var lines = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Data", list)).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).ToArray();
        const string Windows = "=COLUMNS(WINDOWS())&\":\"&IF(COLUMNS(WINDOWS())>0,INDEX(WINDOWS(),1),\"\")&\"|\"&IF(COLUMNS(WINDOWS())>1,INDEX(WINDOWS(),2),\"\")&\"|\"&IF(COLUMNS(WINDOWS())>2,INDEX(WINDOWS(),3),\"\")&\"|\"&IF(COLUMNS(WINDOWS())>3,INDEX(WINDOWS(),4),\"\")&\"|\"&IF(COLUMNS(WINDOWS())>4,INDEX(WINDOWS(),5),\"\")&\"|\"&IF(COLUMNS(WINDOWS())>5,INDEX(WINDOWS(),6),\"\")";
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        var rows = new int[lines.Length];
        int row = 0;
        for (int i = 0; i < lines.Length; i++)
        {
            var (command, sample) = (lines[i][0], lines[i][2]);
            rows[i] = row;
            macros.Cells[row++, 0].SetFormula(ExcelFormula.Parse(command == "=WINDOWS" ? Windows : command, macros));
            if (sample.Length > 0)
            {
                macros.Cells[row++, 0].SetFormula(ExcelFormula.Parse($"=SAVE.AS(\"Test:{sampleName(sample)}\")", macros));
            }
        }

        macros.Cells[row, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var worksheet1 = ExcelDocument.CreateWorksheet();
        var saved = new Dictionary<string, byte[]>();
        var runner = new ExcelMacroRunner(macros)
        {
            MacroError = TestData.Continue,
            ActiveDocument = sheet,
            DocumentResolver = name => name == "Worksheet1" ? worksheet1 : null,
            WriteFile = (name, bytes) => { saved[name] = bytes; return true; },
        };
        runner.Mac.ScreenWidth = 512;
        runner.Mac.ScreenHeight = 305;
        runner.Windows.AddRange(["Test:" + title, "Driver", "Worksheet1"]);
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < lines.Length; i++)
        {
            Assert.Equal($"{lines[i][0]} {lines[i][1]}", $"{lines[i][0]} {runner.GetMacroValue(new ExcelCellAddress(rows[i], 0))}");
        }

        foreach (var sample in lines.Select(line => line[2]).Where(sample => sample.Length > 0).Select(sampleName))
        {
            var (excel, ours) = (Load("Excel 1.00/Window Commands/" + sample), ExcelDocument.Read(saved["Test:" + sample]));
            Assert.Equal((sample, excel.Windows.Count), (sample, ours.Windows.Count));
            for (int i = 0; i < excel.Windows.Count; i++)
            {
                Assert.Equal(WindowFacts(sample, i, excel.Windows[i]), WindowFacts(sample, i, ours.Windows[i]));
            }
        }
    }

    // What the window commands set in a window's record, labelled with the sample and window.
    private static string WindowFacts(string sample, int index, ExcelWindow window)
        => $"{sample} window {index}: at {window.Top},{window.Left},{window.Bottom},{window.Right}; rows {window.TopRow}-{window.BottomRow}, "
            + $"columns {window.LeftColumn}-{window.RightColumn} whole to {window.LastWholeColumn}, headings {window.RowHeadingWidth}; "
            + $"lower rows {window.TopRowLowerPanes}-{window.BottomRowLowerPanes}, right columns {window.LeftColumnRightPanes}-{window.RightColumnRightPanes} "
            + $"whole to {window.LastWholeColumnRightPanes}; phases {window.GetPatternPhase(0)}{window.GetPatternPhase(1)}{window.GetPatternPhase(2)}{window.GetPatternPhase(3)}; "
            + $"selection {string.Join(",", window.Selection)} at {window.ActiveRow},{window.ActiveColumn}; pane {window.ActivePane}";

    [Fact]
    public void Message_TakesItsLineFromTheWorkspace()
    {
        // Excel 1.5's Driver asked GET.WORKSPACE(14) on a Mac Plus before MESSAGE(TRUE,"Hello"), while its line showed and
        // after MESSAGE(FALSE) took it away, and saved the sheet (Window Message 1.5): 305, 288 and 305 pixels.
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        string[] steps = ["=GET.WORKSPACE(14)", "=MESSAGE(TRUE,\"Hello\")", "=GET.WORKSPACE(14)", "=MESSAGE(FALSE)", "=GET.WORKSPACE(14)", "=RETURN()"];
        for (int i = 0; i < steps.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(steps[i], macros, ExcelVersion.Excel150));
        }

        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel150) { MacroError = TestData.Continue, ActiveDocument = Load("Excel 1.5/Window Message 1.5") };
        runner.Mac.ScreenWidth = 512;
        runner.Mac.ScreenHeight = 305;
        runner.Windows.Add("Test:WM");
        Assert.True(runner.Run("Go"));
        Assert.Equal(["305", "TRUE", "288", "TRUE", "305"], Enumerable.Range(0, 5).Select(row => runner.GetMacroValue(new ExcelCellAddress(row, 0)).ToString()));
    }

    [Fact]
    public void WindowCommands_ActivateAsExcelDid()
    {
        // Excel 1.00's Driver made a second window on W, saved W as W01 and went through the windows (Window Commands, W):
        // ACTIVATE.NEXT sends the front window to the back, ACTIVATE.PREV brings the back one to the front, and ACTIVATE of
        // a title with a volume gives #VALUE!, as the name ends at the first colon. WINDOWS() after each is what Excel's
        // gave; the runner holds W01's two windows as two documents.
        (string Command, string Result, string Windows)[] steps =
        [
            ("=ACTIVATE.NEXT()", "TRUE", "4:Test:W01:1|Driver|Worksheet1|Test:W01:2||"),
            ("=ACTIVATE.NEXT()", "TRUE", "4:Driver|Worksheet1|Test:W01:2|Test:W01:1||"),
            ("=ACTIVATE.NEXT()", "TRUE", "4:Worksheet1|Test:W01:2|Test:W01:1|Driver||"),
            ("=ACTIVATE.NEXT()", "TRUE", "4:Test:W01:2|Test:W01:1|Driver|Worksheet1||"),
            ("=ACTIVATE.PREV()", "TRUE", "4:Worksheet1|Test:W01:2|Test:W01:1|Driver||"),
            ("=ACTIVATE.PREV()", "TRUE", "4:Driver|Worksheet1|Test:W01:2|Test:W01:1||"),
            ("=ACTIVATE(\"Nope\")", "#VALUE!", "4:Driver|Worksheet1|Test:W01:2|Test:W01:1||"),
            ("=ACTIVATE(\"Test:W01:2\")", "#VALUE!", "4:Driver|Worksheet1|Test:W01:2|Test:W01:1||"),
            ("=ACTIVATE(\"test:w01:1\")", "#VALUE!", "4:Driver|Worksheet1|Test:W01:2|Test:W01:1||"),
            ("=ACTIVATE(\"Test:W01\")", "#VALUE!", "4:Driver|Worksheet1|Test:W01:2|Test:W01:1||"),
        ];
        string[] titles = ["Test:W01:2", "Test:W01:1", "Driver", "Worksheet1"];
        var documents = titles.ToDictionary(title => title, _ => ExcelDocument.CreateWorksheet());
        var lines = steps.SelectMany(step => new[] { new[] { step.Command, step.Result }, ["=WINDOWS", step.Windows] }).ToArray();
        var runner = RunWindowCommands(documents[titles[0]], "W01:2", lines, title => documents.GetValueOrDefault(title));
        Assert.Same(documents["Driver"], runner.ActiveDocument);

        // ACTIVATE of a title without a volume brings its window to the front.
        runner = RunWindowCommands(documents[titles[0]], "W01:2", [["=ACTIVATE(\"Worksheet1\")", "TRUE"], ["=ACTIVATE(\"Driver:1\")", "TRUE"], ["=ACTIVATE(\"Driver:0\")", "#VALUE!"]], title => documents.GetValueOrDefault(title));
        Assert.Equal(["Driver", "Worksheet1", "Test:W01:2", "Test:W01:1"], runner.Windows);
    }

    [Fact]
    public void NewWindow_OpensInFrontInsetFromTheFirst()
    {
        // Excel 1.00's NEW.WINDOW on W (Window Commands, W saved holds what each step gave): the new window, titled
        // Test:W:2, came in front of the first, now Test:W:1, and SAVE.AS saved both, front to back. The new one's
        // contents start 12 pixels lower and 8 further right, its bottom right corner where the first's is.
        var document = Load("Excel 1.00/Window Commands/New Window");
        Assert.Equal(2, document.Windows.Count);
        var (front, first) = (document.Windows[0], document.Windows[1]);
        Assert.Equal((first.Top + 12, first.Left + 8, first.Bottom, first.Right), (front.Top, front.Left, front.Bottom, front.Right));
        Assert.Equal(0, document.State.WindowCounter);
        Assert.Equal("4:Test:W:2|Test:W:1|Driver|Worksheet1||", Load("Excel 1.00/Window Commands/W saved").Cells[6, 0].Value.ToString());
    }

    // Runs window-commands.txt's lines on a sheet titled Test:<title> in front of Driver and Worksheet1 (or of W01's
    // other window, Driver and Worksheet1, given the documents behind those titles), each giving what Excel's gave.
    private static ExcelMacroRunner RunWindowCommands(ExcelDocument sheet, string title, string[][] lines, Func<string, ExcelDocument?>? documents = null)
    {
        const string Windows = "=COLUMNS(WINDOWS())&\":\"&IF(COLUMNS(WINDOWS())>0,INDEX(WINDOWS(),1),\"\")&\"|\"&IF(COLUMNS(WINDOWS())>1,INDEX(WINDOWS(),2),\"\")&\"|\"&IF(COLUMNS(WINDOWS())>2,INDEX(WINDOWS(),3),\"\")&\"|\"&IF(COLUMNS(WINDOWS())>3,INDEX(WINDOWS(),4),\"\")&\"|\"&IF(COLUMNS(WINDOWS())>4,INDEX(WINDOWS(),5),\"\")&\"|\"&IF(COLUMNS(WINDOWS())>5,INDEX(WINDOWS(),6),\"\")";
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < lines.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(lines[i][0] == "=WINDOWS" ? Windows : lines[i][0], macros));
        }

        macros.Cells[lines.Length, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet, DocumentResolver = documents };
        runner.Windows.AddRange(documents is null ? ["Test:" + title, "Driver", "Worksheet1"] : ["Test:" + title, "Test:W01:1", "Driver", "Worksheet1"]);
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < lines.Length; i++)
        {
            Assert.Equal($"{lines[i][0]} {lines[i][1]}", $"{lines[i][0]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        return runner;
    }

    [Fact]
    public void FileCommands_DoWhatExcelDid()
    {
        // Excel 1.00's Driver ran NEW, SAVE.AS (normal and SYLK), CLOSE, OPEN, SAVE, OPEN.LINKS and FILE.DELETE on R,
        // with WINDOWS() after each (tests/Data/file-commands.txt): each command gives what Excel's gave, and the files
        // written are what Excel wrote (File Commands).
        var lines = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Data", "file-commands.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).ToArray();
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < lines.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(lines[i][0], macros));
        }

        macros.Cells[lines.Length, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var disk = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase)
        {
            ["Test:F1 saved"] = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "File F1 Input")),
            ["Test:F2 saved"] = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "File F2 Input")),
        };
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "File R Input")));
        var runner = new ExcelMacroRunner(macros)
        {
            MacroError = TestData.Continue,
            ActiveDocument = sheet,
            DocumentResolver = name => disk.TryGetValue(name, out var bytes) ? ExcelDocument.Read(bytes) : null,
            WriteFile = (name, bytes) => { disk[name] = bytes; return true; },
            DeleteFile = name => disk.Remove(name),
        };
        runner.Windows.AddRange(["Test:R", "Driver", "Worksheet1"]);
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < lines.Length; i++)
        {
            Assert.Equal($"{lines[i][0]} {lines[i][1]}", $"{lines[i][0]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        Assert.False(disk.ContainsKey("Test:N2"));
        var saved = ExcelDocument.Read(disk["Test:F1 saved"]);
        AssertSameCells(Load("Excel 1.00/File Commands/Opened And Saved"), saved);
        var created = ExcelDocument.Read(disk["Test:N1"]);
        AssertSameCells(Load("Excel 1.00/File Commands/New Worksheet"), created);
        Assert.Equal(Convert.ToHexString(Load("Excel 1.00/File Commands/New Worksheet").State.RawData[0x042..0x256]), Convert.ToHexString(created.State.RawData[0x042..0x256]));
    }

    [Fact]
    public void FormulaGoto_OnAnotherDocumentMakesItActive()
    {
        // Excel 1.00 ran GM's Other on OS (Goto Commands): FORMULA.GOTO('Test:OT saved'!$Z$100), FORMULA of its result
        // and SAVE. OT came to the front, went to Z100, took TRUE there and was saved.
        var macros = Load("Excel 1.00/Goto Commands/GM saved");
        var source = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Format Blank Input")));
        var target = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Format Blank Input")));
        byte[]? written = null;
        var runner = new ExcelMacroRunner(macros)
        {
            MacroError = TestData.Continue,
            ActiveDocument = source,
            DocumentResolver = name => name == "Test:OT saved" ? target : null,
            WriteFile = (name, bytes) => { written = name == "Test:OT saved" ? bytes : written; return true; },
        };
        runner.Windows.AddRange(["Test:OS", "Test:OT saved", "Test:GM saved", "Driver", "Worksheet1"]);
        Assert.True(runner.Run("Other"));
        Assert.Same(target, runner.ActiveDocument);
        Assert.Equal("Test:OT saved", runner.Windows[0]);
        var excel = Load("Excel 1.00/Goto Commands/Goto Other Target");
        AssertSameCells(excel, ExcelDocument.Read(written!));
        var (window, ours) = (excel.Windows[0], ExcelDocument.Read(written!).Windows[0]);
        Assert.Equal((window.TopRow, window.LeftColumn, window.ActiveRow, window.ActiveColumn, window.GetPatternPhase(0)), (ours.TopRow, ours.LeftColumn, ours.ActiveRow, ours.ActiveColumn, ours.GetPatternPhase(0)));
    }

    [Theory]
    [InlineData("a", "\"'Test:GSa'!R100C26\"", "TRUE", "GSa")]
    [InlineData("b", "\"'Test:GTb'!Rng\"", "TRUE", "GTb")]
    [InlineData("c", "\"'Test:GSc'!Rng\"", "TRUE", "GSc")]
    [InlineData("d", "\"'Test:GSd'!R[2]C[1]\"", "TRUE", "GSd")]
    [InlineData("e", "\"GSe!R1C1\"", "#REF!", "GTe")]
    [InlineData("f", "\"'Test:Nope'!R1C1\"", "#REF!", "GTf")]
    [InlineData("g", "\"'Test:GSg'!$A$1\"", "#REF!", "GTg")]
    [InlineData("h", "\"!R3C3\"", "#REF!", "GTh")]
    [InlineData("i", "\"'Test:GSi'!R1C1:R60C3\"", "TRUE", "GSi")]
    [InlineData("j", "!$A$1:$Z$100", "TRUE", "GTj")]
    [InlineData("k", "\"R2C2,R40C5\"", "TRUE", "GTk")]
    [InlineData("l", "\"Test:GSl!R1C1\"", "#REF!", "GTl")]
    [InlineData("m", "\"'Test:GTm'!R[2]C[1]\"", "TRUE", "GTm")]
    [InlineData("n", "\"'Test:GSn'!R1C1:R3C60\"", "TRUE", "GSn")]
    [InlineData("o", "\"Nope\"", "#REF!", "GTo")]
    [InlineData("p", "\"$A$1\"", "#REF!", "GTp")]
    [InlineData("q", "\"'Test:GSq'!Nope\"", "#REF!", "GTq")]
    [InlineData("r", "!$Z$100:$AD$200", "TRUE", "GTr")]
    [InlineData("s", "\"'Test:GSs'!R100C26:R200C30\"", "TRUE", "GSs")]
    [InlineData("t", "\"'Test:GSt'!R100C26\"", "TRUE", "GSt")]
    public void FormulaGoto_ReadsTextAndLargeAreasAsExcelDid(string name, string target, string result, string front)
    {
        // Excel 1.00 (Goto Commands/Text): on GS, a name Rng for J50 and E5 selected; then OPEN of GT, Rng there for Z100
        // and C3 selected, and FORMULA.GOTO of the target from GT, then SAVE of the front document. Text names an open
        // document before "!", quoted when it is not a plain name, and an R1C1 reference or a name on it; relative
        // parts count from the front document's active cell. Anything else gives #REF! and changes nothing. An area
        // larger than the window shows from its top left.
        var (source, other) = (CreateGotoSheet(new ExcelCellAddress(4, 4), "=$J$50"), CreateGotoSheet(new ExcelCellAddress(2, 2), "=$Z$100"));
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        macros.Cells[0, 0].SetFormula(ExcelFormula.Parse($"=FORMULA.GOTO({target})", macros));
        macros.Cells[1, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var (sourceTitle, otherTitle) = ("Test:GS" + name, "Test:GT" + name);
        var runner = new ExcelMacroRunner(macros)
        {
            MacroError = TestData.Continue,
            ActiveDocument = other,
            DocumentResolver = title => title == sourceTitle ? source : title == otherTitle ? other : null,
        };
        runner.Windows.AddRange([otherTitle, sourceTitle, "Driver", "Worksheet1"]);
        Assert.True(runner.Run("Go"));
        Assert.Equal(result, runner.GetMacroValue(new ExcelCellAddress(0, 0)).ToString());
        Assert.Equal("Test:" + front, runner.Windows[0]);
        Assert.Same(front.StartsWith("GS", StringComparison.Ordinal) ? source : other, runner.ActiveDocument);

        var excel = Load("Excel 1.00/Goto Commands/Text/" + front).Windows[0];
        var ours = runner.ActiveDocument!.Windows[0];
        Assert.Equal(excel.Selection, runner.Selection);
        Assert.Equal(new ExcelCellAddress(excel.ActiveRow, excel.ActiveColumn), runner.ActiveCell);
        Assert.Equal(
            (excel.TopRow, excel.BottomRow, excel.LeftColumn, excel.RightColumn, excel.LastWholeColumn, excel.GetPatternPhase(0), excel.GetPatternPhase(1), excel.GetPatternPhase(2)),
            (ours.TopRow, ours.BottomRow, ours.LeftColumn, ours.RightColumn, ours.LastWholeColumn, ours.GetPatternPhase(0), ours.GetPatternPhase(1), ours.GetPatternPhase(2)));
    }

    // A blank sheet with a cell selected and a name Rng.
    private static ExcelDocument CreateGotoSheet(ExcelCellAddress active, string rng)
    {
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Format Blank Input")));
        var name = new ExcelDefinedName("Rng");
        name.SetDefinition(rng, default, sheet);
        sheet.Names.Add(name);
        var window = sheet.Windows[0];
        (window.ActiveRow, window.ActiveColumn) = ((ushort)active.Row, (byte)active.Column);
        window.Selection.Clear();
        window.Selection.Add(new ExcelRange(active.Row, active.Column, active.Row, active.Column));
        return sheet;
    }

    [Fact]
    public void ExportText_IsWhatExcelSavedAsText()
    {
        // Excel 1.00's SAVE.AS of Save As Source with type 3 (tests/Data/Excel Exports/Save As Text): each row's values as
        // displayed, tab-separated to the last column used, rows ending in carriage returns but the last.
        var buffer = new System.Buffers.ArrayBufferWriter<byte>();
        Load("Excel 1.00/File Commands/Save As Source").ExportText(buffer);
        Assert.Equal(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", "Save As Text")), buffer.WrittenSpan.ToArray());
    }

    [Theory]
    [InlineData("Excel 1.00", "Text Width")]
    [InlineData("Excel 1.5", "Text Width 1.5")]
    public void ExportText_FitsEachCellToItsColumn(string release, string export)
    {
        // Excel 1.00 and 1.5 saved as text a sheet of numbers, text, TRUE and an error in a column 3 characters wide, one
        // of the standard width and one 30 wide (tests/Data/Text Width Input): each cell as the screen shows it, General
        // cut to the column (0.3, 0.33333333, 0.33333333333333) and ## for what does not fit; text whole.
        var version = release == "Excel 1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        var document = ExcelDocument.Load(Path.Combine(AppContext.BaseDirectory, "Data", "Text Width Input"));
        var buffer = new System.Buffers.ArrayBufferWriter<byte>();
        document.ExportText(buffer, version);
        Assert.Equal(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", export)), buffer.WrittenSpan.ToArray());

        // The same sheet as the clipboard probe copied, saved as text by Excel 1.00 (`Clip Text`).
        var source = Load("Excel 1.00/Clipboard/Clip Source saved");
        var text = new System.Buffers.ArrayBufferWriter<byte>();
        source.ExportText(text);
        Assert.Equal(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", "Clip Text")), text.WrittenSpan.ToArray());
    }

    [Theory]
    [InlineData("Excel 1.00", "Clip Scrap")]
    [InlineData("Excel 1.5", "Clip Scrap 1.5")]
    public void CopyToClipboard_IsWhatExcelWroteToTheMacClipboard(string release, string scrap)
    {
        // Excel copied A1:C8 of Clip Source saved, then took a suspend event with convertClipboard (excel-test run --then
        // c --then suspend --then p), which wrote its clipboard to the desk scrap (tests/Data/Clipboard): TEXT, each cell
        // as displayed in its column, tab-separated, a return after every row, nothing quoted; VALU, each number in
        // General with room for 21 characters; and in 1.5 LINK, Excel!, the document and the area in R1C1 style.
        var version = release == "Excel 1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        byte[] bytes = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Clipboard", scrap));
        var excel = ExcelClipboardData.FromScrap(bytes);
        var ours = Load($"{release}/Clipboard/Clip Source saved").CopyToClipboard(new ExcelRange(0, 0, 7, 2), version, "Test:Clip Source saved");
        Assert.Equal(excel.Text, ours.Text);
        Assert.Equal(excel.Link, ours.Link);
        Assert.Equal(version == ExcelVersion.Excel150, excel.Link is not null);
        if (version == ExcelVersion.Excel150)
        {
            Assert.Equal(excel.Values, ours.Values);
            Assert.Equal(bytes, ours.ToScrap());
        }
        else
        {
            // Excel 1.00 drops a negative number's minus sign in VALU (-7 is 7, -0.5 is 0.5; docs/ExcelBugs.md), which
            // the library does not copy.
            Assert.Equal(MacRoman.GetString(excel.Values!), MacRoman.GetString(ours.Values!).Replace("\t-7\r", "\t7\r").Replace("\t-0.5\t", "\t0.5\t"));

            // The scrap pads the odd-length TEXT and VALU each with a byte left over from memory (0xFF here); ToScrap
            // pads with 0.
            byte[] again = ExcelClipboardData.FromScrap(bytes).ToScrap();
            Assert.Equal(bytes.Length, again.Length);
            Assert.Equal([155, 333], Enumerable.Range(0, bytes.Length).Where(i => bytes[i] != again[i]));
        }
    }

    [Theory]
    [InlineData("Excel 1.00", "Clip Scrap Shown")]
    [InlineData("Excel 1.5", "Clip Scrap Shown 1.5")]
    public void CopyToClipboard_WithFormulasShown_IsWhatExcelWrote(string release, string scrap)
    {
        // Clip Shown: the same copy after DISPLAY(TRUE). Excel wrote only TEXT, each cell as the window then shows it
        // (formulas, numbers in General, a date in 1.5 as its date), and in 1.5 LINK. Pasted back at A1 and E1 (Clip
        // Shown Pasted), the formulas compile in their new cells; Excel 1.00, which has no CHAR function, enters
        // ="a"&CHAR(9)&"b" as a call to a name CHAR it adds undefined, so #NAME?.
        var version = release == "Excel 1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        var excel = ExcelClipboardData.FromScrap(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Clipboard", scrap)));
        var source = Load($"{release}/Clipboard/Clip Source saved");
        source.Windows[0].DisplayFormulas = true;
        var ours = source.CopyToClipboard(new ExcelRange(0, 0, 7, 2), version, "Test:Clip Source saved");
        Assert.Equal(excel.Text, ours.Text);
        Assert.Null(excel.Values);
        Assert.Null(ours.Values);
        Assert.Equal(excel.Link, ours.Link);

        var pasted = ExcelDocument.CreateWorksheet();
        var options = new ExcelImportOptions { Version = version };
        Assert.Equal(ExcelPasteResult.Pasted, pasted.Paste(excel, new ExcelRange(0, 0, 0, 0), options));
        Assert.Equal(ExcelPasteResult.Pasted, pasted.Paste(excel, new ExcelRange(0, 4, 0, 4), options));
        var saved = Load($"{release}/Clipboard/Clip Shown Pasted");
        for (int row = 0; row < 11; row++)
        {
            for (int column = 0; column < 8; column++)
            {
                Assert.Equal(Describe(saved, saved.Cells.Find(row, column)), Describe(pasted, pasted.Cells.Find(row, column)));
            }
        }

        Assert.Equal(saved.Names.Select(name => name.Name).Order(), pasted.Names.Select(name => name.Name).Order());

        static string Describe(ExcelDocument document, ExcelCell? cell)
            => cell is { HasValue: true } ? $"{cell.Value} {cell.NumberFormat} {cell.Formula?.ToText(document)}" : "";
    }

    [Theory]
    [InlineData("Excel 1.00", "Clip Scrap")]
    [InlineData("Excel 1.5", "Clip Scrap 1.5")]
    public void Paste_OfTheMacClipboard_IsWhatExcelPasted(string release, string scrap)
    {
        // After the suspend, Paste (Option-Command-P) pasted the desk scrap at A1 and at E1 of a new sheet (Clip Paste
        // saved): VALU, so the values unformatted but for a typed date; quotes off both ends of a field; =1+2 a
        // formula; in 1.5 the tab and return inside cells splitting them, a line feed kept. A12 and B12 note that both
        // PASTE() calls gave TRUE.
        var version = release == "Excel 1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        var data = ExcelClipboardData.FromScrap(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Clipboard", scrap)));
        var options = new ExcelImportOptions { Version = version };
        var ours = ExcelDocument.CreateWorksheet();
        Assert.Equal(ExcelPasteResult.Pasted, ours.Paste(data, new ExcelRange(0, 0, 0, 0), options));
        Assert.Equal(ExcelPasteResult.Pasted, ours.Paste(data, new ExcelRange(0, 4, 0, 4), options));
        AssertSameCells(Load($"{release}/Clipboard/Clip Paste saved"), ours, new ExcelRange(0, 0, 9, 7));

        // Clip Shapes Pasted: the same scrap pasted at E30 over cells formatted 0.00, which keep the format, a typed
        // date's included; into A1:C3, smaller than the text, which takes its first rows; A20:C20, one row high, which
        // takes the text's rows; K1:K8, one column wide, which takes its columns; M1:N1, which takes the rows and drops
        // the third column; and at A16380, where the text would run off the sheet and nothing is pasted (Z1 to Z6).
        var shapes = ExcelDocument.CreateWorksheet();
        for (int row = 29; row <= 39; row++)
        {
            for (int column = 4; column <= 6; column++)
            {
                shapes.Cells[row, column].SetInteger(9);
                shapes.Cells[row, column].NumberFormat = 2;
            }
        }

        Assert.Equal(ExcelPasteResult.Pasted, shapes.Paste(data, new ExcelRange(29, 4, 29, 4), options));
        Assert.Equal(ExcelPasteResult.SizeMismatch, shapes.Paste(data, new ExcelRange(0, 0, 2, 2), options));
        Assert.Equal(ExcelPasteResult.Pasted, shapes.Paste(data, new ExcelRange(19, 0, 19, 2), options));
        // Excel 1.00's text is 8 rows (it has no CHAR to make the tabs and returns), which K1:K8 matches.
        Assert.Equal(version == ExcelVersion.Excel150 ? ExcelPasteResult.SizeMismatch : ExcelPasteResult.Pasted, shapes.Paste(data, new ExcelRange(0, 10, 7, 10), options));
        Assert.Equal(ExcelPasteResult.SizeMismatch, shapes.Paste(data, new ExcelRange(0, 12, 0, 13), options));
        Assert.Equal(ExcelPasteResult.NotPasted, shapes.Paste(data, new ExcelRange(16379, 0, 16379, 0), options));
        var excel = Load($"{release}/Clipboard/Clip Shapes Pasted");
        AssertSameCells(excel, shapes, new ExcelRange(0, 0, 39, 17));
        AssertSameCells(excel, shapes, new ExcelRange(16379, 0, 16383, 2));

        static void AssertSameCells(ExcelDocument excel, ExcelDocument ours, ExcelRange area)
        {
            for (int row = area.FirstRow; row <= area.LastRow; row++)
            {
                for (int column = area.FirstColumn; column <= area.LastColumn; column++)
                {
                    // Column Z and A12:B12 hold what the probe noted, not what it pasted.
                    if (row == 11 && column < 2)
                    {
                        continue;
                    }

                    Assert.Equal(Describe(excel, excel.Cells.Find(row, column)), Describe(ours, ours.Cells.Find(row, column)));
                }
            }
        }

        static string Describe(ExcelDocument document, ExcelCell? cell)
            => cell is { HasValue: true } ? $"{cell.Value} {cell.NumberFormat} {cell.Formula?.ToText(document)}" : "";
    }

    [Theory]
    [InlineData("File Commands/Save As Source", "Text Formulas", false)]
    [InlineData("File Commands/Save As Source", "Text Formulas R1C1", true)]
    [InlineData("Array Formulas", "Text Arrays", false)]
    [InlineData("Array Formulas", "Text Arrays R1C1", true)]
    [InlineData("Tables", "Text Tables", false)]
    [InlineData("Tables", "Text Tables R1C1", true)]
    public void ExportText_WithFormulasShown_IsWhatExcelSaved(string sample, string export, bool r1c1)
    {
        // Excel 1.00 ran DISPLAY(TRUE), after A1.R1C1(FALSE) for R1C1, then SAVE.AS with type 3: each cell as the window
        // shows it, formulas in the reference style, numbers in General, array formulas and tables without braces.
        var document = Load($"Excel 1.00/{sample}");
        document.Windows[0].DisplayFormulas = true;
        if (r1c1)
        {
            document.State.ReferenceStyle = ExcelReferenceStyle.R1C1;
        }

        var buffer = new System.Buffers.ArrayBufferWriter<byte>();
        document.ExportText(buffer);
        Assert.Equal(
            File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", export), System.Text.Encoding.Latin1).Split('\r'),
            System.Text.Encoding.Latin1.GetString(buffer.WrittenSpan).Split('\r'));
    }

    [Theory]
    [InlineData("Text Formulas 1.5", false)]
    [InlineData("Text Formulas R1C1 1.5", true)]
    public void ExportText_WithFormulasShown_IsWhatExcel15Saved(string export, bool r1c1)
    {
        // Excel 1.5 ran the same on Save As Source: as 1.00 wrote, but for E1's 1/2/84, a constant in a date format, which
        // is its date where 1.00 writes 29221. Its exports of Array Formulas and Tables are 1.00's byte for byte.
        var document = Load("Excel 1.00/File Commands/Save As Source");
        document.Windows[0].DisplayFormulas = true;
        if (r1c1)
        {
            document.State.ReferenceStyle = ExcelReferenceStyle.R1C1;
        }

        var buffer = new System.Buffers.ArrayBufferWriter<byte>();
        document.ExportText(buffer, ExcelVersion.Excel150);
        Assert.Equal(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", export)), buffer.WrittenSpan.ToArray());
        foreach (var (sample, other) in new[] { ("Array Formulas", "Text Arrays"), ("Tables", "Text Tables") })
        {
            var shown = Load($"Excel 1.00/{sample}");
            shown.Windows[0].DisplayFormulas = true;
            if (r1c1)
            {
                shown.State.ReferenceStyle = ExcelReferenceStyle.R1C1;
            }

            var text = new System.Buffers.ArrayBufferWriter<byte>();
            shown.ExportText(text, ExcelVersion.Excel150);
            Assert.Equal(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", other + (r1c1 ? " R1C1" : string.Empty))), text.WrittenSpan.ToArray());
        }
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100)]
    [InlineData(ExcelVersion.Excel150)]
    public void InputOfTypeZero_WritesADateInGeneral(ExcelVersion version)
    {
        // Excel 1.00 and 1.5 gave INPUT of type 0 answered with a date, a time and a percentage (tests/Data/input-dates.txt)
        // as a formula of the typed number in General: =29221 for 1/2/84, in 1.5 too.
        var answers = new Queue<string>(["1/2/84", "12:00 PM", "1/2/84 13:30", "5%"]);
        RunCommandsGivingWhatExcelGave("input-dates.txt", version, setUp: runner => runner.Input = (_, _, _) => answers.Dequeue());
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100, "Excel 1.00/Formula Find Dates")]
    [InlineData(ExcelVersion.Excel150, "Excel 1.5/Formula Find Dates")]
    public void FormulaFind_OfDateConstants_IsWhatExcelFound(ExcelVersion version, string sample)
    {
        // Excel 1.00 and 1.5 searched formulas and values for a date, a time and numbers in date formats
        // (tests/Data/formula-find-dates.txt): 1.00 reads a number as General (29221, 0.5), 1.5 a date-formatted one as its
        // date and time (1/2/1984, 12:00:00 PM, -1/6/1904). The runner finds the same cells and saves the sheet Excel saved.
        var input = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Headed Blank Input")));
        var runner = RunCommandsGivingWhatExcelGave("formula-find-dates.txt", version, input);
        AssertSameCells(Load(sample), runner.ActiveDocument!);
    }

    [Theory]
    [InlineData(ExcelVersion.Excel100, "Excel 1.00/Text Constants", "Text Constants")]
    [InlineData(ExcelVersion.Excel150, "Excel 1.5/Text Constants", "Text Constants 1.5")]
    public void ExportText_OfDateConstantsWithFormulasShown_IsWhatExcelSaved(ExcelVersion version, string sample, string export)
    {
        // Excel 1.00 and 1.5 entered numbers in date, time and other formats (tests/Data/text-constants.txt) and saved the
        // sheet, then saved it as text after DISPLAY(TRUE). 1.00 writes every number in General; 1.5 writes one in a date
        // or time format as its date and time (1/2/1984  1:30:00 PM, -1/6/1904, 12:00:00 AM for 0.999999), and one past
        // the dates it shows in General (3000000, 1E+20).
        var input = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Headed Blank Input")));
        var runner = RunCommandsGivingWhatExcelGave("text-constants.txt", version, input);
        var excel = Load(sample);
        AssertSameCells(excel, runner.ActiveDocument!);

        excel.Windows[0].DisplayFormulas = true;
        var buffer = new System.Buffers.ArrayBufferWriter<byte>();
        excel.ExportText(buffer, version);
        Assert.Equal(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", export)), buffer.WrittenSpan.ToArray());
    }

    [Fact]
    public void FileCommands_ReopenCancelAndCloseUnsavedAsExcelDid()
    {
        // Excel 1.00 (File Commands): OPEN of a document already open gave TRUE and left it in front; OPEN of a file it
        // could not find put up the Open dialog, and cancelled gave an error, not #N/A, the macro going on (Open
        // Missing); CLOSE of a new sheet given a value gave TRUE, unasked and unsaved.
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        string[] steps = ["=OPEN(\"Test:D\")", "=ISNA(OPEN(\"Test:Missing\"))", "=ISERROR(OPEN(\"Test:Missing\"))", "=NEW(1)", "=FORMULA(1)", "=CLOSE()", "=RETURN()"];
        for (int i = 0; i < steps.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(steps[i], macros));
        }

        var sheet = ExcelDocument.CreateWorksheet();
        var written = new List<string>();
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet, WriteFile = (name, _) => { written.Add(name); return true; } };
        runner.Windows.AddRange(["Test:D", "Driver", "Worksheet1"]);
        Assert.True(runner.Run("Go"));
        Assert.Equal([true, false, true], [runner.GetMacroValue(new ExcelCellAddress(0, 0)).Boolean, runner.GetMacroValue(new ExcelCellAddress(1, 0)).Boolean, runner.GetMacroValue(new ExcelCellAddress(2, 0)).Boolean]);
        Assert.True(runner.GetMacroValue(new ExcelCellAddress(5, 0)).Boolean);
        Assert.Equal(["Test:D", "Driver", "Worksheet1"], runner.Windows);
        Assert.Same(sheet, runner.ActiveDocument);
        Assert.Empty(written);
        var excel = Load("Excel 1.00/File Commands/Open Missing");
        Assert.Equal(("notNA", "ERR", 16.0), (excel.Cells["D2"].Value.Text, excel.Cells["D6"].Value.Text, excel.Cells["D10"].Value.Number));

        // Driver's own OPEN of the missing file, cancelled, gave #VALUE! (`Typed Entries Driver`), as the runner's does.
        var driver = Load("Excel 1.00/Open Commands/Typed Entries Driver");
        var open = driver.Cells.NonEmptyCells.Single(c => c.GetCell().Formula?.ToText(driver) == "=OPEN(\"Test:Missing\")");
        Assert.Equal(ExcelValue.FromError(ExcelError.Value), open.GetCell().Value);
        var missing = ExcelDocument.CreateMacroSheet();
        missing.Cells["A1"].SetFormula(ExcelFormula.Parse("=OPEN(\"Test:Missing\")", missing));
        missing.Cells["A2"].SetFormula(ExcelFormula.Parse("=RETURN()", missing));
        var name = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        name.SetDefinition("=$A$1", default, missing);
        missing.Names.Add(name);
        var opener = new ExcelMacroRunner(missing) { MacroError = TestData.Continue, ActiveDocument = ExcelDocument.CreateWorksheet() };
        Assert.True(opener.Run("Go"));
        Assert.Equal(ExcelValue.FromError(ExcelError.Value), opener.GetMacroValue(new ExcelCellAddress(0, 0)));
    }

    [Theory]
    [InlineData("=IV16384", false)]
    [InlineData("=$IV$16384", false)]
    [InlineData("=$A$1+B2+Z100", true)]
    public void OpenRefused_ExcelWillNotOpenASheetWhoseTableWouldNotFit(string formula, bool opens)
    {
        // Excel 1.00's Driver opened the formula list's first part (W 01) and parts of it (`Open Refused`): OPEN gave an
        // error for it and for each part holding =IV16384 or =$IV$16384, whose cell table of 16385 rows by 257 columns
        // would take 25 MB, and opened the part without them and without =IV1 and =A16384, which together need the
        // same table (spec §6.1).
        var sheet = ExcelDocument.CreateWorksheet();
        sheet.Cells["B1"].SetFormula(ExcelFormula.Parse(formula, sheet));
        Assert.Equal(opens, sheet.CellTableFitsInMemory);
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        macros.Cells[0, 0].SetFormula(ExcelFormula.Parse("=ISERROR(OPEN(\"Test:W 01\",0))", macros));
        macros.Cells[1, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var runner = new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = ExcelDocument.CreateWorksheet(), DocumentResolver = _ => sheet };
        runner.Windows.AddRange(["Driver", "Worksheet1"]);
        Assert.True(runner.Run("Go"));
        Assert.Equal(!opens, runner.GetMacroValue(new ExcelCellAddress(0, 0)).Boolean);
        Assert.Equal(opens ? ["Test:W 01", "Driver", "Worksheet1"] : ["Driver", "Worksheet1"], runner.Windows);
    }

    [Fact]
    public void WksExport_HasTheRecordsAndFormatsDocsWksDescribes()
    {
        // Excel 1.00's WKS export of WKS Formats Source (docs/Wks.md): BOF, RANGE, CALCMODE, PROTEC, WINDOW1, COLW1 for
        // each column not 10 characters wide, the cells, EOF; each built-in number format's Lotus byte; label prefixes
        // from the alignment; unlocked cells without bit 7; errors as +∞ and #N/A as −∞.
        byte[] file = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", "WKS Formats"));
        var records = new List<(int Type, byte[] Body)>();
        for (int i = 0; i + 4 <= file.Length;)
        {
            int type = BitConverter.ToUInt16(file, i), length = BitConverter.ToUInt16(file, i + 2);
            records.Add((type, file[(i + 4)..(i + 4 + length)]));
            i += 4 + length;
        }

        Assert.Equal([0x00, 0x06, 0x02, 0x24, 0x07, 0x08, 0x08, 0x08], records.Take(8).Select(r => r.Type));
        Assert.Equal(0x01, records[^1].Type);

        // The last cell, L19, ends the range; row r of D holds built-in format r (tests/Data/wks-formats.txt).
        Assert.Equal((11, 18), (BitConverter.ToUInt16(records[1].Body, 4), BitConverter.ToUInt16(records[1].Body, 6)));

        var cells = records.Where(r => r.Type is >= 0x0C and <= 0x10).ToDictionary(r => ((int)BitConverter.ToUInt16(r.Body, 3), (int)BitConverter.ToUInt16(r.Body, 1)), r => r);
        byte[] formats = [0xF1, 0x80, 0x82, 0x80, 0x82, 0xA0, 0xA2, 0xB0, 0xB2, 0x92, 0xF9, 0xF2, 0xF3, 0xF4, 0xF8, 0xF7, 0xFC, 0xFB, 0xF9];
        for (int row = 0; row < formats.Length; row++)
        {
            Assert.Equal(formats[row], cells[(row, 3)].Body[0]);
        }

        // Driver's SAVE after SAVE.AS as WKS wrote WKS again: a document keeps the type it was last saved as.
        Assert.Equal(file, File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", "WKS Formats Saved")));

        Assert.Equal("'^\"\\", string.Concat(Enumerable.Range(0, 4).Select(row => (char)cells[(row, 5)].Body[5])));
        Assert.Equal(0x71, cells[(0, 7)].Body[0]);
        for (int row = 0; row < 7; row++)
        {
            Assert.Equal(row == 6 ? double.NegativeInfinity : double.PositiveInfinity, BitConverter.ToDouble(cells[(row, 10)].Body, 5));
        }
    }

    [Fact]
    public void ExportWks_IsWhatExcelSavedAsWks()
    {
        // Excel 1.00's SAVE.AS of Save As Source with type 4 (tests/Data/Excel Exports/Save As WKS): values, formats, a
        // label too long, formulas translated and one written as its value.
        var buffer = new System.Buffers.ArrayBufferWriter<byte>();
        Assert.False(Load("Excel 1.00/File Commands/Save As Source").ExportWks(buffer));
        Assert.Equal(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", "Save As WKS")), buffer.WrittenSpan.ToArray());
    }

    [Theory]
    [InlineData("02")]
    [InlineData("03")]
    [InlineData("04")]
    [InlineData("05")]
    [InlineData("06")]
    public void ExportWks_TranslatesFormulasAsExcelDid(string part)
    {
        // Excel 1.00 saved each part of the formula list as WKS (tests/Data/Excel Exports/WKS Mapping nn): every
        // operator and function Lotus has, translated, reordered or folded, and the rest written as values.
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", $"WKS Mapping {part} Input")));
        byte[] excel = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", $"WKS Mapping {part}"));
        if (part == "02")
        {
            // References to a document that is not there, which Excel tried when it opened the sheet: an error, +∞.
            foreach (var row in (int[])[55, 56])
            {
                sheet.Cells[row, 1].Formula!.SetResult(ExcelValue.FromError(ExcelError.Reference));
            }
        }
        else if (part == "03")
        {
            // FV($C4,A1,2) in B62: Excel folds the negated 2 into −1 (docs/ExcelBugs.md); the writer gives −2.
            int at = excel.AsSpan().IndexOf((ReadOnlySpan<byte>)[0x05, 0xFF, 0xFF, 0x01, 0x02, 0x00, 0xC6, 0xBF]);
            Assert.True(at > 0);
            excel[at + 1] = 0xFE;
        }

        var buffer = new System.Buffers.ArrayBufferWriter<byte>();
        Assert.False(sheet.ExportWks(buffer));
        Assert.Equal(Convert.ToHexString(excel), Convert.ToHexString(buffer.WrittenSpan));
    }

    [Theory]
    [InlineData("WKS Precedence")]
    [InlineData("WKS Precedence 2")]
    [InlineData("WKS Precedence 3")]
    public void ExportWks_ParenthesisesAsExcelDid(string name)
    {
        // Excel 1.00 saved each sheet of tests/Data/wks-precedence*.txt as WKS: functions whose arguments it moved or
        // folded under operators, each binding by the byte where its token began, the bytes left past a formula's end
        // and AND of four and five arguments (docs/Wks.md, "Parentheses").
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", $"{name} Input")));
        var excel = WksFormulas(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", name)));
        var buffer = new System.Buffers.ArrayBufferWriter<byte>();
        Assert.True(sheet.ExportWks(buffer));
        var mine = WksFormulas(buffer.WrittenSpan.ToArray());
        Assert.Equal(excel.Keys.Order(), mine.Keys.Order());

        // Excel's folding bugs (docs/ExcelBugs.md): −32767 written as 1, −(−32768) as the bytes of +∞ with no code before
        // them, and a negated or reduced NA() corrupt. The library writes the right values.
        var expectedBugs = name switch
        {
            "WKS Precedence" => new Dictionary<int, string>
            {
                [10] = "05018001FFBFF6BF010080F6BF010080F7BF09390502000D03",
                [11] = "00000000000000E04001FFBFF5BF010080F5BF010080F6BF09390502000D03",
            },
            "WKS Precedence 2" => new Dictionary<int, string>
            {
                [14] = "1F0801FFBFF2BF01FFBFF3BF3903",
                [15] = "1F0501000A050100050200300303",
                [16] = "01FFBFF0BF0200000000010002001F0501000A5503",
            },
            _ => [],
        };

        foreach (var (row, code) in excel)
        {
            if (expectedBugs.TryGetValue(row, out var right))
            {
                Assert.NotEqual(code, mine[row]);
                Assert.Equal(right, mine[row]);
            }
            else
            {
                Assert.True(code == mine[row], $"Row {row}: Excel {code}, library {mine[row]}");
            }
        }

        // Each formula record's code, by row, in hex.
        static Dictionary<int, string> WksFormulas(byte[] file)
        {
            const int FormulaRecord = 0x10;
            var formulas = new Dictionary<int, string>();
            for (int at = 0; at + 4 <= file.Length;)
            {
                int type = BitConverter.ToUInt16(file, at), length = BitConverter.ToUInt16(file, at + 2);
                var body = file.AsSpan(at + 4, length);
                if (type == FormulaRecord)
                {
                    formulas[BitConverter.ToUInt16(body[3..])] = Convert.ToHexString(body.Slice(15, BitConverter.ToUInt16(body[13..])));
                }

                at += 4 + length;
            }

            return formulas;
        }
    }

    [Fact]
    public void ExportWks_IsWhatExcel15SavedAsWks()
    {
        // Excel 1.5's SAVE.AS of Save As Source with type 4 (tests/Data/Excel Exports/Save As WKS 1.5): 1.00's file but
        // for the cursor, the active cell D5, and the 13-byte number record of the formula written as its value.
        var buffer = new System.Buffers.ArrayBufferWriter<byte>();
        Assert.False(Load("Excel 1.00/File Commands/Save As Source").ExportWks(buffer, ExcelVersion.Excel150));
        Assert.Equal(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", "Save As WKS 1.5")), buffer.WrittenSpan.ToArray());
    }

    [Theory]
    [InlineData("WKS Mapping 02")]
    [InlineData("WKS Mapping 03")]
    [InlineData("WKS Mapping 04")]
    [InlineData("WKS Mapping 05")]
    [InlineData("WKS Mapping 06")]
    [InlineData("WKS Mapping 1.5")]
    [InlineData("WKS Precedence")]
    [InlineData("WKS Precedence 2")]
    [InlineData("WKS Precedence 3")]
    [InlineData("WKS Formats")]
    public void ExportWks_TranslatesFormulasAsExcel15Did(string name)
    {
        // Excel 1.5 opened each sheet and saved it as WKS (tests/Data/Excel Exports/NAME 1.5; WKS Mapping 1.5 from
        // tests/Data/wks-mapping-15.txt): its own functions that Lotus has, empty arguments as 0, number constants folded,
        // @YEAR + 1900, IRR's guess 0.1, AND and OR in order, and none of 1.00's folding bugs (docs/Wks.md, "Excel 1.5").
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", $"{name} Input")));
        string export = name == "WKS Mapping 1.5" ? name : $"{name} 1.5";
        byte[] excel = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", export));
        new ExcelCalculator(sheet, ExcelVersion.Excel150).RecalculateOpened();
        if (name == "WKS Mapping 02")
        {
            // References to a document that is not there, which Excel tried when it opened the sheet: an error, +∞.
            foreach (var row in (int[])[55, 56])
            {
                sheet.Cells[row, 1].Formula!.SetResult(ExcelValue.FromError(ExcelError.Reference));
            }
        }

        var buffer = new System.Buffers.ArrayBufferWriter<byte>();
        sheet.ExportWks(buffer, ExcelVersion.Excel150);
        Assert.Equal(Convert.ToHexString(excel), Convert.ToHexString(buffer.WrittenSpan));
    }

    [Theory]
    [InlineData("Open Recalc 1 Input", "Excel 1.5/Open Recalc/Open Recalc 1", ExcelVersion.Excel150)]
    [InlineData("Open Recalc 1 Input 1.5", "Excel 1.5/Open Recalc/Open Recalc 1 1.5", ExcelVersion.Excel150)]
    [InlineData("Open Recalc 2 Input", "Excel 1.5/Open Recalc/Open Recalc 2", ExcelVersion.Excel150)]
    [InlineData("Open Recalc 2 Input", "Excel 1.00/Open Recalc/Open Recalc 2", ExcelVersion.Excel100)]
    [InlineData("Open Recalc 3 Input", "Excel 1.5/Open Recalc/Open Recalc 3", ExcelVersion.Excel150)]
    [InlineData("Open Recalc 4 Input", "Excel 1.5/Open Recalc/Open Recalc 4", ExcelVersion.Excel150)]
    [InlineData("WKS Mapping 02 Input", "Excel 1.5/Open Recalc/WKS Mapping 02", ExcelVersion.Excel150)]
    [InlineData("WKS Mapping 02 Input", "Excel 1.00/Open Recalc/WKS Mapping 02", ExcelVersion.Excel100)]
    public void RecalculateOpened_IsWhatExcelRecalculatedOnOpening(string input, string sample, ExcelVersion version)
    {
        // Excel opened sheets built with dumper sheet (tests/Data/open-recalc-N.txt), their formulas saved as 0 and not
        // waiting, and saved them again. Excel 1.00 recalculated none of them; 1.5 every formula that reads its own cell
        // (ROW() or COLUMN() with no argument, an area taken as a value, a name with a relative reference or reading the
        // cell) and then what depends on those as after a change (docs/Calculation.md, "What a change recalculates").
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", input)));
        var excel = Load(sample);
        new ExcelCalculator(sheet, version).RecalculateOpened();

        // WKS Mapping 02's references to a document that is not there: Excel tried them when it opened the sheet.
        bool external = input.StartsWith("WKS", StringComparison.Ordinal);
        AssertSameCells(excel, sheet, (row, column) => external && row is 55 or 56);
        if (external)
        {
            Assert.Equal(ExcelError.Reference, excel.Cells[55, 1].Formula!.Result.Error);
        }
    }

    [Fact]
    public void SaveAsWks_WritesWhatExcelDid()
    {
        // Excel 1.00's Driver formatted WKS Formats Input and saved it with SAVE.AS(…,4) (tests/Data/wks-formats.txt):
        // the runner, carrying out the same commands, writes the same file.
        var lines = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Data", "wks-formats.txt")).Where(l => !l.StartsWith('#')).ToArray();
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < lines.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(lines[i], macros));
        }

        macros.Cells[lines.Length, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var disk = new Dictionary<string, byte[]>();
        var runner = new ExcelMacroRunner(macros)
        {
            MacroError = TestData.Continue,
            ActiveDocument = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "WKS Formats Input"))),
            WriteFile = (name, bytes) => { disk[name] = bytes; return true; },
        };
        runner.Windows.AddRange(["WKS Formats Input", "Driver"]);
        Assert.True(runner.Run("Go"));
        Assert.Equal("TRUE", runner.GetMacroValue(new ExcelCellAddress(lines.Length - 1, 0)).ToString());
        Assert.Equal(Convert.ToHexString(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Excel Exports", "WKS Formats"))), Convert.ToHexString(disk["WKF"]));
    }

    [Theory]
    [InlineData("new-charts.txt", "New Charts Input", "Test:N")]
    [InlineData("new-chart-types.txt", "New Chart Types Input", "Test:M")]
    [InlineData("new-chart-windows.txt", "New Chart Windows Input", "Test:C")]
    public void NewCharts_AreWhatExcelMade(string commands, string input, string title)
    {
        // Excel 1.00's Driver charted ranges of each input with NEW(2) and saved each chart (tests/Data/new-charts.txt,
        // new-chart-types.txt, new-chart-windows.txt) on a Mac Plus, Worksheet1 open behind: the runner gives each
        // command Excel's result, and makes each chart as Excel made it, in the window Excel put it in, but for what
        // Excel works out when it draws the chart.
        var lines = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Data", commands)).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).ToArray();
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < lines.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(lines[i][0], macros));
        }

        macros.Cells[lines.Length, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var disk = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        var worksheet1 = ExcelDocument.CreateWorksheet();
        var runner = new ExcelMacroRunner(macros)
        {
            MacroError = TestData.Continue,
            ActiveDocument = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", input))),
            DocumentResolver = name => name == "Worksheet1" ? worksheet1 : null,
            WriteFile = (name, bytes) => { disk[name] = bytes; return true; },
        };
        runner.Mac.ScreenWidth = 512;
        runner.Mac.ScreenHeight = 305;
        runner.Windows.AddRange([title, "Driver", "Worksheet1"]);
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < lines.Length; i++)
        {
            Assert.Equal($"{lines[i][0]} {lines[i][1]}", $"{lines[i][0]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
            if (lines[i] is [var save, _, var sample])
            {
                string name = save["=SAVE.AS(\"".Length..^"\")".Length];
                var ours = ChartDocument.Read(disk[name]);
                // D35's =2+3 in Values Of Each Type had never been calculated (the sheet builder saves 0), and the
                // FORMULA commands before it touched nothing it depends on, so Excel, and the runner, chart the 0.
                AssertSameNewChart(ChartDocument.Load(SamplePath("Excel 1.00/New Charts/" + sample)), ours);
            }
        }
    }

    public static TheoryData<string, string> ChartCommandRuns()
    {
        var data = new TheoryData<string, string>();
        foreach (string release in (string[])["1.00", "1.03", "1.04", "1.5"])
        {
            foreach (string run in (string[])["g", "x", "z", "h", "j"])
            {
                data.Add(release, run);
            }
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(ChartCommandRuns))]
    public void ChartCommands_AreWhatExcelMade(string release, string run)
    {
        // Excel 1.03, 1.04 and 1.5 ran the same commands and gave the same results; their charts differ from 1.00's only
        // in the record a new chart starts with (spec §16.5).
        var version = release switch { "1.03" => ExcelVersion.Excel103, "1.04" => ExcelVersion.Excel104, "1.5" => ExcelVersion.Excel150, _ => ExcelVersion.Excel100 };
        string title = "Test:" + run.ToUpperInvariant();
        // Excel 1.00's Driver charted A1:D3 of New Charts Input (and ranges of numbers it filled in) with NEW(2), then
        // ran every Gallery format, COMBINATION, MAIN.CHART.TYPE, OVERLAY.CHART.TYPE, PREFERRED, LEGEND, SELECT.CHART
        // and COPY.CHART on the chart, alone and one after another, and saved each chart (tests/Data/chart-commands-*.txt).
        // The runner gives each command Excel's result and leaves each chart as Excel saved it, but for what Excel works
        // out when it draws the chart and the pointers it saves from memory.
        var lines = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Data", $"chart-commands-{run}.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).ToArray();
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < lines.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(lines[i][0], macros));
        }

        macros.Cells[lines.Length, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var disk = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        var worksheet1 = ExcelDocument.CreateWorksheet();
        var runner = new ExcelMacroRunner(macros, version)
        {
            MacroError = TestData.Continue,
            ActiveDocument = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "New Charts Input"))),
            DocumentResolver = name => name == "Worksheet1" ? worksheet1 : null,
            WriteFile = (name, bytes) => { disk[name] = bytes; return true; },
        };
        runner.Mac.ScreenWidth = 512;
        runner.Mac.ScreenHeight = 305;
        runner.Windows.AddRange([title, "Driver", "Worksheet1"]);
        Assert.True(runner.Run("Go"));
        for (int i = 0; i < lines.Length; i++)
        {
            Assert.Equal($"{lines[i][0]} {lines[i][1]}", $"{lines[i][0]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        // G saves CO1–CO4 twice, the Column formats and then COMBINATION's: the file on disk, Excel's and the runner's,
        // is the second, so the first saves have no sample.
        foreach (var line in lines)
        {
            if (line is [var save, _, var sample])
            {
                string name = save["=SAVE.AS(\"".Length..^"\")".Length];
                AssertSameChart(sample, ChartDocument.Load(SamplePath($"Excel {release}/Chart Commands/" + sample)), ChartDocument.Read(disk[name]));
            }
        }
    }

    [Theory]
    [InlineData("zoom-probe-1.txt")]
    [InlineData("zoom-probe-2.txt")]
    [InlineData("zoom-probe-3.txt")]
    public void Zoom_PassesToEachWindowThatComesForward(string data)
    {
        // Excel 1.5 ran these commands on a blank sheet (tests/Data/zoom-probe-*.txt). GET.WINDOW reads a chart's window as
        // a sheet's, and the screen while FULL has it zoomed. While the zoom flag is set, every window that comes to the
        // front (a new sheet or chart, the one CLOSE leaves in front) is zoomed in place of the one before, so FULL(FALSE)
        // puts it back to its own size.
        var sheet = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Format Blank Input")));
        RunCommandsGivingWhatExcelGave(data, ExcelVersion.Excel150, sheet, runner =>
        {
            runner.Mac.ScreenWidth = 512;
            runner.Mac.ScreenHeight = 305;
            var worksheet1 = ExcelDocument.CreateWorksheet();
            runner.DocumentResolver = name => name == "Worksheet1" ? worksheet1 : null;
            runner.Windows.AddRange(["X:Zoom Probe", "Driver", "Worksheet1"]);
            runner.WriteFile = (_, _) => true;
        });
    }

    [Theory]
    [InlineData("Excel 1.00", "")]
    [InlineData("Excel 1.5", " 1.5")]
    public void CopyToClipboard_ShowsFormulasAsTheCopiedCellsWindowDoes(string release, string suffix)
    {
        // Excel copied A1:B2 of a sheet, brought another window forward with ACTIVATE.NEXT, and took a suspend event that
        // converted the clipboard (excel-test run --then c --then suspend --then d --then suspend). Whether TEXT holds
        // formulas follows the copied cells' window, not the front one: copied from a window showing values with a window
        // showing formulas in front, Excel wrote the values and VALU (Clip Front Values); copied from a window showing
        // formulas with one showing values in front, the formulas alone (Clip Front Shown). B2 is empty: FORMULA reads a
        // formula's text in R1C1 style, so it refused =A2*2.
        var version = release == "Excel 1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        foreach (var (scrap, source, shown) in new[] { ("Clip Front Values", "Clip Front Values Source", false), ("Clip Front Shown", "Clip Front Shown Source", true) })
        {
            var excel = ExcelClipboardData.FromScrap(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Clipboard", scrap + suffix)));
            var document = Load($"{release}/Clipboard/{source}");
            Assert.Equal(shown, document.Windows[0].DisplayFormulas);
            string name = "X:CF Source " + (shown ? "D" : "C");
            var ours = document.CopyToClipboard(new ExcelRange(0, 0, 1, 1), version, name);
            Assert.Equal(excel.Text, ours.Text);
            Assert.Equal(excel.Values is null, ours.Values is null);
            Assert.Equal(excel.Link, ours.Link);
        }
    }

    [Theory]
    [InlineData("1.00", "mv")]
    [InlineData("1.00", "mw")]
    [InlineData("1.5", "mv")]
    [InlineData("1.5", "mw")]
    public void MoveAndSize_AreWhatExcelSaved(string release, string run)
    {
        // Excel 1.00 and 1.5 moved and sized new charts of A1:D3 of New Charts Input and new sheets, to the screen's
        // edges and past them, with fractions, text and arguments left out, and saved each (tests/Data/move-and-size-*.txt).
        // Excel 1.00 refuses what lies off the screen and keeps the window on it; Excel 1.5 refuses only a y above it,
        // and both keep the title bar below the formula bar and a window no smaller than its least size.
        var version = release == "1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        var lines = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Data", $"move-and-size-{run}.txt")).Where(l => !l.StartsWith('#')).Select(l => l.Split('\t')).ToArray();
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < lines.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(lines[i][0], macros));
        }

        macros.Cells[lines.Length, 0].SetFormula(ExcelFormula.Parse("=RETURN()", macros));
        var disk = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        var worksheet1 = ExcelDocument.CreateWorksheet();
        var runner = new ExcelMacroRunner(macros, version)
        {
            MacroError = TestData.Continue,
            ActiveDocument = ExcelDocument.Read(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "New Charts Input"))),
            DocumentResolver = name => name == "Worksheet1" ? worksheet1 : null,
            WriteFile = (name, bytes) => { disk[name] = bytes; return true; },
        };
        runner.Mac.ScreenWidth = 512;
        runner.Mac.ScreenHeight = 305;
        runner.Windows.AddRange(["Test:" + run.ToUpperInvariant(), "Driver", "Worksheet1"]);
        Assert.True(runner.Run("Go"));
        int result = release == "1.5" ? 2 : 1;
        for (int i = 0; i < lines.Length; i++)
        {
            Assert.Equal($"{lines[i][0]} {lines[i][result]}", $"{lines[i][0]} {runner.GetMacroValue(new ExcelCellAddress(i, 0))}");
        }

        foreach (var line in lines)
        {
            if (line is not [var save, _, _, var sample])
            {
                continue;
            }

            byte[] ours = disk[save["=SAVE.AS(\"".Length..^"\")".Length]];
            string path = $"Excel {release}/Move And Size/{sample}";
            if (sample.StartsWith("Chart", StringComparison.Ordinal))
            {
                var (excel, chart) = (ChartDocument.Load(SamplePath(path)), ChartDocument.Read(ours));
                Assert.Equal((sample, excel.WindowTop, excel.WindowLeft, excel.WindowHeight, excel.WindowWidth, excel.ChartWidth, excel.ChartHeight),
                    (sample, chart.WindowTop, chart.WindowLeft, chart.WindowHeight, chart.WindowWidth, chart.ChartWidth, chart.ChartHeight));
            }
            else
            {
                var (excel, sheet) = (Load(path).Windows[0], ExcelDocument.Read(ours).Windows[0]);
                Assert.Equal((sample, excel.Top, excel.Left, excel.Bottom, excel.Right, excel.BottomRow, excel.RightColumn),
                    (sample, sheet.Top, sheet.Left, sheet.Bottom, sheet.Right, sheet.BottomRow, sheet.RightColumn));
            }
        }
    }

    // A chart a command made against Excel's save of it: the window, every chart's record but for the fields Excel works
    // out when it draws the chart (s_drawnFields, and a legend's box) and the pointers it saves from memory (the X-axis
    // scale's marker and the head of the data-point formats), each chart's X-axis scale options, data-point formats and
    // series list, and the series.
    private static void AssertSameChart(string sample, ChartDocument excel, ChartDocument ours)
    {
        Assert.Equal((excel.WindowTop, excel.WindowLeft, excel.WindowHeight, excel.WindowWidth, excel.ChartWidth, excel.ChartHeight),
            (ours.WindowTop, ours.WindowLeft, ours.WindowHeight, ours.WindowWidth, ours.ChartWidth, ours.ChartHeight));
        Assert.Equal(excel.Charts.Count, ours.Charts.Count);
        for (int c = 0; c < excel.Charts.Count; c++)
        {
            var (theirs, mine) = (excel.Charts[c], ours.Charts[c]);
            // Name the chart and the offsets that differ, with Excel's byte and the runner's, rather than two long hex strings.
            var (expected, actual) = (Comparable(theirs), Comparable(mine));
            var differences = new System.Text.StringBuilder();
            for (int i = 0; i < expected.Length; i++)
            {
                if (expected[i] != actual[i])
                {
                    differences.Append($" {i}:{expected[i]:X2}/{actual[i]:X2}");
                }
            }

            Assert.Equal($"{sample} chart {c}:", $"{sample} chart {c}:{differences}");
            Assert.Equal(theirs.SeriesWords, mine.SeriesWords);
            Assert.Equal(theirs.PointFormats.Select(f => Convert.ToHexString(f.ToArray())), mine.PointFormats.Select(f => Convert.ToHexString(f.ToArray())));
            Assert.Equal(theirs.XScale is null, mine.XScale is null);
            if (theirs.XScale is { } x && mine.XScale is { } y)
            {
                Assert.Equal((x.AutomaticMinimum, x.AutomaticMaximum, x.AutomaticMajorUnit, x.AutomaticMinorUnit, x.AutomaticCrossesAt, x.IsLogarithmic, x.ValuesInReverseOrder),
                    (y.AutomaticMinimum, y.AutomaticMaximum, y.AutomaticMajorUnit, y.AutomaticMinorUnit, y.AutomaticCrossesAt, y.IsLogarithmic, y.ValuesInReverseOrder));
            }
        }

        Assert.Equal(excel.Series.Count, ours.Series.Count);
        for (int i = 0; i < excel.Series.Count; i++)
        {
            var (s, t) = (excel.Series[i], ours.Series[i]);
            Assert.Equal(Convert.ToHexString(s.Header[..22]) + Convert.ToHexString(s.Header[26..]), Convert.ToHexString(t.Header[..22]) + Convert.ToHexString(t.Header[26..]));
            Assert.Equal(s.Values.Select(v => v.ToDouble()), t.Values.Select(v => v.ToDouble()));
        }

        static byte[] Comparable(Chart chart)
        {
            var record = chart.Record.ToArray();
            foreach (var (offset, length) in s_drawnFields)
            {
                Array.Clear(record, offset, length);
            }

            Array.Clear(record, LegendBox, 8);
            // Excel 1.5 widens the category count, which drawing works out, to a word over bytes 4 and 5, and clears and
            // sets bit 12 of the plot area's flags as it draws pies, which the runner does not model (spec §18).
            record[CategoryCountLowByte] = 0;
            record[PlotAreaFlags] |= PlotAreaBit12;
            // Excel writes the X-axis scale's marker and, with data-point formats, the head of their list from memory.
            bool hasXScale = record[XScaleMarker] != 0 || record[XScaleMarker + 1] != 0;
            (record[XScaleMarker], record[XScaleMarker + 1]) = (0, (byte)(hasXScale ? 1 : 0));
            if (chart.PointFormats.Count > 0)
            {
                Array.Clear(record, PointFormatListHead, 2);
            }

            return record;
        }
    }

    // Record offsets (spec §16.5): the legend's box, which Excel works out when it draws the legend, and two words Excel
    // saves from memory, the X-axis scale's marker and the head of the data-point formats' list.
    private const int LegendBox = 168, XScaleMarker = 136, PointFormatListHead = 362, CategoryCountLowByte = 5, PlotAreaFlags = 144;
    private const byte PlotAreaBit12 = 0x10;

    [Theory]
    [InlineData("New Chart C1", "D1:F3")]
    [InlineData("New Chart C2", "E2:F3")]
    [InlineData("New Chart C3", "H1:I5")]
    [InlineData("New Chart C4", "K1:M1")]
    public void CreateFromRange_IsWhatNewMade(string sample, string range)
    {
        // Excel 1.00's NEW(2) of four ranges of the File Commands experiment's sheet D, which was not saved; its cells
        // are those the charts show: names down D2:D3 and categories along E1:F1 around numbers, numbers alone, two
        // columns and a single row.
        var sheet = ExcelDocument.CreateWorksheet();
        (string Cell, object Value)[] cells =
        [
            ("D2", "x"), ("D3", "y"), ("E1", "Jan"), ("F1", "Feb"), ("E2", 1), ("F2", 2), ("E3", 3), ("F3", 4),
            ("K1", 5), ("L1", 6), ("M1", 7),
        ];
        foreach (var (cell, value) in cells)
        {
            if (value is string text)
            {
                sheet.Cells[cell].SetValue(text);
            }
            else
            {
                sheet.Cells[cell].SetValue((int)value);
            }
        }

        for (int row = 0; row < 5; row++)
        {
            sheet.Cells[row, 7].SetValue(10 + row);
            sheet.Cells[row, 8].SetValue(20 + row);
        }

        AssertSameNewChart(ChartDocument.Load(SamplePath("Excel 1.00/File Commands/" + sample)), ChartDocument.Read(ChartDocument.CreateFromRange(sheet, ExcelRange.Parse(range), "Test:D").ToArray()));
    }

    // The chart record's fields Excel works out when it draws a chart (spec §16.5), which a chart it has not drawn
    // leaves 0: the category count, the narrowing, the margins, the chart area's box, each axis's tick length and
    // positions, the automatic scale's minimum, maximum, units and crossing, the plot area's box, and two pointers and the series word
    // count, which are written from memory.
    private static readonly (int Offset, int Length)[] s_drawnFields =
        [(4, 1), (6, 2), (14, 4), (36, 4), (46, 6), (70, 6), (88, 40), (130, 2), (146, 8), (358, 4)];

    // MATCH of type 0 takes text through the criteria's matcher in every release, so ? and * are wildcards. Given empty
    // text the matcher reads whether the last piece of an earlier pattern began with * from what is left over in memory:
    // in Excel 1.5 a MATCH of other text leaves it clear, so empty text then matches only empty text (2 in B3), until
    // HLOOKUP, VLOOKUP or DCOUNT leave it set (1 in B5); in Excel 1.00 it stayed set (docs/ExcelBugs.md).
    [Theory]
    [InlineData("Excel 1.00/Lookups/Match Wildcards 1", "B2", 2)]
    [InlineData("Excel 1.00/Lookups/Match Wildcards 2", "B2", 2)]
    [InlineData("Excel 1.5/Lookups/Match Wildcards 1", "B2", 2)]
    [InlineData("Excel 1.5/Lookups/Match Wildcards 2", "B2", 2)]
    [InlineData("Excel 1.00/Lookups/Match Empty 01", "B3", 1)]
    [InlineData("Excel 1.00/Lookups/Match Empty 04", "B4", 1)]
    [InlineData("Excel 1.5/Lookups/Match Empty 01", "B3", 2)]
    [InlineData("Excel 1.5/Lookups/Match Empty 01", "B5", 1)]
    [InlineData("Excel 1.5/Lookups/Match Empty 02", "B5", 2)]
    [InlineData("Excel 1.5/Lookups/Match Empty 03", "B5", 1)]
    [InlineData("Excel 1.5/Lookups/Match Empty 07", "B5", 1)]
    [InlineData("Excel 1.5/Lookups/Match Empty 10", "B4", 2)]
    public void Match_TakesWildcardsAndEmptyTextAsExcelLeftIt(string name, string cell, double expected)
    {
        Assert.Equal(expected, TestData.Load(name).Cells[cell].Value.Number);
    }

    private static void AssertSameNewChart(ChartDocument excel, ChartDocument ours)
    {
        Assert.Equal((excel.Version, excel.Signature, excel.WindowTop, excel.WindowLeft, excel.WindowHeight, excel.WindowWidth, excel.ChartWidth, excel.ChartHeight, excel.PageSetup is null),
            (ours.Version, ours.Signature, ours.WindowTop, ours.WindowLeft, ours.WindowHeight, ours.WindowWidth, ours.ChartWidth, ours.ChartHeight, ours.PageSetup is null));
        var (record, ourRecord) = (excel.MainChart.Record.ToArray(), ours.MainChart.Record.ToArray());
        foreach (var (offset, length) in s_drawnFields)
        {
            Array.Clear(record, offset, length);
            Array.Clear(ourRecord, offset, length);
        }

        Assert.Equal(Convert.ToHexString(record), Convert.ToHexString(ourRecord));
        Assert.Equal(excel.Charts.Count, ours.Charts.Count);
        Assert.Equal(excel.MainChart.SeriesWords, ours.MainChart.SeriesWords);
        Assert.Equal(excel.Series.Count, ours.Series.Count);
        for (int i = 0; i < excel.Series.Count; i++)
        {
            var (s, t) = (excel.Series[i], ours.Series[i]);
            // Header bytes 22 to 25 are pointers left over from memory (spec §16.9).
            Assert.Equal(Convert.ToHexString(s.Header[..22]) + Convert.ToHexString(s.Header[26..]), Convert.ToHexString(t.Header[..22]) + Convert.ToHexString(t.Header[26..]));
            Assert.Equal((s.Name, s.FirstLabel, s.SecondLabel, s.MultiplanLink, s.SourceDocument, s.CategoriesReference, s.ValuesReference),
                (t.Name, t.FirstLabel, t.SecondLabel, t.MultiplanLink, t.SourceDocument, t.CategoriesReference, t.ValuesReference));
            Assert.Equal(s.CategoryTexts, t.CategoryTexts);
            Assert.Equal(s.CategoryValues.Select(v => v.ToDouble()), t.CategoryValues.Select(v => v.ToDouble()));
            Assert.Equal(s.Values.Select(v => v.ToDouble()), t.Values.Select(v => v.ToDouble()));
        }
    }

    // The calculator sweep (docs/Testing.md, "Sweeping the calculator"): every worksheet function given values of every
    // type in each argument, saved by Excel 1.00 and 1.5. CalculatorTests checks every formula bit for bit; these are the
    // rules the sweep settled (docs/Calculation.md), each found by its formula in that release's samples.
    [Theory]
    [InlineData("1.00", "=COUNT(,1)", "2")]                              // an empty place is the argument type's 0
    [InlineData("1.00", "=IF(TRUE,,2)", "0")]
    [InlineData("1.00", "=TEXT(1234.5,)", "")]
    [InlineData("1.00", "=TEXT(1234.5,0)", "1235")]                      // a number format, as text
    [InlineData("1.00", "=LOOKUP(2,3,F1:F3)", "#VALUE!")]                 // a plain value where a reference or array goes
    [InlineData("1.00", "=LOOKUP(2,#N/A,F1:F3)", "#N/A")]
    [InlineData("1.00", "=MATCH(2,D1,1)", "#N/A")]
    [InlineData("1.00", "=VLOOKUP(3,K2:L5,32767)", "0")]                 // a place that wraps names no cell
    [InlineData("1.00", "=VLOOKUP(3,K2:L5,-1E+300)", "0")]
    [InlineData("1.00", "=INDEX(D1:E3,2,32767,1)", "0")]
    [InlineData("1.00", "=INDEX(D1:E3,2,1,32767)", "#REF!")]
    [InlineData("1.00", "=ROUND(2.567,32767)", "0")]
    [InlineData("1.00", "=ROUND(2.567,32768)", "2.567")]
    [InlineData("1.00", "=DSUM(J1:L5,32767,N1:N2)", "0")]
    [InlineData("1.00", "=DSUM(J1:L5,\"Price\",#N/A)", "#N/A")]
    [InlineData("1.00", "=FIXED(1234.567,255)", "#VALUE!")]              // past 255 characters
    [InlineData("1.00", "=MID(\"abcdef\",2,-0.5)", "#VALUE!")]
    [InlineData("1.00", "=REPT(\"ab\",32768)", "#VALUE!")]
    [InlineData("1.00", "=PV(0.1,32767,100,0,0)", "#NUM!")]              // the power's overflow
    [InlineData("1.00", "=NPER(-1,-100,1000,0,0)", "#DIV/0!")]           // dividing by ln 0
    [InlineData("1.00", "=NPER(-2.5,-100,1000,0,0)", "#NUM!")]
    [InlineData("1.00", "=LINEST(D3,E1:E3)", "#REF!")]                   // shapes before values
    [InlineData("1.00", "=DATE(1984,1,65536)", "29218")]                 // held at 65535
    [InlineData("1.00", "=VALUE(H1)", "#VALUE!")]
    [InlineData("1.00", "=SEARCH(\"b\",\"abc\",TRUE)", "#VALUE!")]      // the start is text
    [InlineData("1.00", "=IRR(D3,0.1)", "#NUM!")]
    [InlineData("1.00", "=ROW((D1,E1))", "#REF!")]
    [InlineData("1.5", "=REPLACE(\"abcdef\",2,256,\"x\")", "#VALUE!")]
    [InlineData("1.5", "=SUBSTITUTE(\"abcabc\",\"b\",\"x\",TRUE)", "#VALUE!")]
    [InlineData("1.5", "=FIND(\"b\",\"abc\",TRUE)", "#VALUE!")]
    [InlineData("1.5", "=LEFT(\"abc\",-0.5)", "#VALUE!")]
    [InlineData("1.5", "=FACT(-0.5)", "#NUM!")]
    [InlineData("1.5", "=MDETERM(D1)", "#VALUE!")]                       // a single cell is no matrix
    [InlineData("1.5", "=TEXT(1234.5,2.5)", "2.5")]                      // a point with no digits prints
    [InlineData("1.5", "=VLOOKUP(3,K2:L5,{1,2,3})", "3")]                // an array index's first element
    [InlineData("1.5", "=PPMT(0.1,2,10,0,0,0)", "0")]
    public void CalcSweep_ExcelGaveWhatTheCalculatorGives(string release, string text, string expected)
        => AssertExcelGave(Directory.GetFiles(Path.Combine(AppContext.BaseDirectory, "Samples", "Excel " + release, "Calc Sweep")), release, text, expected);

    // The sweep's two open questions, settled: Excel 1.5's SUBSTITUTE refuses an instance from 32767, and Excel 1.03
    // and 1.04 refuse an array as VLOOKUP's and HLOOKUP's index as 1.00 does, where 1.5 takes its first element.
    [Theory]
    [InlineData("1.5", "Substitute Instance", "=SUBSTITUTE(\"abcabc\",\"b\",\"x\",32766)", "abcabc")]
    [InlineData("1.5", "Substitute Instance", "=SUBSTITUTE(\"abcabc\",\"\",\"x\",32767)", "#VALUE!")]
    [InlineData("1.5", "Substitute Instance", "=VLOOKUP(3,K2:L5,{2,1})", "4")]
    [InlineData("1.5", "Substitute Instance", "=VLOOKUP(3,K2:L5,{TRUE,2})", "3")]
    [InlineData("1.5", "Substitute Instance", "=VLOOKUP(3,K2:L5,{0,1})", "#VALUE!")]
    [InlineData("1.03", "Lookup Array Index", "=VLOOKUP(3,K2:L5,{2,1})", "#REF!")]
    [InlineData("1.03", "Lookup Array Index", "=HLOOKUP(2,P1:R2,{2;1})", "#REF!")]
    [InlineData("1.04", "Lookup Array Index", "=VLOOKUP(3,K2:L5,{2,1})", "#REF!")]
    // The fuzz round's questions: an error index is the result whether or not the value is found.
    [InlineData("1.00", "Lookup Error Index", "=HLOOKUP(TRUE,P1:R2,#DIV/0!)", "#DIV/0!")]
    [InlineData("1.00", "Lookup Error Index", "=VLOOKUP(TRUE,K2:L5,D3)", "#N/A")]
    [InlineData("1.5", "Lookup Error Index", "=MATCH(0,E1:E3,#DIV/0!)", "#DIV/0!")]
    // CELL with no reference, recalculated with the document's own window in front (Driver selected X9 and entered 5
    // there), reads that document's active cell, as the calculator does from the window it saved.
    [InlineData("1.5", "Cell Active Window", "=CELL(\"address\")&LEFT(X9,0)", "$X$9")]
    [InlineData("1.5", "Cell Active Window", "=CELL(\"col\")+0*X9", "24")]
    [InlineData("1.5", "Cell Active Window", "=CELL(\"contents\")+0*X9", "5")]
    [InlineData("1.5", "Cell Active Window", "=CELL(\"type\")&LEFT(X9,0)", "v")]
    [InlineData("1.5", "Cell Active Window", "=CELL(\"width\")+0*X9", "10")]
    // The second fuzz round's questions: a lookup over a single value reads its index first, VALUE of a number reads
    // its text, -0 keeps its sign as text and in comparisons, an overflow is its function's result, REPLACE's errors
    // come first, and dates and times take a sign or a separator from 1.01 and 1.03.
    [InlineData("1.00", "Fuzz Questions", "=VLOOKUP(3,3,#DIV/0!)", "#DIV/0!")]
    [InlineData("1.5", "Fuzz Questions", "=VLOOKUP(3,3,\"a\")", "#VALUE!")]
    [InlineData("1.00", "Fuzz Questions", "=VLOOKUP(3,3,0)", "#N/A")]
    [InlineData("1.00", "Fuzz Questions", "=VALUE(1/3)", "0.33333333333333")]
    [InlineData("1.5", "Fuzz Questions", "=VALUE(2/3)*3", "2.0000000000000098")]
    [InlineData("1.00", "Fuzz Questions", "=ROUND(-0.4,0)", "0")]
    [InlineData("1.00", "Fuzz Questions", "=INT(-0)&\"x\"", "-1x")]
    [InlineData("1.5", "Fuzz Questions", "=(-0)&\"x\"", "-0x")]
    [InlineData("1.5", "Fuzz Questions", "=REPLACE(\"abcdef\",FALSE,1,#NUM!)", "#NUM!")]
    [InlineData("1.5", "Fuzz Questions", "=REPLACE(\"abcdef\",FALSE,#DIV/0!,#NUM!)", "#DIV/0!")]
    [InlineData("1.5", "Fuzz Questions", "=HOUR(\"-1-3\")", "0")]
    [InlineData("1.00", "Fuzz Questions 2", "=SUM(-0)&\"x\"", "-0x")]
    [InlineData("1.00", "Fuzz Questions 2", "=LEN(-0)", "2")]
    [InlineData("1.00", "Fuzz Questions 2", "=ISERROR(STDEV(-1E+300,2,0.5))", "TRUE")]
    [InlineData("1.5", "Fuzz Questions 2", "=#VALUE!&STDEVP(-1E+300,2,0.5)", "#VALUE!")]
    [InlineData("1.00", "Fuzz Questions 2", "=VALUE(\"-1-3\")", "#VALUE!")]
    [InlineData("1.5", "Fuzz Questions 2", "=VALUE(\"-1:30 PM\")", "-0.5625")]
    [InlineData("1.5", "Fuzz Questions 2", "=TIMEVALUE(\"-1:30\")", "-0.0625")]
    [InlineData("1.5", "Fuzz Questions 2", "=DATEVALUE(\"-1:30\")", "-0")]
    [InlineData("1.00", "Fuzz Questions 3", "=(-0)<0", "TRUE")]
    [InlineData("1.00", "Fuzz Questions 3", "=0=(-0)", "FALSE")]
    [InlineData("1.00", "Fuzz Questions 3", "=MATCH(-0,{0,1},0)", "1")]
    [InlineData("1.00", "Fuzz Questions 3", "=MATCH(0,{-0,0},0)", "2")]
    [InlineData("1.00", "Fuzz Questions 3", "=MOD(-0,3)&\"x\"", "0x")]
    [InlineData("1.00", "Fuzz Questions 3", "=VALUE(\"1:30:\")", "0.0625")]
    [InlineData("1.00", "Fuzz Questions 3", "=VALUE(\"1-3-84-\")", "29222")]
    [InlineData("1.00", "Fuzz Questions 3", "=VALUE(\" 1:30\")", "0.0625")]
    [InlineData("1.01", "Fuzz Questions 3", "=VALUE(\" 1:30\")", "#VALUE!")]
    [InlineData("1.01", "Fuzz Questions 3", "=VALUE(\"1:30-5\")", "0.0625")]
    [InlineData("1.01", "Fuzz Questions 3", "=VALUE(\"-1:30\")", "#VALUE!")]
    [InlineData("1.03", "Fuzz Questions 3", "=VALUE(\"-1:30\")", "-0.0625")]
    [InlineData("1.04", "Fuzz Questions 3", "=VALUE(\"1:30--\")", "#VALUE!")]
    [InlineData("1.5", "Fuzz Questions 3", "=VALUE(\"-1:30-\")", "-0.0625")]
    // The third fuzz round's questions: number text of any length, Excel 1.5's commas before three or more digits, an
    // array a function returns where an argument takes values and references but no array, INDEX of one row, and CHOOSE
    // with an array of indexes.
    [InlineData("1.00", "Long Number Text", "=VALUE(REPT(1,255))", "1.1111111111111E+254")]
    [InlineData("1.5", "Long Number Text", "=VALUE(REPT(0,254)&\"1\")", "1")]
    [InlineData("1.00", "Long Number Text", "=TIME(0,REPT(2147483648,30),15)", "0.7550347222222222")]
    [InlineData("1.5", "Commas 1.5", "=VALUE(\"1,2345\")", "12345")]
    [InlineData("1.5", "Commas 1.5", "=VALUE(\"1,1111,111\")", "11111111")]
    [InlineData("1.5", "Commas 1.5", "=VALUE(\"12,34\")", "#VALUE!")]
    [InlineData("1.5", "If Array Condition", "=N(IF({1,2,3},5))", "#VALUE!")]
    [InlineData("1.5", "If Array Condition", "=N({1,2,3})", "1")]
    [InlineData("1.5", "If Array Condition", "=T(IF({1,2,3},\"a\"))", "#VALUE!")]
    [InlineData("1.00", "If Array Condition", "=SUM(IF({1,2,3},5))", "15")]
    [InlineData("1.5", "Array To Reference Argument", "=ISNUMBER(CHOOSE({1,2},5,6))", "#VALUE!")]
    [InlineData("1.5", "Array To Reference Argument", "=ISNUMBER({1,2,3})", "TRUE")]
    [InlineData("1.00", "Array To Reference Argument", "=DSUM(J1:L5,IF({1,2},\"Price\"),J1:J2)", "#VALUE!")]
    [InlineData("1.00", "Array To Reference Argument", "=DSUM(J1:L5,{3,2},J1:J2)", "2.5")]
    [InlineData("1.00", "Index Row Choose", "=COLUMNS(INDEX({1,2},1))", "1")]
    [InlineData("1.5", "Index Row Choose", "=N(INDEX({1,2},2))", "#VALUE!")]
    [InlineData("1.5", "Index Row Choose", "=N(INDEX({1,2},1,1))", "1")]
    [InlineData("1.00", "Index Row Choose", "=SUM(CHOOSE({2,1},D1,D5))", "17")]
    [InlineData("1.00", "Index Row Choose", "=SUM(CHOOSE({1,3},5,6))", "#VALUE!")]
    [InlineData("1.5", "Index Row Choose", "=COLUMNS(CHOOSE({1,2},5,6))", "2")]
    // The fourth fuzz round's question: a lookup over an error gives that error before reading its index or type.
    [InlineData("1.00", "Match After Dollar", "=HLOOKUP(2,#N/A,#DIV/0!)", "#N/A")]
    [InlineData("1.00", "Match After Dollar", "=MATCH(2,#N/A,#DIV/0!)", "#N/A")]
    [InlineData("1.00", "Match After Dollar", "=VLOOKUP(2,#VALUE!,\"a\")", "#VALUE!")]
    [InlineData("1.00", "Match After Dollar", "=MATCH(2,{1,2,3},0)", "2")]
    // MATCH takes its type's sign with the interpreter's sign test, so the negative zero of a -0 constant acts as -1:
    // the cause of the fourth fuzz round's MATCH, whose type was -0 (docs/ExcelBugs.md).
    [InlineData("1.00", "Match Negative Zero", "=MATCH(2,E1:E3,0)", "2")]
    [InlineData("1.00", "Match Negative Zero", "=MATCH(2,E1:E3,-0)", "#N/A")]
    [InlineData("1.00", "Match Negative Zero", "=MATCH(2.5,{3,2,1},-0)", "1")]
    [InlineData("1.00", "Match Negative Zero", "=MATCH(2,E1:E3,G1)", "#N/A")]
    [InlineData("1.00", "Match Negative Zero", "=MATCH(2,E1:E3,SUM(-0))", "#N/A")]
    [InlineData("1.00", "Match Negative Zero", "=MATCH(2,E1:E3,-0-0)", "2")]
    [InlineData("1.00", "Calc Fuzz S12 02", "=MATCH(2,E1:E3,-0)", "#N/A")]
    [InlineData("1.03", "Match Negative Zero", "=MATCH(2,E1:E3,-0)", "#N/A")]
    [InlineData("1.5", "Match Negative Zero", "=MATCH(2,E1:E3,-0)", "#N/A")]
    [InlineData("1.5", "Match Negative Zero", "=MATCH(2.5,{3,2,1},-0)", "1")]
    // What may come before and after a typed time, how month names are spelled, and two numbers that are no day.
    [InlineData("1.00", "Time Suffix Lookup Zero", "=VALUE(\"1:30 PM-5\")", "#VALUE!")]
    [InlineData("1.00", "Text Around Times", "=VALUE(\"1:30 5/6/84\")", "29346.0625")]
    [InlineData("1.01", "Time Then Date", "=VALUE(\"1:30-9999\")", "0.0625")]
    [InlineData("1.01", "Time Then Date", "=VALUE(\"1:30-10000\")", "#VALUE!")]
    [InlineData("1.01", "Time Then Date", "=VALUE(\"1:30-Jan\")", "0.0625")]
    [InlineData("1.01", "Time Then Date", "=VALUE(\"1:30-1-3-84\")", "29222.0625")]
    [InlineData("1.01", "Time Then Date", "=VALUE(\"1:30-5/6\")", "#VALUE!")]
    [InlineData("1.03", "Time Then Date", "=VALUE(\"1:30-5/6\")", "44686.0625")]
    [InlineData("1.04", "Time Then Date", "=VALUE(\"1:30 5/6\")", "44686.0625")]
    [InlineData("1.5", "Time Then Date", "=VALUE(\"1:30-5/6\")", "44686.0625")]
    [InlineData("1.5", "Time Suffix Lookup Zero", "=VALUE(\"1:30- 5\")", "#VALUE!")]
    [InlineData("1.5", "Time Then Date", "=VALUE(\"1:30-5/6 1:00\")", "#VALUE!")]
    [InlineData("1.5", "Time Then Date", "=VALUE(\"12 AM-5/6\")", "44686")]
    [InlineData("1.5", "Time Then Date", "=VALUE(\"-1:30-5/6\")", "-44686.0625")]
    [InlineData("1.00", "Month Spellings", "=VALUE(\"Janx 5\")", "#VALUE!")]
    [InlineData("1.00", "Month Spellings", "=VALUE(\"Sept 5\")", "609")]
    [InlineData("1.5", "Month Spellings", "=VALUE(\"Januaryx 5\")", "#VALUE!")]
    [InlineData("1.5", "Month Spellings", "=VALUE(\"Janua 5\")", "44565")]
    [InlineData("1.01", "Month Spellings", "=VALUE(\"5/32\")", "#VALUE!")]
    [InlineData("1.03", "Month Spellings", "=VALUE(\"5/32\")", "10348")]
    [InlineData("1.5", "Month Spellings", "=VALUE(\"12/99\")", "35033")]
    [InlineData("1.5", "Month Spellings", "=VALUE(\"5/0\")", "#VALUE!")]
    [InlineData("1.5", "Text Around Times", "=VALUE(\"1:30-099\")", "#VALUE!")]
    [InlineData("1.5", "Text Around Times", "=VALUE(\"1:30-0100\")", "0.0625")]
    [InlineData("1.5", "Text Around Times", "=VALUE(\"1:30-05\")", "0.0625")]
    [InlineData("1.03", "Text Around Times", "=VALUE(\"1-3 1:30-13/6\")", "44563.0625")]
    [InlineData("1.03", "Text Around Times", "=VALUE(\"1-3 1:30-5 Jan\")", "#VALUE!")]
    [InlineData("1.01", "Text Around Times", "=VALUE(\"5/6/84 1:30-5\")", "29346.0625")]
    [InlineData("1.5", "Text Around Times", "=VALUE(\"5 1:30-6-84\")", "0.0625")]
    [InlineData("1.5", "Text Around Times", "=VALUE(\"Jan 1:30 5\")", "0.0625")]
    [InlineData("1.00", "Time Suffix Lookup Zero", "=VLOOKUP(0,{-0,5;1,6},2)", "5")]
    [InlineData("1.5", "Time Suffix Lookup Zero", "=MATCH(0,{-0},0)", "#N/A")]
    // What the typed-date code predicts and the releases tell apart: a time with AM or PM and no space, a day past the month's
    // end, a three-digit year, the long date's comma, a number beside a time, a second month or AM or PM, and time parts
    // past their range, which Excel 1.01 to 1.04 roll over and 1.5 refuses.
    [InlineData("1.00", "Typed Date Code", "=VALUE(\"1:30PM\")", "0.5625")]
    [InlineData("1.01", "Typed Date Code", "=VALUE(\"1:30PM\")", "#VALUE!")]
    [InlineData("1.01", "Typed Date Code", "=VALUE(\"Feb 30\")", "9528")]
    [InlineData("1.03", "Typed Date Code", "=VALUE(\"Feb 30\")", "#VALUE!")]
    [InlineData("1.00", "Typed Date Code", "=VALUE(\"1/3/084\")", "29222")]
    [InlineData("1.01", "Typed Date Code", "=VALUE(\"1/3/084\")", "#VALUE!")]
    [InlineData("1.00", "Typed Date Code", "=VALUE(\"31 Jan, 1984\")", "29250")]
    [InlineData("1.5", "Typed Date Code", "=VALUE(\"31 Jan, 1984\")", "#VALUE!")]
    [InlineData("1.00", "Typed Date Code", "=VALUE(\"1:30 5\")", "#VALUE!")]
    [InlineData("1.01", "Typed Date Code", "=VALUE(\"1:30 5\")", "0.0625")]
    [InlineData("1.01", "Typed Date Code", "=VALUE(\"1:30 Jan 5\")", "366.0625")]
    [InlineData("1.03", "Typed Date Code", "=VALUE(\"1:30 Jan 5\")", "44565.0625")]
    [InlineData("1.01", "Typed Date Code", "=VALUE(\"12 AM 5/6\")", "#VALUE!")]
    [InlineData("1.04", "Typed Date Code", "=VALUE(\"12 AM 5/6\")", "44686")]
    [InlineData("1.03", "Typed Date Code", "=VALUE(\"1:30 AM PM\")", "1.3207638888888888")]
    [InlineData("1.04", "Typed Date Code", "=VALUE(\"1:30 AM PM\")", "#VALUE!")]
    [InlineData("1.00", "Typed Time Range", "=VALUE(\"24:00\")", "#VALUE!")]
    [InlineData("1.04", "Typed Time Range", "=VALUE(\"24:00\")", "1")]
    [InlineData("1.5", "Typed Time Range", "=VALUE(\"24:00\")", "#VALUE!")]
    [InlineData("1.01", "Typed Time Range", "=VALUE(\"1:75\")", "0.09375")]
    [InlineData("1.01", "Typed Time Range", "=VALUE(\"12 AM PM\")", "0.4847222222222222")]
    [InlineData("1.03", "Typed Time Range", "=VALUE(\"1:30 PM AM\")", "0.820775462962963")]
    [InlineData("1.01", "Typed Time Range", "=VALUE(\"Jan Feb\")", "#VALUE!")]
    [InlineData("1.03", "Typed Time Range", "=VALUE(\"Jan Feb\")", "44558")]
    [InlineData("1.04", "Typed Time Range", "=VALUE(\"Jan Feb\")", "#VALUE!")]
    public void CalcSweepQuestions_ExcelGaveWhatTheCalculatorGives(string release, string sample, string text, string expected)
        => AssertExcelGave([Path.Combine(AppContext.BaseDirectory, "Samples", "Excel " + release, sample)], release, text, expected);

    [Fact]
    public void LeftoverFlag_LogestLeavesTheOverflowFlagForTheNextFormula()
    {
        // LOGEST(D1:D8) takes ln of -2.5 in D2, then stops at the text in D3 with #VALUE!, leaving the overflow flag
        // set; the next formula's first operator reports it, so =1+1 is #NUM!, and clears it (docs/ExcelBugs.md).
        var document = Load(Path.Combine("Excel 1.00", "Leftover Flag"));
        Assert.Equal("=LOGEST(D1:D8)", document.Cells[6, 1].Formula!.ToText(document));
        Assert.Equal(ExcelValue.FromError(ExcelError.Number), document.Cells[7, 1].Formula!.Result);
        Assert.Equal(ExcelValue.FromError(ExcelError.DivideByZero), document.Cells[8, 1].Formula!.Result);
    }

    [Fact]
    public void CellNoReference_ReadsTheActiveWindowWhichIsDriversInTheHarness()
    {
        // CELL with no reference reads the active window's active cell: recalculated on opening under Driver, that is
        // Driver's A1 (`Cell No Reference`, Excel 1.5), so the calculator, which reads the document's own, differs. With
        // the document's window in front Excel reads the document's (`Cell Active Window`, above).
        var document = Load(Path.Combine("Excel 1.5", "Cell No Reference"));
        Assert.Equal("=CELL(\"address\")", document.Cells[2, 1].Formula!.ToText(document));
        Assert.Equal(ExcelValue.FromText("Driver!$A$1"), document.Cells[2, 1].Formula!.Result);
    }

    // Finds the formula among the samples, and checks Excel's saved result and the calculator's against the expected.
    private static void AssertExcelGave(string[] paths, string release, string text, string expected)
    {
        var version = release switch
        {
            "1.01" => ExcelVersion.Excel101,
            "1.03" => ExcelVersion.Excel103,
            "1.04" => ExcelVersion.Excel104,
            "1.5" => ExcelVersion.Excel150,
            _ => ExcelVersion.Excel100,
        };
        foreach (string path in paths)
        {
            var document = ExcelDocument.Load(path);
            foreach (var cell in document.Cells.NonEmptyCells)
            {
                if (document.Cells[cell.Row, cell.Column].Formula is not { } formula || formula.ToText(document) != text)
                {
                    continue;
                }

                Assert.Equal(expected, Show(formula.Result));
                // The year Excel's clock gave the experiments, for dates typed without one.
                var calculator = new ExcelCalculator(document, version) { TimeProvider = new FixedClock(new DateTime(2026, 12, 12)) };
                Assert.True(calculator.TryEvaluate(new ExcelCellAddress(cell.Row, cell.Column), out var value));
                Assert.Equal(expected, Show(value));
                return;
            }
        }

        Assert.Fail($"No sample of Excel {release} holds {text}.");

        static string Show(ExcelValue value) => value.Kind switch
        {
            ExcelValueKind.Number => value.Number.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ExcelValueKind.Boolean => value.Boolean ? "TRUE" : "FALSE",
            ExcelValueKind.Empty => "",
            _ => value.ToString(),
        };
    }

    [Fact]
    public void LookupTextIndex_AReferenceToTextIsRefAndAValueIsValue()
    {
        // Excel 1.00 worked out HLOOKUP(D1,$D$1:$M$3,E1) with "Formula" in E1 as #REF!, the index cell compiled
        // reference-class, and with the text itself as #VALUE!; a WKS import, which leaves the cell value-class, gives
        // #VALUE! for the same formula (docs/Calculation.md, "Arrays").
        var excel = Load("Excel 1.00/Lookup Text Index");
        Assert.Equal(ExcelError.Reference, excel.Cells["B2"].Value.Error);
        Assert.Equal(ExcelError.Value, excel.Cells["B5"].Value.Error);

        var sheet = Load("Excel 1.00/Lookup Text Index");
        new ExcelCalculator(sheet).Recalculate();
        for (int row = 1; row < sheet.Cells.RowCount; row++)
        {
            Assert.Equal(excel.Cells[row, 1].Value, sheet.Cells[row, 1].Value);
        }
    }

    [Fact]
    public void Excel22_WritesACommandItLacksAsItsValue()
    {
        // Excel 2.2 opened the Excel 1.00 sample and saved it as BIFF2. Its Macintosh release has no PRINTER.SETUP,
        // so it saved each call as the formula's last result, FALSE (tBool 0).
        var original = Load("Formulas 1.0 Sheet 4");
        var excel = Biff2File.Read(File.ReadAllBytes(SampleFile("Excel 2.2/Formulas 1.0 Sheet 4 saved")));
        for (int row = 73; row <= 76; row++)
        {
            Assert.StartsWith("=PRINTER.SETUP", original.Cells[row, 1].Formula!.ToText(original), StringComparison.Ordinal);
            Assert.Equal([0x1D, 0x00], excel.Formulas[(row, 1)]);
        }
    }

    [Fact]
    public void Excel22_KeepsTheSkipsRecalculationCleared()
    {
        // {=IF(T1:T3>1,"y","n")}: Excel 1.00's recalculation clears the skips after an array formula's IF branches to
        // flags 00 (spec §15.2), and Excel 2.2 saves them so in BIFF2, an attribute with one byte of data.
        var excel = Biff2File.Read(File.ReadAllBytes(SampleFile("Excel 2.2/Array Formulas saved")));
        byte[] tokens = excel.ArrayFormulas[(29, 1)];
        Assert.Equal(2, tokens.AsSpan().Count<byte>([0x19, 0x00]));
        Assert.Equal(1, tokens.AsSpan().Count<byte>([0x19, 0x02]));
    }

    [Fact]
    public void Excel22_OpensTheRepairedCalcTypes04()
    {
        // Excel 2.2 could not open the sample while a lost sector had zeroed the table entries of A17:B24
        // (docs/Testing.md). Restored from Excel 1.00's save of the same sheet, it opens, and Excel 2.2 saves every
        // formula, the eight MATCH calls in B17:B24 among them.
        var original = Load("Excel 1.00/Calc Types 04");
        var excel = Biff2File.Read(File.ReadAllBytes(SampleFile("Excel 2.2/Calc Types 04 saved")));
        int formulas = 0;
        foreach (var entry in original.Cells.NonEmptyCells)
        {
            if (entry.GetCell().Formula is not null)
            {
                Assert.True(excel.Formulas.ContainsKey((entry.Row, entry.Column)), entry.Address.ToString());
                formulas++;
            }
        }

        Assert.Equal(formulas, excel.Formulas.Count);
        for (int row = 16; row <= 23; row++)
        {
            Assert.StartsWith("=MATCH(", original.Cells[row, 1].Formula!.ToText(original), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void Excel22_CallsHLookupWithAFixedArgumentCount()
    {
        // HLOOKUP takes exactly three arguments in Excel 1.x and 2.2, so Excel 2.2 calls it with tFunc (0x41 in value
        // class, function 101). BIFF8 calls it with tFuncVar, as it may take a fourth.
        var original = Load("Calc 2");
        Assert.Equal("=HLOOKUP(2,{1,2,3;4,5,6},2)", original.Cells["B105"].Formula!.ToText(original));
        var excel = Biff2File.Read(File.ReadAllBytes(SampleFile("Excel 2.2/Calc 2 saved")));
        Assert.Equal([0x41, 101], excel.Formulas[(104, 1)][^2..]);
    }

    // Excel 2.2 opened sample charts and saved them as BIFF2, whose chart records BIFF8 keeps with the same numbers
    // and layouts. Each test reads a record of its save and the same record of the .xls export (docs/Export.md).
    private static List<(int Number, byte[] Data)> Excel22Chart(string sample)
        => Biff2File.Records(File.ReadAllBytes(SampleFile("Excel 2.2/" + sample + " saved")));

    [Fact]
    public void Excel22_StackedLineChart_SetsTheStackedFlag()
    {
        // A stacked line chart: fStacked is bit 0 of the Line record (0x1018).
        const int line = 0x1018;
        var excel = Excel22Chart("Draw Stacked Line Labels").Single(record => record.Number == line).Data;
        var ours = ChartExportTests.ExportXls(ChartDocument.Load(SamplePath("Draw Stacked Line Labels"))).Single(record => record.Number == line).Data;
        Assert.Equal([0x01, 0x00], excel);
        Assert.Equal(excel, ours);
    }

    [Fact]
    public void Excel22_LogarithmicScale_KeepsItsExponents()
    {
        // Excel 1.00's fixed minimum of a logarithmic scale is 10^0.5; Excel 2.2 writes the exponent, 0.5, and sets
        // fLog (bit 5) in the ValueRange record (0x101F), as the export does.
        const int valueRange = 0x101F;
        var excel = Excel22Chart("Scale Log Fixed Minimum").Single(record => record.Number == valueRange).Data;
        var ours = ChartExportTests.ExportXls(ChartDocument.Load(SamplePath("Scale Log Fixed Minimum"))).Single(record => record.Number == valueRange).Data;
        Assert.Equal(0.5, BinaryPrimitives.ReadDoubleLittleEndian(excel));
        Assert.Equal(0.5, BinaryPrimitives.ReadDoubleLittleEndian(ours));
        Assert.NotEqual(0, BinaryPrimitives.ReadUInt16LittleEndian(excel.AsSpan(40)) & 0x20);
        Assert.NotEqual(0, BinaryPrimitives.ReadUInt16LittleEndian(ours.AsSpan(40)) & 0x20);
    }

    [Fact]
    public void Excel22_PieThatDoesNotVary_KeepsItsPulledOutSlice()
    {
        // The pie does not vary by category, yet its second slice is pulled out 25%: a DataFormat record (0x1006) for
        // point 1, then its PieFormat (0x100B). Excel 2.2 also writes the chart's automatic title, a Text linked to
        // the chart (ObjectLink 0x1027, object 1).
        const int dataFormat = 0x1006, pieFormat = 0x100B, objectLink = 0x1027;
        var chart = ChartDocument.Load(SamplePath("Draw Pie Exploded Point"));
        Assert.False(chart.MainChart.VaryByCategory);
        foreach (var records in new[] { Excel22Chart("Draw Pie Exploded Point"), ChartExportTests.ExportXls(chart) })
        {
            int point = -1;
            var explosions = new Dictionary<int, int>();
            foreach (var (number, data) in records)
            {
                if (number == dataFormat)
                {
                    point = BinaryPrimitives.ReadInt16LittleEndian(data);
                }
                else if (number == pieFormat)
                {
                    explosions[point] = BinaryPrimitives.ReadUInt16LittleEndian(data);
                }
            }

            Assert.Equal(25, explosions[1]);
            Assert.Contains(records, record => record.Number == objectLink && BinaryPrimitives.ReadUInt16LittleEndian(record.Data) == 1);
        }
    }

    [Fact]
    public void Excel22_FreeTextAndArrows_AreKept()
    {
        // Excel 2.2 keeps the chart's free text, "Break-even Point", as a Text record (0x1025) with no ObjectLink
        // (0x1027) among its children, and each of its two arrows as a record (0x102D) that later BIFF has no form for.
        // The export makes them shapes in the chart sheet's drawing: a text box with the text, and two lines.
        const int text = 0x1025, seriesText = 0x100D, objectLink = 0x1027, arrow = 0x102D, begin = 0x1033, end = 0x1034;
        var excel = Excel22Chart("Draw Arrow Heads");
        var free = new List<string>();
        int depth = 0;
        for (int i = 0; i < excel.Count; i++)
        {
            depth += excel[i].Number == begin ? 1 : excel[i].Number == end ? -1 : 0;
            if (excel[i].Number != text || depth != 1)
            {
                continue;
            }

            // The Text's children run from the Begin after it to the matching End.
            int inner = 0, j = i + 1;
            string? found = null;
            bool linked = false;
            do
            {
                inner += excel[j].Number == begin ? 1 : excel[j].Number == end ? -1 : 0;
                linked |= excel[j].Number == objectLink;
                if (excel[j].Number == seriesText)
                {
                    var data = excel[j].Data;
                    found = System.Text.Encoding.Latin1.GetString(data, 3, data[2]);
                }

                j++;
            }
            while (inner > 0);
            if (!linked && found is not null)
            {
                free.Add(found);
            }
        }

        Assert.Equal(["Break-even Point"], free);
        Assert.Equal(2, excel.Count(record => record.Number == arrow));
        var (types, texts) = ChartExportTests.Drawing(ChartExportTests.ExportXls(ChartDocument.Load(SamplePath("Draw Arrow Heads"))));
        Assert.Equal(free, texts);
        Assert.Equal(2, types.Count(type => type == ChartExportTests.LineShape));
    }

    [Fact]
    public void NameTexts_QuotesTheDocumentsExcelQuotes()
    {
        // GET.FORMULA in Excel 1.00 gave these, but for the names A1 and R1C1: its text is in R1C1 style, where it quotes R1C1 and not A1.
        string[] documents = ["'1984'", "'1984 a'", "'3rd'", "'.5'", "'_x'", "Budget", "'A1'", "R1C1", "'TRUE'", "SUM", "B.C", "B_C", "Caf\u00e9"];
        var document = ExcelDocument.Load(SamplePath("Name Texts"));
        for (int row = 0; row < documents.Length; row++)
        {
            Assert.Equal($"={documents[row]}!$A$1", document.Cells[row, 0].Formula!.ToText(document));
        }

        // Array constants show their numbers as General does, with 14 digits.
        string[] arrays = ["{0.00001}", "{0.1,0.3}", "{100000000000000000000}", "{123456789012340}", "{0.0000000001}", "{0.000123}", "{1E+100}",
            "{0.33333333333333}", "{12345678901}", "{100000000000}", "{-1.5}"];
        for (int i = 0; i < arrays.Length; i++)
        {
            Assert.Equal("=" + arrays[i], document.Cells[documents.Length + i, 0].Formula!.ToText(document));
        }
    }

    [Fact]
    public void ConstantTexts_ShowNumbersAsExcelDoes()
    {
        // GET.FORMULA's text in Excel 1.00 for each number of the file, as a constant in column A and an array in B.
        string[] numbers = File.ReadAllLines(Path.Combine(AppContext.BaseDirectory, "Data", "constant-texts.txt"));
        var document = ExcelDocument.Load(SamplePath("Constant Texts"));
        Assert.Equal(84, numbers.Length);
        for (int row = 0; row < numbers.Length; row++)
        {
            Assert.Equal($"={numbers[row]}*1", document.Cells[row, 0].Formula!.ToText(document));
            Assert.Equal($"={{{numbers[row]}}}", document.Cells[row, 1].Formula!.ToText(document));
        }
    }
}
