using System.Buffers;
using MacExcelReader.Charts;
using Xunit;

namespace MacExcelReader.Tests;

/// <summary>
/// The language and release reaching every place that reads or writes text: commands that build formulas as text, the
/// database criteria, TEXT, PAGE.SETUP, the WKS export, new charts and the formatter.
/// </summary>
public class LanguageReachTests
{
    // A macro sheet whose Go macro at C1 runs the steps down column C, in the release and language given, on a sheet.
    private static ExcelMacroRunner Run(ExcelDocument sheet, ExcelVersion version, ExcelLanguage language, params string[] steps)
    {
        var macros = ExcelDocument.CreateMacroSheet(language);
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$C$1", default, macros, version, ExcelLanguage.English);
        macros.Names.Add(go);
        for (int i = 0; i < steps.Length; i++)
        {
            macros.Cells[i, 2].SetFormula(ExcelFormula.Parse(steps[i], macros, version, language: ExcelLanguage.English));
        }

        var runner = new ExcelMacroRunner(macros, version, language) { MacroError = TestData.Continue, ActiveDocument = sheet };
        Assert.True(runner.Run("Go"));
        return runner;
    }

    [Fact]
    public void PasteSpecial_CombinesFormulasWithTheReleasesFunctions()
    {
        // CODE is Excel 1.5's: pasting =CODE("A") added onto =CODE("B") compiles the combined formula with 1.5's
        // functions, not as a call to an undefined name.
        var sheet = ExcelDocument.CreateWorksheet();
        sheet.Cells["A1"].SetFormula(ExcelFormula.Parse("=CODE(\"A\")", sheet, ExcelVersion.Excel150));
        sheet.Cells["A2"].SetFormula(ExcelFormula.Parse("=CODE(\"B\")", sheet, ExcelVersion.Excel150));
        Run(sheet, ExcelVersion.Excel150, ExcelLanguage.English, "=SELECT(!A1)", "=COPY()", "=SELECT(!A2)", "=PASTE.SPECIAL(2,2)", "=RETURN()");

        Assert.Equal("=(CODE(\"B\"))+(CODE(\"A\"))", sheet.Cells["A2"].Formula!.ToText(sheet));
        Assert.True(new ExcelCalculator(sheet, ExcelVersion.Excel150).TryEvaluate(ExcelCellAddress.Parse("A2"), out var value));
        Assert.Equal(131.0, value.Number);
    }

    [Fact]
    public void PasteSpecial_CombinesFrenchFormulas()
    {
        var sheet = ExcelDocument.CreateWorksheet(ExcelLanguage.French);
        sheet.Cells["A1"].SetFormula(ExcelFormula.Parse("=ABS(-1)", sheet, ExcelVersion.Excel101, language: ExcelLanguage.English));
        sheet.Cells["A2"].SetFormula(ExcelFormula.Parse("=SOMME(2,3)", sheet, ExcelVersion.Excel101));
        Run(sheet, ExcelVersion.Excel101, ExcelLanguage.French, "=SELECT(!A1)", "=COPY()", "=SELECT(!A2)", "=PASTE.SPECIAL(2,2)", "=RETURN()");

        Assert.Equal("=(SOMME(2,3))+(ABS(-1))", sheet.Cells["A2"].Formula!.ToText(sheet, ExcelLanguage.French));
    }

    [Theory]
    [InlineData("VRAI", 101)]
    [InlineData("vrai", 101)]
    [InlineData("FAUX", 10)]
    [InlineData("#VALEUR!", 1000)]
    [InlineData("TRUE", 0)]
    public void DatabaseCriteria_ReadLogicalValuesAndErrorsInTheLanguage(string criterion, double sum)
    {
        // A criterion typed as text is read as a typed entry is, so the French 1.01 reads VRAI as TRUE and #VALEUR! as
        // the error, and TRUE as text, which no logical value matches.
        var sheet = ExcelDocument.CreateWorksheet(ExcelLanguage.French);
        sheet.Cells["A1"].SetText("X");
        sheet.Cells["B1"].SetText("N");
        (ExcelValue X, double N)[] rows = [(true, 1), (false, 10), (true, 100), (ExcelValue.FromError(ExcelError.Value), 1000)];
        for (int i = 0; i < rows.Length; i++)
        {
            var (x, n) = rows[i];
            if (x.Kind == ExcelValueKind.Error)
            {
                sheet.Cells[i + 1, 0].SetError(x.Error);
            }
            else
            {
                sheet.Cells[i + 1, 0].SetBoolean(x.Boolean);
            }

            sheet.Cells[i + 1, 1].SetNumber(n);
        }

        sheet.Cells["D1"].SetText("X");
        sheet.Cells["D2"].SetText(criterion);
        var formula = ExcelFormula.Parse("=DSUM(A1:B5,2,D1:D2)", sheet, ExcelVersion.Excel101, language: ExcelLanguage.English);

        Assert.True(new ExcelCalculator(sheet, ExcelVersion.Excel101).TryEvaluate(formula, ExcelCellAddress.Parse("F1"), out var value));
        Assert.Equal(sum, value.Number);
    }

    [Fact]
    public void Text_GivesALogicalValueBackInTheLanguage()
    {
        // Excel 1.5's TEXT gives TRUE back as text; a calculator given the French words gives VRAI.
        var sheet = ExcelDocument.CreateWorksheet();
        var formula = ExcelFormula.Parse("=TEXT(TRUE,\"0\")", sheet, ExcelVersion.Excel150, language: ExcelLanguage.English);

        Assert.True(new ExcelCalculator(sheet, ExcelVersion.Excel150, ExcelLanguage.French).TryEvaluate(formula, default, out var value));
        Assert.Equal("VRAI", value.Text);
    }

    [Fact]
    public void PageSetup_StoresTheGridlinesAsTheLanguagesText()
    {
        var sheet = ExcelDocument.CreateWorksheet(ExcelLanguage.French);
        Run(sheet, ExcelVersion.Excel101, ExcelLanguage.French, "=PAGE.SETUP(,,,,,,TRUE,FALSE)", "=RETURN()");

        Assert.Equal("FAUX", sheet.PrintSetup!.PrinterMessage);
    }

    [Fact]
    public void ExportWks_WritesTheQueryRangeOfTheLanguagesDatabase()
    {
        // The French 1.01's database and criteria are Base_de_données and Critères; the export finds them by those names
        // and the import names the query range the same way.
        var sheet = ExcelDocument.CreateWorksheet(ExcelLanguage.French);
        sheet.Cells["A1"].SetText("X");
        sheet.Cells["A2"].SetNumber(1);
        sheet.Cells["C1"].SetText("X");
        sheet.Cells["C2"].SetNumber(1);
        sheet.FindName(ExcelLanguage.French.DatabaseName)!.SetDefinition("=$A$1:$A$2", sheet, ExcelVersion.Excel101);
        sheet.FindName(ExcelLanguage.French.CriteriaName)!.SetDefinition("=$C$1:$C$2", sheet, ExcelVersion.Excel101);
        var buffer = new ArrayBufferWriter<byte>();
        sheet.ExportWks(buffer, ExcelVersion.Excel101);

        var read = ExcelDocument.ImportWks(buffer.WrittenSpan, new ExcelImportOptions { Version = ExcelVersion.Excel101 });
        Assert.Equal("$A$1:$A$2", read.FindName(ExcelLanguage.French.DatabaseName)!.GetDefinitionText(read));
        Assert.Equal("$C$1:$C$2", read.FindName(ExcelLanguage.French.CriteriaName)!.GetDefinitionText(read));
    }

    [Fact]
    public void NewChart_ShowsNumberCategoriesInTheLanguagesFormats()
    {
        // Categories that include text are kept as text, a number in its format: the French 1.01's currency format 5
        // puts the symbol after the number.
        var sheet = ExcelDocument.CreateWorksheet(ExcelLanguage.French);
        sheet.Cells["A2"].SetText("x");
        sheet.Cells["A3"].SetNumber(5);
        sheet.Cells["A3"].NumberFormat = 5;
        sheet.Cells["B1"].SetText("S");
        sheet.Cells["B2"].SetNumber(1);
        sheet.Cells["B3"].SetNumber(2);

        var english = ChartDocument.CreateFromRange(sheet, ExcelRange.Parse("A1:B3"), "Feuille", ExcelVersion.Excel100);
        var french = ChartDocument.CreateFromRange(sheet, ExcelRange.Parse("A1:B3"), "Feuille", ExcelVersion.Excel101);
        Assert.Equal(["x", ExcelValueFormatter.Format(5, 5)], english.Series[0].CategoryTexts);
        Assert.Equal(["x", ExcelValueFormatter.Format(5, 5, null, ExcelVersion.Excel101)], french.Series[0].CategoryTexts);
        Assert.NotEqual(english.Series[0].CategoryTexts[1], french.Series[0].CategoryTexts[1]);
    }

    [Fact]
    public void FormatCell_ShowsLogicalValuesAndErrorsInTheLanguage()
    {
        var sheet = ExcelDocument.CreateWorksheet();
        sheet.Cells["A1"].SetBoolean(true);
        sheet.Cells["A2"].SetError(ExcelError.Value);

        Assert.Equal("VRAI", ExcelValueFormatter.FormatCell(sheet.Cells["A1"], sheet, ExcelLanguage.French));
        Assert.Equal("#VALEUR!", ExcelValueFormatter.FormatCell(sheet.Cells["A2"], sheet, ExcelLanguage.French));
        Assert.Equal("TRUE", ExcelValueFormatter.FormatCell(sheet.Cells["A1"], sheet));

        Span<char> text = stackalloc char[16];
        Assert.True(ExcelValueFormatter.TryFormatCell(sheet.Cells["A2"], sheet, text, out int written, ExcelLanguage.French));
        Assert.Equal("#VALEUR!", text[..written].ToString());
    }
}
