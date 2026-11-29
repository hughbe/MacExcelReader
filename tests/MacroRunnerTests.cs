namespace MacExcelReader.Tests;

public class MacroRunnerTests
{
    // A macro sheet whose Go macro at C1 runs the given formulas down column C, on a worksheet with 10 in A1.
    private static (ExcelMacroRunner Runner, ExcelDocument Sheet) Build(params string[] steps)
    {
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$C$1", default, macros);
        macros.Names.Add(go);
        for (int i = 0; i < steps.Length; i++)
        {
            macros.Cells[i, 2].SetFormula(ExcelFormula.Parse(steps[i], macros));
        }

        var sheet = ExcelDocument.CreateWorksheet();
        sheet.Cells["A1"].SetNumber(10);
        return (new ExcelMacroRunner(macros) { ActiveDocument = sheet }, sheet);
    }

    [Theory]
    [InlineData("=R[-1]C+1", "A2", "=A1+1", "11")]                 // R1C1 text, relative to the cell it goes in
    [InlineData("=SUM(R1C1:R1C1)*2", "A2", "=SUM($A$1:$A$1)*2", "20")]
    [InlineData("=R1", "B2", "=$1:$1", "0")]                        // a whole row: B1 seen from B2
    [InlineData("=\"R1C1\"&RC[-1]", "B2", "=\"R1C1\"&A2", "R1C1")]  // quoted text is left alone
    public void Formula_ReadsR1C1Text(string text, string cell, string a1, string value)
    {
        var (runner, sheet) = Build($"=SELECT(!${cell[0]}${cell[1..]})", $"=FORMULA(\"{text.Replace("\"", "\"\"")}\")", "=RETURN()");
        Assert.True(runner.Run("Go"));
        Assert.Equal(a1, sheet.Cells[cell].Formula!.ToText(sheet));
        Assert.Equal(value, sheet.Cells[cell].Value.ToString());
    }

    [Theory]
    [InlineData("=$A$1*2")]                                         // A1 references are refused
    [InlineData("=R[-5]C")]                                         // off the sheet
    [InlineData("=1+")]
    public void Formula_RefusesWhatIsNotAnR1C1Formula(string text)
    {
        var (runner, sheet) = Build("=SELECT(!$B$2)", $"=FORMULA(\"{text}\")", "=RETURN()");
        Assert.True(runner.Run("Go"));
        Assert.False(sheet.Cells.Find(ExcelCellAddress.Parse("B2"))?.HasValue ?? false);
    }

    [Theory]
    [InlineData("12.5", "12.5", 0)]
    [InlineData("hello", "hello", 0)]
    [InlineData("TRUE", "TRUE", 0)]
    [InlineData("1/2/84", "29221", 10)]                             // a date, shown m/d/yy
    public void Formula_EntersTypedValues(string text, string value, int format)
    {
        var (runner, sheet) = Build("=SELECT(!$B$1)", $"=FORMULA(\"{text}\")", "=RETURN()");
        Assert.True(runner.Run("Go"));
        Assert.Equal(value, sheet.Cells["B1"].Value.ToString());
        Assert.Equal(format, sheet.Cells["B1"].NumberFormat);
    }

    [Fact]
    public void Macro_LoopsDefinesNamesAndClears()
    {
        // A GOTO loop fills B1:B3 with 1, 4, 9; Total names A1 and B4 uses it; CLEAR(3) empties B2; Gone is deleted.
        var (runner, sheet) = Build(
            "=SET.VALUE(Z1,0)",
            "=SET.VALUE(Z1,Z1+1)",
            "=SELECT(OFFSET(!$B$1,Z1-1,0))",
            "=FORMULA(Z1*Z1)",
            "=IF(Z1<3,GOTO(C2))",
            "=DEFINE.NAME(\"Total\",!$A$1)",
            "=DEFINE.NAME(\"Gone\",\"=1\")",
            "=SELECT(!$B$4)",
            "=FORMULA(\"=Total*2+Gone\")",
            "=DELETE.NAME(\"Gone\")",
            "=SELECT(!$B$2:$B$3,!$B$2)",
            "=CLEAR(3)",
            "=RETURN()");
        Assert.True(runner.Run("Go"));
        Assert.Equal("1", sheet.Cells["B1"].Value.ToString());
        Assert.False(sheet.Cells["B2"].HasValue);
        Assert.False(sheet.Cells["B3"].HasValue);                  // CLEAR clears the whole selection
        Assert.Equal("#NAME?", sheet.Cells["B4"].Value.ToString());
        Assert.Equal("$A$1", sheet.Names.Single(n => n.Name == "Total").GetDefinitionText(sheet));
        Assert.Equal(new ExcelCellAddress(1, 1), runner.ActiveCell);
        Assert.Equal(2, runner.Selection[0].LastRow - runner.Selection[0].FirstRow + 1);
    }

    [Fact]
    public void FillAndPaste_MoveRelativeReferences()
    {
        // A1 10; B1 =A1*2 filled down to B3 and right to D1; B1 copied up off the sheet is #REF!.
        var (runner, sheet) = Build(
            "=SELECT(!$B$1)", "=FORMULA(\"=RC[-1]*2+R1C1\")",
            "=SELECT(!$B$1:$B$3)", "=FILL.DOWN()",
            "=SELECT(!$B$1:$D$1)", "=FILL.RIGHT()",
            "=SELECT(!$B$2)", "=COPY()", "=SELECT(!$E$1)", "=PASTE()",
            "=SELECT(!$F$2)", "=FORMULA(\"=R[-1]C+1\")", "=COPY()", "=SELECT(!$F$1)", "=PASTE()",
            "=RETURN()");
        Assert.True(runner.Run("Go"));
        Assert.Equal("=A2*2+$A$1", sheet.Cells["B2"].Formula!.ToText(sheet));
        Assert.Equal("=C1*2+$A$1", sheet.Cells["D1"].Formula!.ToText(sheet));
        Assert.Equal("=D1*2+$A$1", sheet.Cells["E1"].Formula!.ToText(sheet));     // up a row and across three
        Assert.Equal("=#REF!+1", sheet.Cells["F1"].Formula!.ToText(sheet));       // a reference moved off the sheet
    }

    [Fact]
    public void CutAndPaste_CarriesReferencesAlong()
    {
        var (runner, sheet) = Build(
            "=SELECT(!$B$1)", "=FORMULA(\"=SUM(R1C1:R2C1)\")",
            "=SELECT(!$A$2)", "=FORMULA(5)",
            "=SELECT(!$A$1:$A$2)", "=CUT()", "=SELECT(!$D$5)", "=PASTE()",
            "=RETURN()");
        Assert.True(runner.Run("Go"));
        Assert.Equal("=SUM($D$5:$D$6)", sheet.Cells["B1"].Formula!.ToText(sheet));
        Assert.Equal("15", sheet.Cells["B1"].Value.ToString());
        Assert.False(sheet.Cells["A1"].HasValue);
    }

    [Theory]
    [InlineData("=SELECT(!$2:$2)", "=INSERT()", "=SUM($A$1:$A$4)", "=$A$4")]      // a row inserted inside the range
    [InlineData("=SELECT(!$2:$2)", "=EDIT.DELETE()", "=SUM($A$1:$A$2)", "=$A$2")] // a row deleted from it
    [InlineData("=SELECT(!$3:$3)", "=EDIT.DELETE()", "=SUM($A$1:$A$2)", "=#REF!")] // the cell referred to deleted
    [InlineData("=SELECT(!$A$2)", "=INSERT(2)", "=SUM($A$1:$A$4)", "=$A$4")]      // cells shifted down in column A
    [InlineData("=SELECT(!$B$2)", "=INSERT(2)", "=SUM($A$1:$A$3)", "=$A$3")]      // in column B: A is left alone
    public void InsertAndDelete_MoveReferences(string select, string command, string sum, string single)
    {
        // A1:A3 1, 2, 3; C1 =SUM(A1:A3); D1 =A3.
        var (runner, sheet) = Build(
            "=SELECT(!$A$2)", "=FORMULA(2)", "=SELECT(!$A$3)", "=FORMULA(3)",
            "=SELECT(!$C$1)", "=FORMULA(\"=SUM(R1C1:R3C1)\")", "=SELECT(!$D$1)", "=FORMULA(\"=R3C1\")",
            select, command, "=RETURN()");
        sheet.Cells["A1"].SetNumber(1);
        Assert.True(runner.Run("Go"));
        var sumCell = sheet.Cells.NonEmptyCells.Select(c => c.GetCell()).First(c => c.Formula?.ToText(sheet).StartsWith("=SUM", StringComparison.Ordinal) == true);
        Assert.Equal(sum, sumCell.Formula!.ToText(sheet));
        Assert.Contains(sheet.Cells.NonEmptyCells, c => c.GetCell().Formula?.ToText(sheet) == single);
    }

    [Fact]
    public void Formats_ApplyToTheSelection()
    {
        var (runner, sheet) = Build(
            "=SELECT(!$A$1:$A$2)", "=FORMAT.NUMBER(\"0.00\")", "=STYLE(TRUE,FALSE)", "=ALIGNMENT(3)",
            "=SELECT(!$B$1)", "=FORMAT.NUMBER(\"0.0%\")",
            "=SELECT(!$A$2)", "=CLEAR(2)",
            "=RETURN()");
        Assert.True(runner.Run("Go"));
        Assert.Equal(2, sheet.Cells["A1"].NumberFormat);                         // the built-in 0.00
        Assert.True(sheet.Cells["A1"].Bold);
        Assert.Equal(ExcelAlignment.Center, sheet.Cells["A1"].Alignment);
        Assert.Equal(ExcelNumberFormat.BuiltIn.Count, sheet.Cells["B1"].NumberFormat); // a new format, added
        Assert.Equal(0, sheet.Cells["A2"].NumberFormat);
        Assert.False(sheet.Cells["A2"].Bold);
        Assert.Equal("10", sheet.Cells["A1"].Value.ToString());
    }

    [Fact]
    public void Run_IsFalseForCommandsTheRunnerDoesNotCarryOut()
    {
        var (runner, sheet) = Build("=SELECT(!$B$1)", "=FORMULA(\"before\")", "=PRINT()", "=FORMULA(\"after\")", "=RETURN()");
        Assert.False(runner.Run("Go"));
        Assert.Equal("before", sheet.Cells["B1"].Value.ToString());
    }
}
