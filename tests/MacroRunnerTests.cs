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
        return (new ExcelMacroRunner(macros) { MacroError = TestData.Continue, ActiveDocument = sheet }, sheet);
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

    [Theory]
    [InlineData(1, true, "TRUE")]
    [InlineData(1, false, "FALSE")]                                 // Cancel
    [InlineData(2, false, "TRUE")]                                  // a note has only OK
    public void Alert_AsksTheHost(int type, bool answer, string value)
    {
        var (runner, sheet) = Build("=SELECT(!$B$1)", $"=FORMULA(ALERT(\"Go on?\",{type}))", "=RETURN()");
        (string, ExcelAlertType)? asked = null;
        runner.Alert = (message, kind) => { asked = (message, kind); return answer; };
        Assert.True(runner.Run("Go"));
        Assert.Equal(("Go on?", (ExcelAlertType)type), asked);
        Assert.Equal(value, sheet.Cells["B1"].Value.ToString());
    }

    [Theory]
    [InlineData(1, "12.5", "12.5")]
    [InlineData(2, "12", "12")]                                     // a number, as text
    [InlineData(1, "abc|9", "9")]                                   // asked again after an answer the type cannot take
    [InlineData(7, "5", "5")]                                       // a type taking text keeps the text
    [InlineData(1, "=2+3", "5")]                                    // a formula is worked out
    [InlineData(16, "#N/A", "#VALUE!")]
    [InlineData(4, "true", "TRUE")]
    [InlineData(1, null, "FALSE")]                                  // Cancel
    public void Input_ReadsTheAnswerAsItsType(int type, string? answer, string value)
    {
        var (runner, sheet) = Build("=SET.VALUE(Z1,INPUT(\"How many?\"," + type + ",\"Count\"))", "=SELECT(!$B$1)", "=FORMULA(IF(ISERROR(Z1),\"#VALUE!\",Z1&\"\"))", "=RETURN()");
        var answers = answer is null ? new Queue<string?>([null]) : new Queue<string?>(answer.Split('|'));
        runner.Input = (prompt, kind, title) => prompt == "How many?" && (int)kind == type && title == "Count" ? answers.Dequeue() : "wrong";
        Assert.True(runner.Run("Go"));
        Assert.Equal(value, sheet.Cells["B1"].Value.ToString());
    }

    [Fact]
    public void DocumentsWindowsAndLinks_ComeFromTheWindows()
    {
        var (runner, sheet) = Build(
            "=SELECT(!$B$1)", "=FORMULA(INDEX(DOCUMENTS(),1))",
            "=SELECT(!$B$2)", "=FORMULA(INDEX(WINDOWS(),1))",
            "=SELECT(!$B$3)", "=FORMULA(COLUMNS(LINKS()))",
            "=SELECT(!$B$4)", "=FORMULA(INDEX(LINKS(),1))",
            "=SET.NAME(\"There\",!$A$1)", "=SELECT(!$B$5)", "=FORMULA(\"N\"&GET.NAME(\"There\"))",
            "=RETURN()");
        sheet.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        sheet.ExternalDocuments.Add(new ExcelExternalDocument("Budget"));
        runner.Windows.AddRange(["Sheet", "Budget", "Assets"]);
        Assert.True(runner.Run("Go"));
        Assert.Equal("Assets", sheet.Cells["B1"].Value.ToString());   // in name order
        Assert.Equal("Sheet", sheet.Cells["B2"].Value.ToString());    // the front window
        Assert.Equal("1", sheet.Cells["B3"].Value.ToString());        // the active-sheet entry is not a link
        Assert.Equal("Budget", sheet.Cells["B4"].Value.ToString());
        Assert.Equal("N=Sheet!R1C1", sheet.Cells["B5"].Value.ToString()); // SET.NAME's reference to the active sheet
    }

    [Theory]
    [InlineData("=FORMULA(INDEX(DOCUMENTS(),1))")]                  // what is open is not known
    [InlineData("=FORMULA(ALERT(\"Go on?\",1))")]                   // nobody to answer
    [InlineData("=FORMULA(INPUT(\"How many?\",1))")]
    public void Run_IsFalseForWhatTheHostCannotAnswer(string step)
    {
        var (runner, _) = Build("=SELECT(!$B$1)", step, "=RETURN()");
        Assert.False(runner.Run("Go"));
    }

    [Fact]
    public void SetName_DefinesAndDeletesNamesOnTheMacroSheet()
    {
        var (runner, _) = Build(
            "=SET.NAME(\"Rate\",1/3)", "=SET.NAME(\"Cells\",Z1:Z2)", "=SET.NAME(\"Word\",\"say \"\"hi\"\"\")",
            "=SET.NAME(\"Gone\",1)", "=SET.NAME(\"Gone\")", "=RETURN()");
        Assert.True(runner.Run("Go"));
        var macros = runner.MacroSheet;
        Assert.True(new ExcelCalculator(macros).TryEvaluate(ExcelFormula.Parse("=Rate*3-1", macros), default, out var rate));
        Assert.Equal(0, rate.Number);                                  // 1/3 to its last digit
        Assert.Equal("$Z$1:$Z$2", macros.FindName("Cells")!.GetDefinitionText(macros));
        Assert.Equal("\"say \"\"hi\"\"\"", macros.FindName("Word")!.GetDefinitionText(macros));
        Assert.True(macros.FindName("Gone")!.Definition.IsEmpty);
    }

    [Theory]
    [InlineData("r")]                                               // R1C1: the current row
    [InlineData("r2")]                                              // A1: cell R2, and R1C1: row 2
    [InlineData("C3")]
    [InlineData("R1C1")]
    [InlineData("AB12")]
    public void SetName_RefusesANameThatReadsAsAReference(string name)
    {
        var (runner, _) = Build($"=SET.VALUE(Z1,ISERROR(SET.NAME(\"{name}\",5)))", "=RETURN()");
        Assert.True(runner.Run("Go"));
        Assert.Equal("TRUE", runner.GetMacroValue(ExcelCellAddress.Parse("Z1")).ToString());
        Assert.Null(runner.MacroSheet.FindName(name));
    }

    [Fact]
    public void Mac_AnswersWhatOnlyTheMacKnows()
    {
        // GET.WORKSPACE and GET.DOCUMENT(2) as Excel 1.5 gave them on a Mac Plus (Macro Get), from what the host tells the runner.
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$C$1", default, macros);
        macros.Names.Add(go);
        string[] steps = ["=SET.VALUE(Z1,GET.WORKSPACE(13))", "=SET.VALUE(Z2,GET.WORKSPACE(14))", "=SET.VALUE(Z3,GET.WORKSPACE(16))",
            "=SET.VALUE(Z4,GET.WORKSPACE(17))", "=SET.VALUE(Z5,GET.WORKSPACE(18))", "=SET.VALUE(Z6,GET.DOCUMENT(2))", "=RETURN()"];
        for (int i = 0; i < steps.Length; i++)
        {
            macros.Cells[i, 2].SetFormula(ExcelFormula.Parse(steps[i], macros, ExcelVersion.Excel150));
        }

        var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel150) { MacroError = TestData.Continue, ActiveDocument = ExcelDocument.CreateWorksheet() };
        runner.Windows.Add("GW");
        Assert.False(runner.Run("Go"));                                 // nothing known yet

        runner.Mac.ScreenWidth = 512;
        runner.Mac.ScreenHeight = 305;
        runner.Mac.FreeMemory = 856;
        runner.Mac.TotalMemory = 911;
        runner.Mac.Coprocessor = false;
        runner.Mac.DocumentFolder = name => name == "GW" ? "Test" : null;
        Assert.True(runner.Run("Go"));
        Assert.Equal(["512", "305", "856", "911", "FALSE", "Test"], Enumerable.Range(1, 6).Select(row => runner.GetMacroValue(ExcelCellAddress.Parse("Z" + row)).ToString()));
    }

    [Fact]
    public void Run_IsFalseForCommandsTheRunnerDoesNotCarryOut()
    {
        var (runner, sheet) = Build("=SELECT(!$B$1)", "=FORMULA(\"before\")", "=TABLE(!$C$1)", "=FORMULA(\"after\")", "=RETURN()");
        Assert.False(runner.Run("Go"));
        Assert.Equal("before", sheet.Cells["B1"].Value.ToString());
    }

    [Fact]
    public void Undo_TakesBackTheLastCommandAndThenRedoesIt()
    {
        // One level: UNDO puts the cell back, a second UNDO enters it again, and the command's selection comes back
        // (`Undo Probes`, Excel 1.00 and 1.5).
        var (runner, sheet) = Build("=SELECT(!$B$1)", "=FORMULA(\"1\")", "=FORMULA(\"2\")", "=SELECT(!$D$4)", "=UNDO()",
            "=SET.VALUE($Z$1,GET.FORMULA(!$B$1))", "=UNDO()", "=RETURN()");
        Assert.True(runner.Run("Go"));
        Assert.Equal("1", runner.GetMacroValue(ExcelCellAddress.Parse("Z1")).ToString());
        Assert.Equal("2", sheet.Cells["B1"].Value.ToString());
        Assert.Equal(ExcelCellAddress.Parse("B1"), runner.ActiveCell);
    }

    [Fact]
    public void Print_HandsTheHostThePagesInRange()
    {
        // PRINT prints the pages from its first to its last that the sheet has, every one for each copy, and a feed left
        // out is the last PRINT's (51.07, 51.1c in 1.00). Three pages of 48 rows here; pages 4 to 9 print nothing.
        var (runner, sheet) = Build("=PRINT(2,2,3,2,2)", "=PRINT(1)", "=PRINT(1,,,1,1)", "=PRINT(2,4,9)", "=RETURN()");
        sheet.Cells["A60"].SetText("second");
        sheet.Cells["A110"].SetText("third");
        var jobs = new List<ExcelPrintJob>();
        runner.Print = jobs.Add;
        Assert.True(runner.Run("Go"));
        Assert.Equal(
            [([2, 3], 2, true), ([1, 2, 3], 1, true), ([1, 2, 3], 1, false)],
            jobs.Select(job => (job.Pages.Select(page => page.Number).ToArray(), job.Copies, job.ManualFeed)));
        Assert.All(jobs, job => Assert.False(job.Preview));
        Assert.Equal(Rendering.ExcelPrintPreview.GetPrintedPage(sheet, 2, new() { Title = "Worksheet1", Time = jobs[0].Time }), jobs[0].GetPicture(jobs[0].Pages[0]));
    }

    [Fact]
    public void Print_HandsTheHostTheActiveChartsPage()
    {
        // A chart prints on one page whatever PRINT's range, every copy its page 1 (51.07, 51.34 in 1.00); the host draws
        // it with the System's fonts.
        var (runner, sheet) = Build("=SELECT(!$A$1:$B$3)", "=NEW(2)", "=PRINT(2,5,9,3)", "=RETURN()");
        sheet.Cells["A2"].SetNumber(20);
        sheet.Cells["B1"].SetNumber(30);
        sheet.Cells["B2"].SetNumber(40);
        runner.Windows.Add("Sales");
        var jobs = new List<ExcelPrintJob>();
        runner.Print = jobs.Add;
        Assert.True(runner.Run("Go"));
        var job = Assert.Single(jobs);
        Assert.Same(runner.ActiveChart, job.Chart);
        Assert.Null(job.Document);
        Assert.Equal(1, Assert.Single(job.Pages).Number);
        Assert.Equal(3, job.Copies);
        Assert.Equal("Chart1", job.Title);
        Assert.Throws<InvalidOperationException>(() => job.GetPicture(job.Pages[0]));
    }

    [Fact]
    public void GetWindow_GivesAHiddenPanesFirstColumnAndRow()
    {
        // 4e.01 in 1.5: a split the window has no room for (negative, spec §13) still counts as making panes. The shown
        // panes reach across the window, and the hidden ones' last column and row are their first.
        string[] Values(short across, short down)
        {
            var (runner, sheet) = Build();
            var macros = runner.MacroSheet;
            string[] formulas = ["=INDEX(GET.WINDOW(15),1)", "=INDEX(GET.WINDOW(15),2)", "=INDEX(GET.WINDOW(16),1)", "=INDEX(GET.WINDOW(16),3)"];
            for (int i = 0; i < formulas.Length; i++)
            {
                macros.SetArrayFormula(new ExcelRange(new ExcelCellAddress(i, 2), new ExcelCellAddress(i, 2)), formulas[i], ExcelVersion.Excel150);
            }

            macros.Cells["C5"].SetFormula(ExcelFormula.Parse("=RETURN()", macros));

            var window = sheet.Windows[0];
            sheet.State.CachedRowHeight = 13;
            (window.Top, window.Left, window.Bottom, window.Right) = (40, 0, 240, 400);
            (window.HorizontalSplit, window.VerticalSplit) = (across, down);
            (window.LeftColumnRightPanes, window.TopRowLowerPanes) = (4, 9);
            runner.Windows.Add("Sheet");
            Assert.True(runner.Run("Go"));
            return [.. new[] { "C1", "C2", "C3", "C4" }.Select(cell => runner.GetMacroValue(ExcelCellAddress.Parse(cell)).ToString())];
        }

        var hidden = Values(-190, -390);
        Assert.Equal("5", hidden[1]);
        Assert.Equal("10", hidden[3]);
        var shown = Values(100, 200);
        Assert.True(double.Parse(hidden[0]) > double.Parse(shown[0]));
        Assert.True(double.Parse(hidden[2]) > double.Parse(shown[2]));
    }
}
