using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// A command macro's state: the runner, whose active document and selection the commands change.
/// </summary>
internal sealed partial class CommandSession(ExcelMacroRunner runner)
{
    public ExcelMacroRunner Runner { get; } = runner;

    private static bool Contains(ReadOnlySpan<ExcelRange> ranges, ExcelCellAddress cell)
    {
        foreach (var range in ranges)
        {
            if (range.Contains(cell))
            {
                return true;
            }
        }

        return false;
    }

    public ExcelCalculator? Active => Runner.ActiveDocument is { } document ? Runner.CalculatorFor(document) : null;

    public static bool Handles(FunctionNumber number) => number is
            FunctionNumber.Formula or FunctionNumber.FormatNumber or FunctionNumber.Alignment or FunctionNumber.Style or
            FunctionNumber.Clear or FunctionNumber.EditDelete or FunctionNumber.Insert or FunctionNumber.Cut or
            FunctionNumber.Copy or FunctionNumber.Paste or FunctionNumber.FillRight or FunctionNumber.FillDown or
            FunctionNumber.Error or FunctionNumber.Select or FunctionNumber.DefineName or FunctionNumber.Echo or
            FunctionNumber.DeleteName or FunctionNumber.CalculateNow or FunctionNumber.Run or FunctionNumber.Message or
            FunctionNumber.ActiveCell or FunctionNumber.Selection or FunctionNumber.Beep or FunctionNumber.Documents or
            FunctionNumber.Windows or FunctionNumber.Links or FunctionNumber.Alert or FunctionNumber.Input or FunctionNumber.DialogBox or
            FunctionNumber.Move or FunctionNumber.Size or FunctionNumber.ColumnWidth or FunctionNumber.Border or
            FunctionNumber.CellProtection or FunctionNumber.Font or FunctionNumber.DeleteFormat or FunctionNumber.PasteSpecial or
            FunctionNumber.CancelCopy or FunctionNumber.CopyPicture or FunctionNumber.FormulaFill or FunctionNumber.FormulaArray or FunctionNumber.DataSeries or
            FunctionNumber.CreateNames or FunctionNumber.SetDatabase or FunctionNumber.SetCriteria or FunctionNumber.Calculation or
            FunctionNumber.Precision or FunctionNumber.A1R1C1 or FunctionNumber.Display or FunctionNumber.ProtectDocument or
            FunctionNumber.Sort or FunctionNumber.DataFind or FunctionNumber.DataFindNext or FunctionNumber.DataFindPrev or
            FunctionNumber.Extract or FunctionNumber.DataDelete or FunctionNumber.FormulaFind or FunctionNumber.FormulaFindNext or
            FunctionNumber.FormulaFindPrev or FunctionNumber.Table or FunctionNumber.FormulaGoto or FunctionNumber.New or
            FunctionNumber.Open or FunctionNumber.OpenLinks or FunctionNumber.Save or FunctionNumber.SaveAs or FunctionNumber.Close or
            FunctionNumber.FileDelete or FunctionNumber.Activate or FunctionNumber.ActivateNext or FunctionNumber.ActivatePrev or
            FunctionNumber.ShowClipboard or FunctionNumber.Vline or FunctionNumber.Hline or FunctionNumber.Vpage or
            FunctionNumber.Hpage or FunctionNumber.Vscroll or FunctionNumber.Hscroll or FunctionNumber.ShowActiveCell or
            FunctionNumber.SelectLastCell or FunctionNumber.NewWindow or FunctionNumber.Full or FunctionNumber.Split or
            FunctionNumber.FreezePanes or FunctionNumber.SetPageBreak or FunctionNumber.RemovePageBreak or
            FunctionNumber.SetPrintArea or FunctionNumber.SetPrintTitles or FunctionNumber.PageSetup or FunctionNumber.PrinterSetup or
            FunctionNumber.Print or FunctionNumber.Files or
            FunctionNumber.Directory or FunctionNumber.UnlockedNext or FunctionNumber.UnlockedPrev or FunctionNumber.GalleryArea or
            FunctionNumber.GalleryBar or FunctionNumber.GalleryColumn or FunctionNumber.GalleryLine or FunctionNumber.GalleryPie or
            FunctionNumber.GalleryScatter or FunctionNumber.Combination or FunctionNumber.MainChartType or
            FunctionNumber.OverlayChartType or FunctionNumber.Preferred or FunctionNumber.Legend or FunctionNumber.SelectChart or
            FunctionNumber.CopyChart or FunctionNumber.AddBar or FunctionNumber.ShowBar or FunctionNumber.DeleteBar or
            FunctionNumber.GetBar or FunctionNumber.AddMenu or FunctionNumber.DeleteMenu or FunctionNumber.AddCommand or
            FunctionNumber.EnableCommand or FunctionNumber.CheckCommand or FunctionNumber.RenameCommand or FunctionNumber.DeleteCommand or
            FunctionNumber.Undo;

    /// <summary>
    /// Whether Excel runs a function as a command, whose failure a macro reports (docs/Calculation.md, "Error
    /// checking"): the function table's command classes, which are the macro-only functions giving only TRUE or FALSE
    /// (the commands, and ARGUMENT, ERROR, ECHO, RESULT, SET.NAME, SET.VALUE and STEP), with RUN, CHANGE.LINK, Excel
    /// 1.5's DIALOG.BOX and its menu functions that give a number.
    /// </summary>
    public static bool IsCommand(FunctionNumber number, ExcelVersion version)
        => number is FunctionNumber.Run or FunctionNumber.ChangeLink or FunctionNumber.DialogBox or FunctionNumber.AddBar
            or FunctionNumber.AddMenu or FunctionNumber.AddCommand or FunctionNumber.GetBar
        || ExcelFunctions.Get((int)number, version) is { IsMacroOnly: true, ReturnType: ExcelValueTypes.Logical };

    /// <summary>
    /// Carries out a command: Missing when the runner cannot, which makes the formula, and so the run, unsupported.
    /// </summary>
    public Operand Command(FormulaEvaluator e, FunctionNumber number, ReadOnlySpan<Operand> arguments)
    {
        PrepareUndo(number, arguments);
        var result = CarryOut(e, number, arguments);
        Runner.UpdateUnusedNames();
        return result;
    }

    private Operand CarryOut(FormulaEvaluator e, FunctionNumber number, ReadOnlySpan<Operand> arguments)
    {
        // A command given an error where the function table's argument type takes none gives #VALUE!, whatever the error,
        // and is not carried out (FORMULA of an error leaves the cell as it was), whether the error is given or read
        // through a reference the argument takes as a value (`Open Commands`: FORMULA of a cell holding #REF!;
        // `Error Arguments`). LINKS, FILES and DIRECTORY, which only read, give the error back as worksheet functions do.
        if (ExcelFunctions.Get((int)number, Runner.Version) is { } function)
        {
            for (int i = 0; i < arguments.Length; i++)
            {
                var type = function.GetArgumentType(i);
                if ((type & ExcelValueTypes.Error) != 0)
                {
                    continue;
                }

                var error = arguments[i].IsError ? arguments[i]
                    : arguments[i].Kind == OperandKind.Reference && (type & ExcelValueTypes.Reference) == 0 && e.ToValue(arguments[i]) is { Kind: ExcelValueKind.Error } value ? Operand.Of(value)
                    : (Operand?)null;
                if (error is { } given)
                {
                    return number is FunctionNumber.Links or FunctionNumber.Files or FunctionNumber.Directory ? given : Operand.Of(ExcelError.Value);
                }

                // Each argument given is converted to a type the table gives it before the command sees it, so one that
                // converts to none gives #VALUE!, even one the command never looks at (`Command Arguments`:
                // STYLE("a"); `Printer Setup`: PRINTER.SETUP(1,"a","b")).
                if (arguments[i].IsGiven() && !Converts(e, arguments[i], type))
                {
                    return Operand.Of(ExcelError.Value);
                }
            }
        }

        var active = Active;
        if (active is not null)
        {
            Runner.Remember(active.Document);
        }

        switch (number)
        {
            case FunctionNumber.Echo or FunctionNumber.Beep:
                // ECHO and BEEP change nothing in the documents.
                return Operand.Of(true);
            case FunctionNumber.Message:
                return Message(e, arguments);
            case FunctionNumber.Windows or FunctionNumber.Documents:
                return WindowList(sorted: number == FunctionNumber.Documents);
            case FunctionNumber.Links:
                return Links(e, arguments, active);
            case FunctionNumber.UnlockedNext or FunctionNumber.UnlockedPrev:
                return UnlockedNextOrPrevious(active, forward: number == FunctionNumber.UnlockedNext);
            case FunctionNumber.GalleryArea or FunctionNumber.GalleryBar or FunctionNumber.GalleryColumn or FunctionNumber.GalleryLine
                or FunctionNumber.GalleryPie or FunctionNumber.GalleryScatter or FunctionNumber.Combination:
                return Gallery(e, number, arguments);
            case FunctionNumber.MainChartType:
                return MainChartKind(e, arguments);
            case FunctionNumber.OverlayChartType:
                return OverlayChartKind(e, arguments);
            case FunctionNumber.Preferred:
                return Preferred();
            case FunctionNumber.Legend:
                return Legend(e, arguments);
            case FunctionNumber.SelectChart or FunctionNumber.CopyChart:
                return ChartOnly(e, number, arguments);
            case FunctionNumber.AddBar or FunctionNumber.ShowBar or FunctionNumber.DeleteBar or FunctionNumber.GetBar
                or FunctionNumber.AddMenu or FunctionNumber.DeleteMenu or FunctionNumber.AddCommand or FunctionNumber.EnableCommand
                or FunctionNumber.CheckCommand or FunctionNumber.RenameCommand or FunctionNumber.DeleteCommand:
                return Menus(e, number, arguments);
            case FunctionNumber.Files:
                return Files(e, arguments);
            case FunctionNumber.Directory:
                return Directory(e, arguments);
            case FunctionNumber.Alert:
                return Alert(e, arguments);
            case FunctionNumber.Move or FunctionNumber.Size:
                return MoveOrSize(e, arguments, active, move: number == FunctionNumber.Move);
            case FunctionNumber.Input:
                return Input(e, arguments, active);
            case FunctionNumber.DialogBox:
                return DialogBox(e, arguments, active);
            // With a chart in front there is no cell to give (`Gallery Probe`: ACTIVE.CELL() and SELECTION() are #REF! in
            // 1.00 and 1.5).
            case FunctionNumber.ActiveCell when active is null && Runner.ActiveChart is not null:
            case FunctionNumber.Selection when active is null && Runner.ActiveChart is not null:
                return Operand.Of(ExcelError.Reference);
            case FunctionNumber.ActiveCell:
                return active is null ? Operand.Missing : Operand.Of(Area(Runner.ActiveCell, active));
            case FunctionNumber.Selection:
            {
                if (active is null)
                {
                    return Operand.Missing;
                }

                var areas = new CellArea[Runner.Selection.Count];
                for (int i = 0; i < areas.Length; i++)
                {
                    var range = Runner.Selection[i];
                    areas[i] = new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn) { Source = active };
                }

                return Operand.Of(areas);
            }

            case FunctionNumber.Select:
                return Select(e, arguments, active);
            case FunctionNumber.Formula:
                return Formula(e, arguments, active);
            case FunctionNumber.DefineName:
                return DefineName(e, arguments, active);
            case FunctionNumber.DeleteName:
                return DeleteName(e, arguments, active);
            case FunctionNumber.Clear:
                return Clear(e, arguments, active);
            case FunctionNumber.FillRight or FunctionNumber.FillDown:
                return active is null ? Operand.Missing : Done(active, CellEditing.Fill(active.Document, Runner.Selection[0], down: number == FunctionNumber.FillDown, Runner.Version));
            case FunctionNumber.Cut or FunctionNumber.Copy:
                if (active is null)
                {
                    return Operand.Missing;
                }

                Runner.Clipboard = (active.Document, Runner.Selection[0], number == FunctionNumber.Cut);
                return Operand.Of(true);
            case FunctionNumber.Paste:
                return Paste(active);
            case FunctionNumber.EditDelete or FunctionNumber.Insert:
                return InsertOrDelete(e, arguments, active, insert: number == FunctionNumber.Insert);
            case FunctionNumber.FormatNumber:
                return FormatNumber(e, arguments, active);
            case FunctionNumber.Alignment:
            {
                // ALIGNMENT(1 general to 5 fill), taken as a word (07.11 in 1.00): one out of range gives #VALUE!. With no
                // argument the dialog's own choice, the selection's alignment, is taken, which changes nothing
                // (`Macro Sweep`: ALIGNMENT() is TRUE).
                const int General = 1, Fill = 5;
                if (active is null)
                {
                    return Operand.Missing;
                }

                if (arguments.Length == 0)
                {
                    return Operand.Of(true);
                }

                if (!TryWord(e, arguments[0], General, General, Fill, out int alignment))
                {
                    return Operand.Of(ExcelError.Value);
                }

                foreach (var cell in SelectedCells(active.Document))
                {
                    cell.Alignment = (ExcelAlignment)(alignment - General);
                }

                return Operand.Of(true);
            }

            case FunctionNumber.Style:
            {
                // STYLE(bold, italic).
                var (boldArgument, italicArgument) = arguments;
                if (active is null || arguments.Length == 0)
                {
                    return Operand.Missing;
                }

                bool? bold = Logical(e, boldArgument), italic = Logical(e, italicArgument);
                foreach (var cell in SelectedCells(active.Document))
                {
                    cell.Bold = bold ?? cell.Bold;
                    cell.Italic = italic ?? cell.Italic;
                }

                return Operand.Of(true);
            }

            case FunctionNumber.CalculateNow:
                Recalculate(active, now: true);
                return Operand.Of(true);
            case FunctionNumber.ColumnWidth:
                return ColumnWidth(e, arguments, active);
            case FunctionNumber.Border:
                return Border(e, arguments, active);
            case FunctionNumber.CellProtection:
                return CellProtection(e, arguments, active);
            case FunctionNumber.Font:
                return Font(e, arguments, active);
            case FunctionNumber.DeleteFormat:
                return DeleteFormat(e, arguments, active);
            case FunctionNumber.PasteSpecial:
                return PasteSpecial(e, arguments, active);
            case FunctionNumber.CancelCopy:
                Runner.Clipboard = null;
                return Operand.Of(true);
            case FunctionNumber.CopyPicture when arguments.Length == 0 && Runner.ActiveChart is not null:
                // A chart is copied as a picture with COPY.CHART; COPY.PICTURE refuses it (`Chart Sweep`, 1.00 and 1.5).
                return Operand.Of(ExcelError.Value);
            case FunctionNumber.CopyPicture when arguments.Length == 0 && active is not null:
                // COPY.PICTURE() puts a picture of the selection on the clipboard, in place of any cells cut or copied
                // (`Macro Sweep`).
                Runner.Clipboard = null;
                return Operand.Of(true);
            case FunctionNumber.FormulaFill:
                return FormulaFill(e, arguments, active);
            case FunctionNumber.FormulaArray:
                return FormulaArray(e, arguments, active);
            case FunctionNumber.DataSeries:
                return DataSeries(e, arguments, active);
            case FunctionNumber.CreateNames:
                return CreateNames(e, arguments, active);
            case FunctionNumber.SetDatabase:
                return DefineSelection(active, DatabaseName);
            case FunctionNumber.SetCriteria:
                return DefineSelection(active, CriteriaName);
            case FunctionNumber.Calculation or FunctionNumber.Precision or FunctionNumber.A1R1C1:
                return Settings(e, number, arguments, active);
            case FunctionNumber.Display:
                return Display(e, arguments, active);
            case FunctionNumber.ProtectDocument:
                return ProtectDocument(e, arguments, active);
            case FunctionNumber.Sort:
                return Sort(e, arguments, active);
            case FunctionNumber.DataFind:
                return DataFind(e, arguments, active);
            case FunctionNumber.DataFindNext or FunctionNumber.DataFindPrev:
                return DataFindNext(e, active, forward: number == FunctionNumber.DataFindNext);
            case FunctionNumber.Extract:
                return Extract(e, arguments, active);
            case FunctionNumber.DataDelete:
                return DataDelete(e, active);
            case FunctionNumber.FormulaFind:
                return FormulaFind(e, arguments, active);
            case FunctionNumber.FormulaFindNext or FunctionNumber.FormulaFindPrev:
                return active is null ? Operand.Missing : Find(active, Runner.LastSearch with { Backward = number == FunctionNumber.FormulaFindPrev });
            case FunctionNumber.Table:
                return Table(e, arguments, active);
            case FunctionNumber.FormulaGoto:
                return FormulaGoto(e, arguments, active);
            case FunctionNumber.New:
                return New(e, arguments);
            case FunctionNumber.Open:
                return Open(e, arguments);
            case FunctionNumber.OpenLinks:
                return OpenLinks(e, arguments);
            case FunctionNumber.Save:
                return Save();
            case FunctionNumber.SaveAs:
                return SaveAs(e, arguments);
            case FunctionNumber.Close:
                return Close(e, arguments);
            case FunctionNumber.FileDelete:
                return FileDelete(e, arguments);
            case FunctionNumber.Activate:
                return Activate(e, arguments);
            case FunctionNumber.ActivateNext or FunctionNumber.ActivatePrev:
                return ActivateNext(next: number == FunctionNumber.ActivateNext);
            case FunctionNumber.ShowClipboard:
                return ShowClipboard();
            case FunctionNumber.Undo:
                return Undo();
            case FunctionNumber.Vline or FunctionNumber.Hline:
                return ScrollBy(e, arguments, vertical: number == FunctionNumber.Vline, pages: false);
            case FunctionNumber.Vpage or FunctionNumber.Hpage:
                return ScrollBy(e, arguments, vertical: number == FunctionNumber.Vpage, pages: true);
            case FunctionNumber.Vscroll or FunctionNumber.Hscroll:
                return ScrollTo(e, arguments, vertical: number == FunctionNumber.Vscroll);
            case FunctionNumber.ShowActiveCell:
                return ShowActiveCell();
            case FunctionNumber.SelectLastCell:
                return SelectLastCell();
            case FunctionNumber.NewWindow:
                return NewWindow();
            case FunctionNumber.Full:
                return Full(e, arguments);
            case FunctionNumber.Split:
                return Split(e, arguments);
            case FunctionNumber.FreezePanes:
                return FreezePanes(e, arguments);
            case FunctionNumber.SetPageBreak:
                return SetPageBreak(active);
            case FunctionNumber.RemovePageBreak:
                return RemovePageBreak(active);
            case FunctionNumber.SetPrintArea:
                return SetPrintArea(active);
            case FunctionNumber.SetPrintTitles:
                return SetPrintTitles(active);
            case FunctionNumber.PageSetup:
                return PageSetup(e, arguments, active);
            case FunctionNumber.PrinterSetup:
                return PrinterSetup(e, arguments);
            case FunctionNumber.Print:
                return Print(e, arguments, active);
            default:
                return Operand.Missing;
        }
    }

    // Whether an argument converts to one of the types the function table gives it: any value to text, a number,
    // logical value or text that reads as one to a number, and one that reads as TRUE or FALSE to a logical value. A
    // reference where the table takes one, and an argument that takes none of these types, is the command's to check.
    private static bool Converts(FormulaEvaluator e, in Operand argument, ExcelValueTypes type)
    {
        const ExcelValueTypes Values = ExcelValueTypes.Number | ExcelValueTypes.Text | ExcelValueTypes.Logical;
        if ((type & Values) == 0 || (type & ExcelValueTypes.Text) != 0 || argument.Kind == OperandKind.Reference && (type & ExcelValueTypes.Reference) != 0)
        {
            return true;
        }

        var value = e.ToValue(argument);
        return (type & ExcelValueTypes.Number) != 0 && e.TryNumber(value, out _, out _)
            || (type & ExcelValueTypes.Logical) != 0 && FormulaEvaluator.TryBoolean(value, e.Language, out _, out _);
    }

    private static CellArea Area(ExcelCellAddress cell, ExcelCalculator source) => new(cell.Row, cell.Row, cell.Column, cell.Column) { Source = source };

    // A number as most commands take one (15.0b in 1.00, 16.0b in 1.5): its floor, held within a word, so −0.5 is −1 and
    // 40000 is 32767.
    internal static int ToWord(double number) => number < short.MinValue ? short.MinValue : number >= short.MaxValue ? short.MaxValue : (int)Math.Floor(number);

    // A number taken as a word (ToWord) that must lie from min to max, or the default when left out; false for one out
    // of range or a value that is not a number.
    internal static bool TryWord(FormulaEvaluator e, in Operand argument, int missing, int min, int max, out int value)
    {
        value = missing;
        if (!argument.IsGiven())
        {
            return true;
        }

        if (!e.TryNumber(e.ToValue(argument), out double number, out _))
        {
            return false;
        }

        value = ToWord(number);
        return value >= min && value <= max;
    }

    // A logical argument, or null when it is left out or not one.
    private static bool? Logical(FormulaEvaluator e, in Operand argument)
        => argument.IsGiven() && FormulaEvaluator.TryBoolean(e.ToValue(argument), e.Language, out bool value, out _) ? value : null;

    // The cells a format command (FORMAT.NUMBER, ALIGNMENT, STYLE, BORDER, CELL.PROTECTION) reaches.
    private IEnumerable<ExcelCell> SelectedCells(ExcelDocument document)
    {
        foreach (var range in FormatRanges(document))
        {
            for (int row = range.FirstRow; row <= range.LastRow; row++)
            {
                for (int column = range.FirstColumn; column <= range.LastColumn; column++)
                {
                    yield return document.Cells[row, column];
                }
            }
        }
    }

    // The selection's ranges as the format commands reach them (03.12 and 24.08 in 1.00): the cells in use (spec §6.1)
    // first grown to take each in, a range of whole columns adding no rows and one of whole rows no columns, then each
    // kept to the cells in use and the blank margin after them, which a whole row or column formats too
    // (`Unlocked Cells`: unlocking a blank C4 takes column C in).
    internal List<ExcelRange> FormatRanges(ExcelDocument document)
    {
        var (rows, columns) = document.GrowCellsInUse([.. Runner.Selection]);
        var ranges = new List<ExcelRange>(Runner.Selection.Count);
        foreach (var range in Runner.Selection)
        {
            ranges.Add(new ExcelRange(range.FirstRow, range.FirstColumn, Math.Min(range.LastRow, rows), Math.Min(range.LastColumn, columns)));
        }

        return ranges;
    }

    // Excel's calculation of what a change touches, unless calculation is manual; CALCULATE.NOW's whatever the mode. A
    // macro sheet is never recalculated: only the formulas a command entered there are worked out.
    private void Recalculate(ExcelCalculator? active, bool now = false)
    {
        if (active is null)
        {
            return;
        }

        Runner.Changed.Add(active.Document);
        if (now || active.Document.State.CalculationMode != ExcelCalculationMode.Manual)
        {
            if (active.Document.Kind == ExcelDocumentKind.MacroSheet)
            {
                Runner.CalculateEntered(active);
            }
            else
            {
                Runner.RecalculateChanges(active);
            }
        }
    }
}
