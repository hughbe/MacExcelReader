using MacExcelReader.Internal;

namespace MacExcelReader;

internal sealed partial class CommandSession
{
    // How a command treats the undo (byte 6 of its function-table entry, docs/Calculation.md, "Undo").
    private enum UndoEffect
    {
        // Frees the undo before it runs, even when it then fails: formats, names, file and data commands, RUN.
        Frees,

        // Leaves the undo as it is: selecting, scrolling, finding, moving windows, MESSAGE, BEEP, UNDO itself.
        Keeps,

        // Records a new undo: the selection, then what the command replaces.
        Records,
    }

    private static UndoEffect UndoEffectOf(FunctionNumber number) => number switch
    {
        FunctionNumber.Formula or FunctionNumber.FormulaArray or FunctionNumber.FormulaFill or FunctionNumber.Clear or
            FunctionNumber.EditDelete or FunctionNumber.Insert or FunctionNumber.Cut or FunctionNumber.Copy or
            FunctionNumber.Paste or FunctionNumber.PasteSpecial or FunctionNumber.FillRight or FunctionNumber.FillDown or
            FunctionNumber.CopyChart or FunctionNumber.CopyPicture => UndoEffect.Records,
        FunctionNumber.Select or FunctionNumber.SelectLastCell or FunctionNumber.ShowActiveCell or FunctionNumber.Activate or
            FunctionNumber.ActivateNext or FunctionNumber.ActivatePrev or FunctionNumber.Undo or FunctionNumber.FormulaFind or
            FunctionNumber.FormulaFindNext or FunctionNumber.FormulaFindPrev or FunctionNumber.FormulaGoto or
            FunctionNumber.Message or FunctionNumber.Alert or FunctionNumber.Beep or FunctionNumber.Hline or
            FunctionNumber.Vline or FunctionNumber.Hpage or FunctionNumber.Vpage or FunctionNumber.Hscroll or
            FunctionNumber.Vscroll or FunctionNumber.Move or FunctionNumber.Size or FunctionNumber.Full or
            FunctionNumber.CancelCopy or FunctionNumber.UnlockedNext or FunctionNumber.UnlockedPrev or
            // The control functions do not pass through the command dispatcher (`Undo Probes`: SET.VALUE between CLEAR
            // and UNDO leaves the undo).
            FunctionNumber.Error or FunctionNumber.Echo or FunctionNumber.Selection or FunctionNumber.ActiveCell or
            FunctionNumber.Windows or FunctionNumber.Documents or FunctionNumber.Links or FunctionNumber.Files or
            FunctionNumber.Directory or FunctionNumber.GetBar => UndoEffect.Keeps,
        _ => UndoEffect.Frees,
    };

    // Before a command runs: frees the undo, or starts a new one with the selection and what the command will replace
    // (`Undo Probes`). A command that then fails keeps the record of its selection: CLEAR(5) and UNDO select again.
    private void PrepareUndo(FunctionNumber number, ReadOnlySpan<Operand> arguments)
    {
        switch (UndoEffectOf(number))
        {
            case UndoEffect.Keeps:
                // Cancelling the marquee of copied cells frees the undo too.
                if (number == FunctionNumber.CancelCopy && Runner.Clipboard is not null)
                {
                    Runner.Undo = null;
                }

                return;
            case UndoEffect.Frees:
                Runner.Undo = null;
                return;
        }

        var document = Runner.ActiveDocument;
        var undo = new UndoRecord(document, [.. Runner.Selection], Runner.ActiveCell);
        Runner.Undo = undo;
        if (number is FunctionNumber.Cut or FunctionNumber.Copy or FunctionNumber.CopyChart or FunctionNumber.CopyPicture
            or FunctionNumber.Paste or FunctionNumber.PasteSpecial)
        {
            undo.KeepClipboard(Runner);
        }

        if (document is null)
        {
            return;
        }

        switch (number)
        {
            case FunctionNumber.Formula when arguments.Length < 2:
                undo.KeepCells(document, new ExcelRange(Runner.ActiveCell.Row, Runner.ActiveCell.Column, Runner.ActiveCell.Row, Runner.ActiveCell.Column));
                break;
            case FunctionNumber.FormulaArray or FunctionNumber.FormulaFill or FunctionNumber.Clear or FunctionNumber.FillRight
                or FunctionNumber.FillDown when number is FunctionNumber.Clear or FunctionNumber.FillRight or FunctionNumber.FillDown || arguments.Length < 2:
                foreach (var range in Runner.Selection)
                {
                    undo.KeepCells(document, range);
                }

                break;
            case FunctionNumber.Cut or FunctionNumber.Copy or FunctionNumber.CopyChart or FunctionNumber.CopyPicture:
                break;
            default:
                // Entry into other cells (Excel 1.5's second argument), PASTE, PASTE.SPECIAL, INSERT and EDIT.DELETE move
                // cells and the references to them: the whole document is kept.
                undo.KeepDocument(document);
                break;
        }
    }

    // UNDO(): undoes the last undoable command, or redoes it after an undo; TRUE also when there is nothing to undo
    // (`Undo Probes`). The undo's document comes to the front, the command's selection is selected again, and the
    // document is recalculated.
    private Operand Undo()
    {
        if (Runner.Undo is not { } undo)
        {
            return Operand.Of(true);
        }

        if (undo.Document is { } document && Runner.ActiveDocument != document)
        {
            int index = Runner.Windows.FindIndex(title => Runner.DocumentTitled(title) == document);
            if (index < 0 || !BringToFront(index))
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        undo.Swap();
        if (undo.Document is { } changed)
        {
            Runner.SetSelection(undo.Selection);
            Runner.ActiveCell = undo.ActiveCell;
            Runner.RecalculateAll(changed);
        }

        return Operand.Of(true);
    }
}
