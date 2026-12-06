using MacExcelReader.Internal;

namespace MacExcelReader;

// CLEAR, PASTE, INSERT and EDIT.DELETE, and what every editing command does when it is done (docs/Calculation.md,
// "Command macros").
internal sealed partial class CommandSession
{
    // CLEAR(type): everything, the formats (the values stay), or the formulas and values (the formats stay).
    private Operand Clear(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (typeArgument, _) = arguments;

        if (active is null || arguments.Length == 0)
        {
            return Operand.Missing;
        }

        // The type is taken as a word (24.02 in 1.00): CLEAR(2.5) clears formats, CLEAR(0.5) gives #VALUE!.
        if (!TryWord(e, typeArgument, (int)ClearType.All, (int)ClearType.All, (int)ClearType.Formulas, out int typeNumber))
        {
            return Operand.Of(ExcelError.Value);
        }

        var type = (ClearType)typeNumber;
        if (type != ClearType.Formats && ChangesPartOfShared(active.Document, Runner.Selection))
        {
            return Operand.Of(ExcelError.Value);
        }

        foreach (var range in Runner.Selection)
        {
            for (int row = range.FirstRow; row <= range.LastRow; row++)
            {
                for (int column = range.FirstColumn; column <= range.LastColumn; column++)
                {
                    if (active.Document.Cells.Find(row, column) is not { } cell)
                    {
                        continue;
                    }

                    if (type != ClearType.Formats)
                    {
                        cell.Clear();
                    }

                    if (type != ClearType.Formulas)
                    {
                        cell.ClearFormats();
                    }
                }
            }
        }

        Recalculate(active);
        return Operand.Of(true);
    }

    // A command that edited cells: TRUE, recalculated, unless Excel refused the edit with #VALUE! or the editor does
    // not carry it out.
    private Operand Done(ExcelCalculator active, EditOutcome outcome)
    {
        switch (outcome)
        {
            case EditOutcome.Illegal:
                return Operand.Of(ExcelError.Value);
            case EditOutcome.Unsupported:
                return Operand.Missing;
            case EditOutcome.Stopped:
                Recalculate(active);
                return Operand.Of(ExcelError.Value);
            case EditOutcome.Done:
                Recalculate(active);
                break;
        }

        return Operand.Of(true);
    }

    // Whether an entry in the ranges would change part of an array formula or table, which Excel refuses with #VALUE!
    // (`Array Editing` A10, A11, T07, T11, P22).
    private static bool ChangesPartOfShared(ExcelDocument document, ReadOnlySpan<ExcelRange> ranges)
    {
        foreach (var range in ranges)
        {
            if (SharedFormulas.Crosses(document, range, SharedFormulas.Check.Change))
            {
                return true;
            }
        }

        return false;
    }

    private static bool ChangesPartOfShared(ExcelDocument document, IReadOnlyList<ExcelRange> ranges)
    {
        for (int i = 0; i < ranges.Count; i++)
        {
            if (SharedFormulas.Crosses(document, ranges[i], SharedFormulas.Check.Change))
            {
                return true;
            }
        }

        return false;
    }

    // PASTE: what COPY or CUT took, at the selection (see CellEditing.Paste).
    private Operand Paste(ExcelCalculator? active)
    {
        if (active is null)
        {
            return Operand.Missing;
        }

        // Nothing copied gives #VALUE! (`Macro Errors 1`: PASTE after CANCEL.COPY).
        if (Runner.Clipboard is not var (source, range, cut))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (source != active.Document)
        {
            return Operand.Missing;
        }

        var done = CellEditing.Paste(source, range, Runner.Selection[0], cut);
        if (cut)
        {
            // Moving cells moves the names' references, the print names' among them (4e.04 in 1.00).
            Runner.Clipboard = null;
            PrintNames.Update(active.Document, Runner.Printer.Type);
        }

        return Done(active, done);
    }

    // Whole columns inserted or deleted take their widths with them; the columns inserted, and those the deleted ones
    // leave at the right, are the standard width (4d.03 and 4d.06 in 1.00, 54.03 and 54.06 in 1.5; `Split Panes` FZ01).
    private static void ShiftColumnWidths(ExcelSheetState state, int at, int count)
    {
        Span<ushort> widths = stackalloc ushort[ExcelCellGrid.MaxColumns];
        for (int column = 0; column < widths.Length; column++)
        {
            widths[column] = state.GetColumnWidth(column);
        }

        for (int column = at; column < widths.Length; column++)
        {
            int from = column - count;
            if (from >= at && from < widths.Length)
            {
                state.SetColumnWidth(column, widths[from]);
            }
            else
            {
                state.SetColumnWidthInCharacters(column, column, StandardColumnWidth);
            }
        }
    }

    // INSERT(shift) and EDIT.DELETE(shift): whole rows or columns, or cells shifted right or down (1 or 2) and left or
    // up.
    private Operand InsertOrDelete(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active, bool insert)
    {
        var (shiftArgument, _) = arguments;

        if (active is null)
        {
            return Operand.Missing;
        }

        var range = Runner.Selection[0];
        bool wholeRows = range.FirstColumn == 0 && range.LastColumn == ExcelCellGrid.MaxColumns - 1;
        bool wholeColumns = range.FirstRow == 0 && range.LastRow == ExcelCellGrid.MaxRows - 1;
        bool rows;
        int bandFirst, bandLast;
        if (wholeRows || wholeColumns)
        {
            // The whole sheet is whole columns (4d.07 in 1.00; `Print Commands` PB27).
            rows = !wholeColumns;
            (bandFirst, bandLast) = rows ? (0, ExcelCellGrid.MaxColumns - 1) : (0, ExcelCellGrid.MaxRows - 1);
        }
        else if (shiftArgument.IsGiven())
        {
            // The direction is taken as a word (4d.07 in 1.00): one out of range gives #VALUE!.
            if (!TryWord(e, shiftArgument, (int)ShiftDirection.Sideways, (int)ShiftDirection.Sideways, (int)ShiftDirection.Vertically, out int shift))
            {
                return Operand.Of(ExcelError.Value);
            }

            rows = (ShiftDirection)shift == ShiftDirection.Vertically;
            (bandFirst, bandLast) = rows ? (range.FirstColumn, range.LastColumn) : (range.FirstRow, range.LastRow);
        }
        else
        {
            return Operand.Missing;
        }

        int at = rows ? range.FirstRow : range.FirstColumn;
        int count = rows ? range.LastRow - range.FirstRow + 1 : range.LastColumn - range.FirstColumn + 1;
        var outcome = CellEditing.Shift(active.Document, rows, at, insert ? count : -count, bandFirst, bandLast);
        if (outcome != EditOutcome.Done)
        {
            return Done(active, outcome);
        }

        if (wholeRows || wholeColumns)
        {
            if (!rows)
            {
                ShiftColumnWidths(active.Document.State, at, insert ? count : -count);
            }

            ShiftPageBreaks(active.Document, rows, at, insert ? count : -count);
        }

        PrintNames.Update(active.Document, Runner.Printer.Type);

        // Inserting or deleting recalculates every formula, even when it moves nothing (`Recalculation` SI1–SM1).
        Runner.RecalculateAll(active.Document);
        Refreeze(active.Document);
        return Done(active, outcome);
    }
}
