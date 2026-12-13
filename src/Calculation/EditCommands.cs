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

        if (active is null)
        {
            return Operand.Missing;
        }

        // The type is taken as a word (24.02 in 1.00): CLEAR(2.5) clears formats, CLEAR(0.5) gives #VALUE!. With no
        // argument at all the Clear dialog's own choice, formulas, is taken (`Macro Sweep`: CLEAR()); an argument left
        // out among others is all.
        int typeNumber = (int)ClearType.Formulas;
        if (arguments.Length > 0 && !TryWord(e, typeArgument, (int)ClearType.All, (int)ClearType.All, (int)ClearType.Formulas, out typeNumber))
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

        var done = CellEditing.Paste(source, range, Runner.Selection[0], cut, Runner.Version);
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
    // The way the Insert and Delete dialogs offer to shift cells that are not whole rows or columns (4d.08 in 1.00): the
    // way that moves cells, the cells in the selection's columns from it down and those in its rows from it right (for a
    // deletion, those below and those to the right of it); when both ways move cells, across for a selection taller than
    // it is wide, else down; when neither does, down for an insertion and across for a deletion. An insertion that would
    // push cells off the sheet's bottom or right edge cannot go that way, and with neither way open there is none.
    private static ShiftDirection? OfferedShift(ExcelDocument document, ExcelRange range, bool insert)
    {
        var cells = document.Cells;
        int rowsInUse = cells.RowCount, columnsInUse = cells.ColumnCount;
        int lastRow = Math.Min(range.LastRow, rowsInUse - 1), lastColumn = Math.Min(range.LastColumn, columnsInUse - 1);
        bool down, across;
        if (insert)
        {
            // The first row and column whose cells an insertion would push off the sheet.
            int pushedRow = ExcelCellGrid.MaxRows - 1 - range.LastRow + range.FirstRow;
            int pushedColumn = ExcelCellGrid.MaxColumns - 1 - range.LastColumn + range.FirstColumn;
            bool downBlocked = AnyCells(cells, pushedRow, rowsInUse - 1, range.FirstColumn, lastColumn);
            bool acrossBlocked = AnyCells(cells, range.FirstRow, lastRow, pushedColumn, columnsInUse - 1);
            if (downBlocked && acrossBlocked)
            {
                return null;
            }

            down = !downBlocked && AnyCells(cells, range.FirstRow, Math.Min(rowsInUse, pushedRow) - 1, range.FirstColumn, lastColumn);
            across = !acrossBlocked && AnyCells(cells, range.FirstRow, lastRow, range.FirstColumn, Math.Min(columnsInUse, pushedColumn) - 1);
        }
        else
        {
            down = AnyCells(cells, lastRow + 1, rowsInUse - 1, range.FirstColumn, lastColumn);
            across = AnyCells(cells, range.FirstRow, lastRow, lastColumn + 1, columnsInUse - 1);
        }

        return (down, across) switch
        {
            (true, true) => range.LastRow - range.FirstRow > range.LastColumn - range.FirstColumn ? ShiftDirection.Sideways : ShiftDirection.Vertically,
            (true, false) => ShiftDirection.Vertically,
            (false, true) => ShiftDirection.Sideways,
            _ => insert ? ShiftDirection.Vertically : ShiftDirection.Sideways,
        };

        static bool AnyCells(ExcelCellGrid cells, int firstRow, int lastRow, int firstColumn, int lastColumn)
        {
            for (int row = firstRow; row <= lastRow; row++)
            {
                for (int column = firstColumn; column <= lastColumn; column++)
                {
                    if (cells.GetCellType(row, column) != ExcelCellType.Empty)
                    {
                        return true;
                    }
                }
            }

            return false;
        }
    }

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
        else
        {
            // The direction is taken as a word (4d.07 in 1.00): one out of range gives #VALUE!. Left out, it is the one
            // the Insert and Delete dialogs offer (`Macro Sweep`: INSERT() and EDIT.DELETE()).
            ShiftDirection shift;
            if (shiftArgument.IsGiven())
            {
                if (!TryWord(e, shiftArgument, (int)ShiftDirection.Sideways, (int)ShiftDirection.Sideways, (int)ShiftDirection.Vertically, out int given))
                {
                    return Operand.Of(ExcelError.Value);
                }

                shift = (ShiftDirection)given;
            }
            else if (OfferedShift(active.Document, range, insert) is { } offered)
            {
                shift = offered;
            }
            else
            {
                return Operand.Of(ExcelError.Value);
            }

            rows = shift == ShiftDirection.Vertically;
            (bandFirst, bandLast) = rows ? (range.FirstColumn, range.LastColumn) : (range.FirstRow, range.LastRow);
        }

        int at = rows ? range.FirstRow : range.FirstColumn;
        int count = rows ? range.LastRow - range.FirstRow + 1 : range.LastColumn - range.FirstColumn + 1;
        if (insert && !rows)
        {
            // INSERT moves cells right by the selected columns that are not hidden (4d.02 in 1.00, 54.02 in 1.5), and
            // with every one hidden changes nothing: FALSE in Excel 1.5, a value left over from memory in 1.00 (`Insert
            // Hidden`, `Macro Probes`).
            for (int column = range.FirstColumn; column <= range.LastColumn; column++)
            {
                if (active.Document.State.GetColumnWidth(column) == 0)
                {
                    count--;
                }
            }

            if (count == 0)
            {
                return Operand.Of(false);
            }
        }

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
