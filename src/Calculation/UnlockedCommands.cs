using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// UNLOCKED.NEXT and UNLOCKED.PREV (docs/Calculation.md; `Unlocked Cells`): the active cell moved as the Enter key
/// moves it, to the next unlocked cell on a protected document.
/// </summary>
internal sealed partial class CommandSession
{
    /// <summary>
    /// UNLOCKED.NEXT() and UNLOCKED.PREV() (1e.05, 1e.06 and 1e.07 in 1.00): moves the active cell forward or back along
    /// the rows of its range of the selection, from the end of one row to the start of the next, and from the end of
    /// the range to the start of the next range. On a protected document it stops only at an unlocked cell, and a
    /// selection of one cell stands for the cells in use (spec §6.1), taking in the active cell when it is beyond
    /// them. Hidden columns are passed over, and a cell in one moves nothing; nor does coming round to where it began.
    /// Always TRUE.
    /// </summary>
    private Operand UnlockedNextOrPrevious(ExcelCalculator? active, bool forward)
    {
        if (active is null)
        {
            return Operand.Missing;
        }

        var document = active.Document;
        var state = document.State;
        var selection = Runner.Selection;
        var start = Runner.ActiveCell;
        if (state.GetColumnWidth(start.Column) == 0)
        {
            return Operand.Of(true);
        }

        int step = forward ? 1 : -1;
        int index = 0;
        for (int i = 0; i < selection.Count; i++)
        {
            if (selection[i].Contains(start))
            {
                index = i;
                break;
            }
        }

        var area = selection[index];
        bool single = selection.Count == 1 && area.FirstRow == area.LastRow && area.FirstColumn == area.LastColumn;
        bool locking = state.IsProtected;
        var (row, column) = (start.Row, start.Column);
        int rows = 0, columns = 0;
        if (locking)
        {
            // The cell and its range are kept within the cells in use; one cell stands for all of them.
            (rows, columns) = CellsInUse(document);
            (row, column) = (Math.Min(rows, row), Math.Min(columns, column));
            area = single
                ? new ExcelRange(0, 0, Math.Max(row, rows - 1), Math.Max(column, columns - 1))
                : Within(area);
        }

        var (startRow, startColumn, startIndex) = (row, column, index);
        while (true)
        {
            if (column != (forward ? area.LastColumn : area.FirstColumn))
            {
                column += step;
            }
            else if (row != (forward ? area.LastRow : area.FirstRow))
            {
                row += step;
                column = forward ? area.FirstColumn : area.LastColumn;
            }
            else
            {
                if (!(locking && single))
                {
                    // On to the next range of the selection, round from the last to the first.
                    index = (index + step + selection.Count) % selection.Count;
                    area = locking ? Within(selection[index]) : selection[index];
                }

                (row, column) = forward ? (area.FirstRow, area.FirstColumn) : (area.LastRow, area.LastColumn);
            }

            if (row == startRow && column == startColumn && index == startIndex)
            {
                return Operand.Of(true);
            }

            if (state.GetColumnWidth(column) != 0 && !(locking && (document.Cells.Find(row, column)?.IsLocked ?? true)))
            {
                break;
            }
        }

        var cell = new ExcelCellAddress(row, column);
        if (single)
        {
            Runner.Selection = [new ExcelRange(row, column, row, column)];
        }

        Runner.ActiveCell = cell;
        Reveal(cell);
        Runner.Changed.Add(document);
        return Operand.Of(true);

        ExcelRange Within(ExcelRange range) => new(
            Math.Min(rows, range.FirstRow), Math.Min(columns, range.FirstColumn), Math.Min(rows, range.LastRow), Math.Min(columns, range.LastColumn));
    }

    /// <summary>
    /// The rows and columns of cells Excel has in use (spec §6.1): those the document was read with, and any cell
    /// since given a value or formatting, a blank one unlocked included (`Unlocked Cells`: unlocking C4 on a sheet that
    /// used A1:B4 takes in column C).
    /// </summary>
    private static (int Rows, int Columns) CellsInUse(ExcelDocument document)
    {
        var (state, cells) = (document.State, document.Cells);
        int rows = state.GridRows, columns = state.GridColumns;
        for (int row = 0; row < cells.RowCount; row++)
        {
            for (int column = 0; column < cells.ColumnCount; column++)
            {
                cells.GetWords(row, column, out ushort word0, out ushort word1, out ushort word2);
                if ((word0, word1, word2) != (0, 0, BlankWord2))
                {
                    rows = Math.Max(rows, row + 1);
                    columns = Math.Max(columns, column + 1);
                }
            }
        }

        return (rows, columns);
    }

    /// <summary>A blank cell's third word as Excel makes it: locked, and nothing else (spec §9).</summary>
    private const ushort BlankWord2 = 1 << CellWords.LockedBit;
}
