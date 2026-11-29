using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// The cell edits of Excel's commands (docs/Calculation.md): filling and pasting copies of cells, whose relative
/// references move with them; cutting and pasting, and inserting and deleting cells, which move cells and change every
/// reference to them in the document's formulas and names.
/// </summary>
internal static class CellEditing
{
    /// <summary>FILL.DOWN and FILL.RIGHT: the first row (or column) of the range copied into the rest.</summary>
    public static bool Fill(ExcelDocument document, ExcelRange range, bool down)
    {
        int lines = down ? range.LastColumn - range.FirstColumn + 1 : range.LastRow - range.FirstRow + 1;
        for (int line = 0; line < lines; line++)
        {
            int sourceRow = down ? range.FirstRow : range.FirstRow + line;
            int sourceColumn = down ? range.FirstColumn + line : range.FirstColumn;
            var source = Snapshot(document, sourceRow, sourceColumn);
            int last = down ? range.LastRow : range.LastColumn;
            for (int to = (down ? sourceRow : sourceColumn) + 1; to <= last; to++)
            {
                int row = down ? to : sourceRow, column = down ? sourceColumn : to;
                if (!Put(document, row, column, source, row - sourceRow, column - sourceColumn))
                {
                    return false;
                }
            }
        }

        return true;
    }

    /// <summary>
    /// PASTE: a copy fills the selection with as many copies as fit when it is a whole number of them, otherwise one
    /// at its first cell, relative references moving with each; a cut moves the cells to the selection's first cell,
    /// and every reference to cells inside what was cut follows them.
    /// </summary>
    public static bool Paste(ExcelDocument document, ExcelRange source, ExcelRange target, bool cut)
    {
        if (HasSharedFormulas(document))
        {
            return false;
        }

        int rows = source.LastRow - source.FirstRow + 1, columns = source.LastColumn - source.FirstColumn + 1;
        var cells = new ExcelCell?[rows, columns];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                cells[r, c] = Snapshot(document, source.FirstRow + r, source.FirstColumn + c);
            }
        }

        int targetRows = target.LastRow - target.FirstRow + 1, targetColumns = target.LastColumn - target.FirstColumn + 1;
        int down = !cut && targetRows % rows == 0 ? targetRows / rows : 1;
        int across = !cut && targetColumns % columns == 0 ? targetColumns / columns : 1;
        if (cut)
        {
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < columns; c++)
                {
                    Reset(document, source.FirstRow + r, source.FirstColumn + c);
                }
            }
        }

        for (int i = 0; i < down; i++)
        {
            for (int j = 0; j < across; j++)
            {
                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < columns; c++)
                    {
                        int row = target.FirstRow + i * rows + r, column = target.FirstColumn + j * columns + c;
                        if (row >= ExcelCellGrid.MaxRows || column >= ExcelCellGrid.MaxColumns)
                        {
                            continue;
                        }

                        if (!Put(document, row, column, cells[r, c], row - source.FirstRow - r, column - source.FirstColumn - c, move: cut))
                        {
                            return false;
                        }
                    }
                }
            }
        }

        if (cut)
        {
            int dr = target.FirstRow - source.FirstRow, dc = target.FirstColumn - source.FirstColumn;
            AdjustAll(document, area => area.FirstRow >= source.FirstRow && area.LastRow <= source.LastRow && area.FirstColumn >= source.FirstColumn && area.LastColumn <= source.LastColumn
                ? new CellArea(area.FirstRow + dr, area.LastRow + dr, area.FirstColumn + dc, area.LastColumn + dc)
                : area);
        }

        return true;
    }

    /// <summary>
    /// INSERT and EDIT.DELETE: rows (or columns) of cells inserted (<paramref name="count"/> above 0) or deleted at
    /// <paramref name="at"/>, within the band of the other axis, the cells after them moving; every reference follows
    /// (see <see cref="ReferenceEditor.Shift"/>).
    /// </summary>
    public static bool Shift(ExcelDocument document, bool rows, int at, int count, int bandFirst, int bandLast)
    {
        if (HasSharedFormulas(document))
        {
            return false;
        }

        int limit = rows ? document.Cells.RowCount : document.Cells.ColumnCount;
        bandLast = Math.Min(bandLast, (rows ? document.Cells.ColumnCount : document.Cells.RowCount) - 1);
        void Move(int from, int to)
        {
            for (int b = bandFirst; b <= bandLast; b++)
            {
                var (fromRow, fromColumn) = rows ? (from, b) : (b, from);
                var (toRow, toColumn) = rows ? (to, b) : (b, to);
                var cell = Snapshot(document, fromRow, fromColumn);
                Reset(document, fromRow, fromColumn);
                if (to <= (rows ? ExcelCellGrid.MaxRows - 1 : ExcelCellGrid.MaxColumns - 1))
                {
                    Put(document, toRow, toColumn, cell, 0, 0, move: true);
                }
            }
        }

        if (count > 0)
        {
            for (int line = limit - 1; line >= at; line--)
            {
                Move(line, line + count);
            }
        }
        else
        {
            for (int line = at; line < Math.Min(at - count, limit); line++)
            {
                for (int b = bandFirst; b <= bandLast; b++)
                {
                    Reset(document, rows ? line : b, rows ? b : line);
                }
            }

            for (int line = at - count; line < limit; line++)
            {
                Move(line, line + count);
            }
        }

        AdjustAll(document, area => ReferenceEditor.Shift(area, rows, at, count, bandFirst, bandLast));
        return true;
    }

    // Every formula and name definition of the document, its references moved as map says.
    private static void AdjustAll(ExcelDocument document, Func<CellArea, CellArea?> map)
    {
        foreach (var entry in document.Cells.NonEmptyCells)
        {
            var cell = entry.GetCell();
            if (cell.Formula is { } formula && ReferenceEditor.Adjust(formula.Expression, map) is { } expression)
            {
                var adjusted = new ExcelFormula(expression, formula.Fixups);
                adjusted.SetResult(formula.Result);
                cell.SetFormula(adjusted);
            }
        }

        foreach (var name in document.Names)
        {
            if (ReferenceEditor.Adjust(name.Definition.Span, map) is { } definition)
            {
                name.Definition = definition;
            }
        }
    }

    private static bool HasSharedFormulas(ExcelDocument document)
    {
        foreach (var entry in document.Cells.NonEmptyCells)
        {
            if (entry.GetCell().Formula is { } formula && (formula.IsArrayFormula || formula.IsTable || ReferenceEditor.HasMemoryAreas(formula.Expression)))
            {
                return true;
            }
        }

        return false;
    }

    // A detached copy of a cell, or null for none.
    private static ExcelCell? Snapshot(ExcelDocument document, int row, int column)
    {
        if (document.Cells.Find(row, column) is not { } cell)
        {
            return null;
        }

        var copy = new ExcelCell();
        copy.CopyFrom(cell);
        return copy;
    }

    private static void Reset(ExcelDocument document, int row, int column)
    {
        if (document.Cells.Find(row, column) is { } cell)
        {
            cell.Clear();
            cell.ClearFormats();
        }
    }

    // Puts a copy of a cell somewhere: its formula's relative references moved by the offset (or, for a move, kept).
    private static bool Put(ExcelDocument document, int row, int column, ExcelCell? source, int rows, int columns, bool move = false)
    {
        if (source is null)
        {
            Reset(document, row, column);
            return true;
        }

        var target = document.Cells[row, column];
        target.CopyFrom(source);
        if (source.Formula is { } formula)
        {
            var copy = move ? new ExcelFormula(formula.Expression, formula.Fixups) : ReferenceEditor.Copy(formula, rows, columns);
            if (copy is null)
            {
                return false;
            }

            copy.SetResult(formula.Result);
            target.SetFormula(copy);
        }

        return true;
    }
}
