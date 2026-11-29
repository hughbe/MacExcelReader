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
    /// PASTE.SPECIAL: like a copy's <see cref="Paste"/>, only part of each copied cell (`Format Commands`, `Edge
    /// Commands`). Formulas pastes a formula moved as PASTE moves it, or a constant, keeping the target's formats;
    /// values pastes a constant as it is stored and a formula's result as typed, keeping the formats; formats pastes the
    /// formats alone. An empty copied cell empties its target's contents.
    /// <para>
    /// An operation combines what is pasted with a number constant it lands on, the result entered as typed (10 added to
    /// 1 is the integer 11); pasting formulas, a copied formula becomes part of a new one (=A8+1 added to 3, one column
    /// right, is <c>=3+(D8+1)</c>), and a target formula does too (<c>=(1+1)+5</c>). On an empty target the copied cell
    /// is pasted as without one; an empty copied cell, text on either side, or TRUE, FALSE or an error landed on leave
    /// the target's value. Pasting everything takes the copied formats. False for a copied logical value or error,
    /// which the experiments have not shown.
    /// </para>
    /// </summary>
    public static bool PasteSpecial(ExcelDocument document, ExcelRange source, ExcelRange target, PastePart part, PasteOperation operation, ref ExcelArithmetic arithmetic)
    {
        if (part == PastePart.All && operation == PasteOperation.None)
        {
            return Paste(document, source, target, cut: false);
        }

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
        int down = targetRows % rows == 0 ? targetRows / rows : 1;
        int across = targetColumns % columns == 0 ? targetColumns / columns : 1;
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

                        int movedRows = row - source.FirstRow - r, movedColumns = column - source.FirstColumn - c;
                        if (!PutPart(document, row, column, cells[r, c], part, operation, movedRows, movedColumns, ref arithmetic))
                        {
                            return false;
                        }
                    }
                }
            }
        }

        return true;
    }

    private static bool PutPart(ExcelDocument document, int row, int column, ExcelCell? source, PastePart part, PasteOperation operation, int rows, int columns, ref ExcelArithmetic arithmetic)
    {
        if (part == PastePart.Formats)
        {
            if (source is null)
            {
                document.Cells.Find(row, column)?.ClearFormats();
            }
            else
            {
                document.Cells[row, column].CopyFormatsFrom(source);
            }

            return true;
        }

        if (source is null || !source.HasValue)
        {
            if (operation == PasteOperation.None)
            {
                document.Cells.Find(row, column)?.Clear();
            }
            else if (part == PastePart.All)
            {
                // A blank copied cell leaves the value it lands on, but everything still takes its formats.
                if (source is null)
                {
                    document.Cells.Find(row, column)?.ClearFormats();
                }
                else
                {
                    document.Cells[row, column].CopyFormatsFrom(source);
                }
            }

            return true;
        }

        var target = document.Cells[row, column];
        if (operation != PasteOperation.None && target.HasValue)
        {
            return Combine(document, target, source, part, operation, rows, columns, ref arithmetic);
        }

        if (part == PastePart.All)
        {
            return Put(document, row, column, source, rows, columns);
        }

        var kept = new ExcelCell();
        kept.CopyFrom(target);
        if (part == PastePart.Formulas)
        {
            if (!Put(document, row, column, source, rows, columns))
            {
                return false;
            }
        }
        else if (source.Formula is { } formula)
        {
            target.SetValue(formula.Result);
        }
        else
        {
            // A constant keeps the form it is stored in (a whole number typed as 1.0 stays a number).
            target.CopyFrom(source);
        }

        target.CopyFormatsFrom(kept);
        return true;
    }

    // An operation on a target holding a value (PasteSpecial): a number constant combined with the copied number,
    // and a formula on either side (the target's, or a copied one when pasting formulas or everything) making a new
    // formula, each formula in parentheses: =(1+1)+5, =3+(D8+1). Text on either side, or a logical value or error
    // target, leaves the target. Pasting everything takes the copied formats.
    private static bool Combine(ExcelDocument document, ExcelCell target, ExcelCell source, PastePart part, PasteOperation operation, int rows, int columns, ref ExcelArithmetic arithmetic)
    {
        var copiedFormula = part == PastePart.Values ? null : source.Formula;
        var copied = copiedFormula is null ? source.Formula?.Result ?? source.Value : default;
        bool targetNumber = target.Type is ExcelCellType.Integer or ExcelCellType.Number;
        if (!targetNumber && target.Formula is null || copiedFormula is null && copied.Kind == ExcelValueKind.Text)
        {
            // Text, TRUE or an error where the operation lands, or copied text: the target's value stays (`Edge Commands`).
            if (part == PastePart.All)
            {
                target.CopyFormatsFrom(source);
            }

            return true;
        }

        if (copiedFormula is null && copied.Kind != ExcelValueKind.Number)
        {
            return false;
        }

        if (target.Formula is not null || copiedFormula is not null)
        {
            string left = target.Formula is { } own ? "(" + own.ToText(document)[1..] + ")" : ExcelValueFormatter.FormatGeneral(target.Value.Number);
            string right;
            if (copiedFormula is not null)
            {
                if (ReferenceEditor.Copy(copiedFormula, rows, columns) is not { } moved)
                {
                    return false;
                }

                right = "(" + moved.ToText(document)[1..] + ")";
            }
            else
            {
                right = ExcelValueFormatter.FormatGeneral(copied.Number);
            }

            char sign = operation switch { PasteOperation.Add => '+', PasteOperation.Subtract => '-', PasteOperation.Multiply => '*', _ => '/' };
            try
            {
                target.SetFormula(ExcelFormula.Parse("=" + left + sign + right, document));
            }
            catch (ExcelFormulaSyntaxException)
            {
                return false;
            }
        }
        else
        {
            double landed = target.Value.Number;
            double result = operation switch
            {
                PasteOperation.Add => arithmetic.Add(landed, copied.Number),
                PasteOperation.Subtract => arithmetic.Subtract(landed, copied.Number),
                PasteOperation.Multiply => arithmetic.Multiply(landed, copied.Number),
                _ => arithmetic.Divide(landed, copied.Number),
            };
            if (arithmetic.Failed)
            {
                arithmetic = default;
                return false;
            }

            target.SetValue(result);
        }

        if (part == PastePart.All)
        {
            target.CopyFormatsFrom(source);
        }

        return true;
    }

    /// <summary>
    /// SORT's move: line <c>i</c> of the range (a row, or a column) takes what line <c>order[i]</c> held, the cells
    /// moved whole, a formula's relative references moving with it as a copy's do (off the sheet #REF!), and no other
    /// reference changing (`Sort`).
    /// </summary>
    public static bool Reorder(ExcelDocument document, ExcelRange range, bool rows, int[] order)
    {
        if (HasSharedFormulas(document))
        {
            return false;
        }

        int first = rows ? range.FirstRow : range.FirstColumn;
        int bandFirst = rows ? range.FirstColumn : range.FirstRow, bandLast = rows ? range.LastColumn : range.LastRow;
        var cells = new ExcelCell?[order.Length, bandLast - bandFirst + 1];
        for (int line = 0; line < order.Length; line++)
        {
            for (int b = bandFirst; b <= bandLast; b++)
            {
                cells[line, b - bandFirst] = rows ? Snapshot(document, first + line, b) : Snapshot(document, b, first + line);
            }
        }

        for (int line = 0; line < order.Length; line++)
        {
            int moved = line - order[line];
            for (int b = bandFirst; b <= bandLast; b++)
            {
                var cell = cells[order[line], b - bandFirst];
                bool done = rows
                    ? Put(document, first + line, b, cell, moved, 0)
                    : Put(document, b, first + line, cell, 0, moved);
                if (!done)
                {
                    return false;
                }
            }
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
