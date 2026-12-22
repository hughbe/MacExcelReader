using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>What became of a cell edit.</summary>
internal enum EditOutcome
{
    /// <summary>The cells changed.</summary>
    Done,

    /// <summary>Excel refused the edit with an alert and the command gave #VALUE!, nothing changed.</summary>
    Illegal,

    /// <summary>Excel refused the edit with an alert but the command gave TRUE, nothing changed.</summary>
    Abandoned,

    /// <summary>
    /// Excel stopped the edit partway with an alert and the command gave #VALUE!; what it changed before stopping stays.
    /// </summary>
    Stopped,

    /// <summary>An edit the editor does not carry out.</summary>
    Unsupported,
}

/// <summary>
/// The cell edits of Excel's commands (docs/Calculation.md): filling and pasting copies of cells, whose relative
/// references move with them; cutting and pasting, and inserting and deleting cells, which move cells and change every
/// reference to them in the document's formulas and names.
/// </summary>
internal static class CellEditing
{
    /// <summary>
    /// FILL.DOWN and FILL.RIGHT: the first row (or column) of the range pasted as a copy into each of the others
    /// (<see cref="Copy"/>): a copied part of an array formula is a new array in each (`Array Editing` R01, R02), a
    /// table cell its value (R03). Filling over part of an array or table is refused, the command still giving TRUE
    /// (A16, I13); filling over the whole of one overwrites it (I14, P12).
    /// </summary>
    public static EditOutcome Fill(ExcelDocument document, ExcelRange range, bool down, ExcelVersion version)
    {
        int lines = down ? range.LastRow - range.FirstRow : range.LastColumn - range.FirstColumn;
        var target = down
            ? new ExcelRange(range.FirstRow + 1, range.FirstColumn, range.LastRow, range.LastColumn)
            : new ExcelRange(range.FirstRow, range.FirstColumn + 1, range.LastRow, range.LastColumn);
        if (lines > 0 && SharedFormulas.Crosses(document, target, SharedFormulas.Check.Change))
        {
            return EditOutcome.Abandoned;
        }

        var source = down
            ? new ExcelRange(range.FirstRow, range.FirstColumn, range.FirstRow, range.LastColumn)
            : new ExcelRange(range.FirstRow, range.FirstColumn, range.LastRow, range.FirstColumn);
        var cells = Snapshot(document, source);
        var arrays = ArraysIn(document, source);
        var arithmetic = default(ExcelArithmetic);
        document.TakeIn(range);
        for (int line = 1; line <= lines; line++)
        {
            PasteOnce(document, source, cells, arrays, down ? range.FirstRow + line : range.FirstRow, down ? range.FirstColumn : range.FirstColumn + line,
                PastePart.All, PasteOperation.None, version, ref arithmetic);
        }

        return EditOutcome.Done;
    }

    /// <summary>
    /// PASTE: a copy fills the selection with as many copies as fit when it is a whole number of them, otherwise one
    /// at its first cell, relative references moving with each; a cut moves the cells to the selection's first cell,
    /// and every reference to them follows (see <see cref="Cut"/>).
    /// </summary>
    public static EditOutcome Paste(ExcelDocument document, ExcelRange source, ExcelRange target, bool cut, ExcelVersion version)
    {
        var arithmetic = default(ExcelArithmetic);
        return cut ? Cut(document, source, target) : Copy(document, source, target, PastePart.All, PasteOperation.None, version, ref arithmetic);
    }

    /// <summary>
    /// PASTE and PASTE.SPECIAL of copied cells (`Array Editing`). Each way, a paste area one cell
    /// across takes one copy and a larger one must be a whole number of copies (3e.0d in 1.00: "Copy and Paste areas
    /// are different shapes"); a paste overlapping the copied cells must have them on one of its copies ("Selection is
    /// invalid"; R24, R31, P18). Either refusal gives #VALUE! and changes nothing. Each copy is checked as it is pasted, and a refused
    /// one stops the paste, the copies before it staying and the command still giving TRUE: without an operation, one
    /// over part of an array formula or table (A12, P01, R07); with one, one landing on a table cell, or on any array
    /// cell when more than one cell was copied (`2c.08` in 1.00; R10). A combined formula too long to enter stops the
    /// paste with #VALUE!, the cells pasted before it staying (W26, W37, W38).
    /// </summary>
    private static EditOutcome Copy(ExcelDocument document, ExcelRange source, ExcelRange target, PastePart part, PasteOperation operation, ExcelVersion version, ref ExcelArithmetic arithmetic)
    {
        int rows = source.LastRow - source.FirstRow + 1, columns = source.LastColumn - source.FirstColumn + 1;
        int targetRows = target.LastRow - target.FirstRow + 1, targetColumns = target.LastColumn - target.FirstColumn + 1;
        int down = targetRows == 1 ? 1 : targetRows % rows == 0 ? targetRows / rows : 0;
        int across = targetColumns == 1 ? 1 : targetColumns % columns == 0 ? targetColumns / columns : 0;
        if (down == 0 || across == 0 || target.FirstRow + down * rows > ExcelCellGrid.MaxRows || target.FirstColumn + across * columns > ExcelCellGrid.MaxColumns)
        {
            return EditOutcome.Illegal;
        }

        var whole = Clip(target.FirstRow, target.FirstColumn, down * rows, across * columns);
        if (Overlaps(whole, source) && ((source.FirstRow - whole.FirstRow) % rows != 0 || (source.FirstColumn - whole.FirstColumn) % columns != 0))
        {
            return EditOutcome.Illegal;
        }

        var cells = Snapshot(document, source);
        var arrays = ArraysIn(document, source);
        if (operation != PasteOperation.None && part != PastePart.Formats)
        {
            Unshare(document, source, cells, arrays);
        }

        document.TakeIn(whole);
        bool pasted = false;
        for (int i = 0; i < down; i++)
        {
            for (int j = 0; j < across; j++)
            {
                int firstRow = target.FirstRow + i * rows, firstColumn = target.FirstColumn + j * columns;
                if (firstRow >= ExcelCellGrid.MaxRows || firstColumn >= ExcelCellGrid.MaxColumns)
                {
                    continue;
                }

                var paste = Clip(firstRow, firstColumn, rows, columns);
                bool refused = operation == PasteOperation.None
                    ? SharedFormulas.Crosses(document, paste, SharedFormulas.Check.Change)
                    : LandsOnShared(document, paste, arrays: rows * columns > 1);
                if (refused)
                {
                    return pasted ? EditOutcome.Done : EditOutcome.Abandoned;
                }

                if (!PasteOnce(document, source, cells, arrays, firstRow, firstColumn, part, operation, version, ref arithmetic))
                {
                    return EditOutcome.Stopped;
                }

                pasted = true;
            }
        }

        return EditOutcome.Done;
    }

    // With an operation, copied array and table cells are combined as ordinary cells (`Array Editing` W10–W20): a
    // table cell as its value, entered as typed; an array cell as the array's formula moved to the cell as a copy
    // moves it, an ordinary formula (pasting values, its value). So {=A3:A5*2} over C3:C5, its C5 copied to F5, is
    // =D5:D7*2 there, alone or combined with what F5 holds.
    private static void Unshare(ExcelDocument document, ExcelRange source, ExcelCell?[,] cells, List<(SharedFormulas.Block Block, ExcelFormula Anchor)> arrays)
    {
        for (int r = 0; r < cells.GetLength(0); r++)
        {
            for (int c = 0; c < cells.GetLength(1); c++)
            {
                if (cells[r, c] is not { Formula: { } formula } cell)
                {
                    continue;
                }

                if (formula.IsTable)
                {
                    cell.SetValue(formula.Result);
                }
                else if (formula.IsArrayFormula && ArrayAt(arrays, source.FirstRow + r, source.FirstColumn + c) is var (block, anchor))
                {
                    // The array's formula as its first cell holds it, moved to this cell.
                    var expression = new ExcelFormula(anchor.SharedExpression.ToArray(), anchor.SharedFixups.ToArray());
                    var moved = ReferenceEditor.Copy(expression, source.FirstRow + r - block.Anchor.Row, source.FirstColumn + c - block.Anchor.Column)!;
                    moved.SetResult(formula.Result);
                    cell.SetFormula(moved);
                }
            }
        }

        static (SharedFormulas.Block, ExcelFormula)? ArrayAt(List<(SharedFormulas.Block Block, ExcelFormula Anchor)> arrays, int row, int column)
        {
            foreach (var (block, anchor) in arrays)
            {
                var range = block.Range;
                if (row >= range.FirstRow && row <= range.LastRow && column >= range.FirstColumn && column <= range.LastColumn)
                {
                    return (block, anchor);
                }
            }

            return null;
        }
    }

    // Whether an operation's paste lands on a table cell, or (when more than one cell was copied) an array cell.
    private static bool LandsOnShared(ExcelDocument document, ExcelRange paste, bool arrays)
    {
        foreach (var block in SharedFormulas.Blocks(document))
        {
            if ((block.Table || arrays) && Overlaps(block.Range, paste))
            {
                return true;
            }
        }

        return false;
    }

    // One copy of the copied cells, its first cell at (firstRow, firstColumn), cells off the sheet left out. Pasting
    // everything or formulas, a copied part of an array is a new array over the cells it lands on, its relative
    // references moved by as far as its first cell is from the copied array's (`Array Editing` A09, R06), and a
    // table cell is its value (P25, R09). An operation landing on an array's first cell combines the array's formula
    // (R28, R30: 1 added to {=A3:A5*2} is {=(A3:A5*2)+1}); landing on its other cells it changes nothing (R11).
    private static bool PasteOnce(ExcelDocument document, ExcelRange source, ExcelCell?[,] cells, List<(SharedFormulas.Block Block, ExcelFormula Anchor)> arrays,
        int firstRow, int firstColumn, PastePart part, PasteOperation operation, ExcelVersion version, ref ExcelArithmetic arithmetic)
    {
        bool formulas = part is PastePart.All or PastePart.Formulas;
        int rowOffset = firstRow - source.FirstRow, columnOffset = firstColumn - source.FirstColumn;
        for (int r = 0; r < cells.GetLength(0); r++)
        {
            for (int c = 0; c < cells.GetLength(1); c++)
            {
                int row = firstRow + r, column = firstColumn + c;
                if (row >= ExcelCellGrid.MaxRows || column >= ExcelCellGrid.MaxColumns)
                {
                    continue;
                }

                var cell = cells[r, c];
                if (formulas && cell?.Formula is { IsArrayFormula: true })
                {
                    continue;
                }

                if (formulas && cell?.Formula is { IsTable: true } table)
                {
                    var landed = document.Cells[row, column];
                    var kept = new ExcelCell();
                    kept.CopyFrom(landed);
                    landed.CopyFrom(cell);
                    landed.SetValue(table.Result);
                    if (part == PastePart.Formulas)
                    {
                        landed.CopyFormatsFrom(kept);
                    }

                    continue;
                }

                if (operation != PasteOperation.None && document.Cells.Find(row, column)?.Formula is { IsArrayFormula: true } member)
                {
                    if (member.IsSharedAnchor && cell is { HasValue: true } && member.SharedRange is { } range
                        && !CombineArray(document, member, range, cell, part, operation, rowOffset, columnOffset, version))
                    {
                        return false;
                    }

                    continue;
                }

                if (part == PastePart.All && operation == PasteOperation.None)
                {
                    Put(document, row, column, cell, rowOffset, columnOffset);
                }
                else if (!PutPart(document, row, column, cell, part, operation, rowOffset, columnOffset, version, ref arithmetic))
                {
                    return false;
                }
            }
        }

        if (formulas && operation == PasteOperation.None)
        {
            foreach (var (block, anchor) in arrays)
            {
                var shared = block.Range;
                int partFirstRow = Math.Max(shared.FirstRow, source.FirstRow), partFirstColumn = Math.Max(shared.FirstColumn, source.FirstColumn);
                int partLastRow = Math.Min(shared.LastRow, source.LastRow), partLastColumn = Math.Min(shared.LastColumn, source.LastColumn);
                int toRow = partFirstRow + rowOffset, toColumn = partFirstColumn + columnOffset;
                if (toRow < ExcelCellGrid.MaxRows && toColumn < ExcelCellGrid.MaxColumns)
                {
                    SharedFormulas.PasteArray(document, anchor, block.Anchor, Clip(toRow, toColumn, partLastRow - partFirstRow + 1, partLastColumn - partFirstColumn + 1));
                }
            }
        }

        return true;
    }

    // The combined formulas are built as text and compiled again, in English whatever the document's language, which
    // gives back every token (French text can not: docs/ExcelBugs.md), and with the release's functions.
    //
    // An operation landing on an array formula's first cell: the array's formula in parentheses, the sign, and the
    // copied number or (pasting formulas or everything) the copied formula moved, in parentheses. Copied text, a
    // logical value or an error leaves it.
    private static bool CombineArray(ExcelDocument document, ExcelFormula anchor, ExcelRange range, ExcelCell source, PastePart part, PasteOperation operation, int rows, int columns, ExcelVersion version)
    {
        string right;
        if (part != PastePart.Values && source.Formula is { } copied)
        {
            if (ReferenceEditor.Copy(copied, rows, columns) is not { } moved)
            {
                return false;
            }

            right = "(" + moved.ToText(document, ExcelLanguage.English)[1..] + ")";
        }
        else
        {
            var value = source.Formula?.Result ?? source.Value;
            if (value.Kind != ExcelValueKind.Number)
            {
                return true;
            }

            right = ExcelValueFormatter.FormatGeneral(value.Number);
        }

        string text = anchor.ToText(document, ExcelLanguage.English);
        try
        {
            document.SetArrayFormula(range, "=(" + text[2..^1] + ")" + Sign(operation) + right, version, ExcelLanguage.English);
        }
        catch (ExcelFormulaSyntaxException)
        {
            return false;
        }

        if (part == PastePart.All)
        {
            document.Cells[range.First].CopyFormatsFrom(source);
        }

        return true;
    }

    private static char Sign(PasteOperation operation)
        => operation switch { PasteOperation.Add => '+', PasteOperation.Subtract => '-', PasteOperation.Multiply => '*', _ => '/' };

    /// <summary>
    /// PASTE of cut cells (`Array Editing`): refused with #VALUE! when it would move part of an array formula or table,
    /// or a table without the row of formulas above it and the column of values left of it (A07, T04, I05, I06), or
    /// land on part of one outside the cut cells (I09). Every reference follows each of its corners that was cut, and
    /// is then the box around them: A3:A5 with A4:A6 cut to H7 is A3:H8 (P13), A4:A6 with A3:A5 cut is A6:H8 (I15).
    /// </summary>
    private static EditOutcome Cut(ExcelDocument document, ExcelRange source, ExcelRange target)
    {
        int rows = source.LastRow - source.FirstRow + 1, columns = source.LastColumn - source.FirstColumn + 1;
        if (SharedFormulas.Crosses(document, Clip(target.FirstRow, target.FirstColumn, rows, columns), SharedFormulas.Check.Change, lifted: source)
            || SharedFormulas.Crosses(document, source, SharedFormulas.Check.Move))
        {
            return EditOutcome.Illegal;
        }

        var cells = new ExcelCell?[rows, columns];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                cells[r, c] = Snapshot(document, source.FirstRow + r, source.FirstColumn + c);
                Reset(document, source.FirstRow + r, source.FirstColumn + c);
            }
        }

        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                int row = target.FirstRow + r, column = target.FirstColumn + c;
                if (row < ExcelCellGrid.MaxRows && column < ExcelCellGrid.MaxColumns)
                {
                    Put(document, row, column, cells[r, c], 0, 0, move: true);
                }
            }
        }

        int dr = target.FirstRow - source.FirstRow, dc = target.FirstColumn - source.FirstColumn;
        bool Cut(int row, int column) => row >= source.FirstRow && row <= source.LastRow && column >= source.FirstColumn && column <= source.LastColumn;
        AdjustAll(document, area =>
        {
            var (firstRow, firstColumn) = Cut(area.FirstRow, area.FirstColumn) ? (area.FirstRow + dr, area.FirstColumn + dc) : (area.FirstRow, area.FirstColumn);
            var (lastRow, lastColumn) = Cut(area.LastRow, area.LastColumn) ? (area.LastRow + dr, area.LastColumn + dc) : (area.LastRow, area.LastColumn);
            return new CellArea(Math.Min(firstRow, lastRow), Math.Max(firstRow, lastRow), Math.Min(firstColumn, lastColumn), Math.Max(firstColumn, lastColumn));
        });
        return EditOutcome.Done;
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
    /// the target's value, and so does a copied logical value or error; a copied formula still combines (<c>=5+(1>0)</c>).
    /// Pasting everything takes the copied formats.
    /// </para>
    /// </summary>
    public static EditOutcome PasteSpecial(ExcelDocument document, ExcelRange source, ExcelRange target, PastePart part, PasteOperation operation, ExcelVersion version, ref ExcelArithmetic arithmetic)
        => Copy(document, source, target, part, operation, version, ref arithmetic);

    private static bool PutPart(ExcelDocument document, int row, int column, ExcelCell? source, PastePart part, PasteOperation operation, int rows, int columns, ExcelVersion version, ref ExcelArithmetic arithmetic)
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
            return Combine(document, target, source, part, operation, rows, columns, version, ref arithmetic);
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
    private static bool Combine(ExcelDocument document, ExcelCell target, ExcelCell source, PastePart part, PasteOperation operation, int rows, int columns, ExcelVersion version, ref ExcelArithmetic arithmetic)
    {
        var copiedFormula = part == PastePart.Values ? null : source.Formula;
        var copied = copiedFormula is null ? source.Formula?.Result ?? source.Value : default;
        bool targetNumber = target.Type is ExcelCellType.Integer or ExcelCellType.Number;
        if (!targetNumber && target.Formula is null || copiedFormula is null && copied.Kind != ExcelValueKind.Number)
        {
            // Text, TRUE or an error where the operation lands, or copied text, TRUE, FALSE or an error: the target's
            // value stays (`Edge Commands`, `Last Commands`).
            if (part == PastePart.All)
            {
                target.CopyFormatsFrom(source);
            }

            return true;
        }

        if (target.Formula is not null || copiedFormula is not null)
        {
            string left = target.Formula is { } own ? "(" + own.ToText(document, ExcelLanguage.English)[1..] + ")" : ExcelValueFormatter.FormatGeneral(target.Value.Number);
            string right;
            if (copiedFormula is not null)
            {
                if (ReferenceEditor.Copy(copiedFormula, rows, columns) is not { } moved)
                {
                    return false;
                }

                right = "(" + moved.ToText(document, ExcelLanguage.English)[1..] + ")";
            }
            else
            {
                right = ExcelValueFormatter.FormatGeneral(copied.Number);
            }

            char sign = Sign(operation);
            try
            {
                target.SetFormula(ExcelFormula.Parse("=" + left + sign + right, document, version, language: ExcelLanguage.English));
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
            // Dividing by 0 or overflowing enters the error, #DIV/0! or #NUM!, and the paste goes on (`Array Editing`
            // W22–W25).
            if (arithmetic.TakeError() is { } error)
            {
                target.SetValue(ExcelValue.FromErrorCode((byte)error));
            }
            else
            {
                // With precision as displayed the result is rounded to the format the cell ends up with (3e.06 in 1.00,
                // `Precision Paste`); a value pasted without an operation is not.
                var shown = part == PastePart.All ? source : target;
                target.SetValue(document.RoundsToDisplayed ? document.AsDisplayed(shown, result, ExcelLanguage.For(version)) : result);
            }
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
    /// reference changing (`Sort`). A table cell in the range, or an array formula that would not move whole, is
    /// refused (`Array Editing` I20, I21); an array that does moves with its line, keeping its values (R04, R05).
    /// </summary>
    public static EditOutcome Reorder(ExcelDocument document, ExcelRange range, bool rows, int[] order, List<ExcelRange>? movedArrays = null)
    {
        if (SharedFormulas.SplitsLines(document, range, rows))
        {
            return EditOutcome.Illegal;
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

        var arrays = ArraysIn(document, range);
        for (int line = 0; line < order.Length; line++)
        {
            int moved = line - order[line];
            for (int b = bandFirst; b <= bandLast; b++)
            {
                var cell = cells[order[line], b - bandFirst];
                var (row, column) = rows ? (first + line, b) : (b, first + line);
                if (cell?.Formula is { IsArrayFormula: true })
                {
                    Reset(document, row, column);
                }
                else
                {
                    Put(document, row, column, cell, rows ? moved : 0, rows ? 0 : moved);
                }
            }
        }

        // Each array, in one line, goes where its line went, its cells keeping their values.
        foreach (var (block, anchor) in arrays)
        {
            int from = (rows ? block.Range.FirstRow : block.Range.FirstColumn) - first;
            int to = Array.IndexOf(order, from);
            int moved = to - from;
            var shifted = rows
                ? new ExcelRange(block.Range.FirstRow + moved, block.Range.FirstColumn, block.Range.LastRow + moved, block.Range.LastColumn)
                : new ExcelRange(block.Range.FirstRow, block.Range.FirstColumn + moved, block.Range.LastRow, block.Range.LastColumn + moved);
            SharedFormulas.PasteArray(document, anchor, block.Anchor, shifted);
            movedArrays?.Add(shifted);
            for (int b = bandFirst; b <= bandLast; b++)
            {
                if (cells[from, b - bandFirst]?.Formula is { IsArrayFormula: true } old)
                {
                    var landed = document.Cells[rows ? first + to : b, rows ? b : first + to];
                    if (landed.Formula is { } formula)
                    {
                        formula.SetResult(old.Result);
                        landed.SetFormula(formula);
                    }
                }
            }
        }

        return EditOutcome.Done;
    }

    /// <summary>
    /// INSERT and EDIT.DELETE: rows (or columns) of cells inserted (<paramref name="count"/> above 0) or deleted at
    /// <paramref name="at"/>, within the band of the other axis, the cells after them moving; every reference follows
    /// (see <see cref="ReferenceEditor.Shift"/>). Refused when it would delete part of an array formula or table, or
    /// move part of one or a table without the row of formulas above it and the column of values left of it
    /// (`Array Editing`: A02, A14, P10, I01, I02, I03, I16, Q07).
    /// </summary>
    public static EditOutcome Shift(ExcelDocument document, bool rows, int at, int count, int bandFirst, int bandLast)
    {
        int end = count > 0 ? at : at - count;
        var moved = rows
            ? new ExcelRange(end, bandFirst, ExcelCellGrid.MaxRows - 1, bandLast)
            : new ExcelRange(bandFirst, end, bandLast, ExcelCellGrid.MaxColumns - 1);
        var deleted = rows ? new ExcelRange(at, bandFirst, end - 1, bandLast) : new ExcelRange(bandFirst, at, bandLast, end - 1);
        if (count < 0 && SharedFormulas.Crosses(document, deleted, SharedFormulas.Check.Change)
            || end < (rows ? ExcelCellGrid.MaxRows : ExcelCellGrid.MaxColumns) && SharedFormulas.Crosses(document, moved, SharedFormulas.Check.Move))
        {
            return EditOutcome.Illegal;
        }

        int limit = rows ? document.Cells.RowCount : document.Cells.ColumnCount;

        // The cells move only as far as the grid goes; references across the whole band move with them.
        int cellsLast = Math.Min(bandLast, (rows ? document.Cells.ColumnCount : document.Cells.RowCount) - 1);
        void Move(int from, int to)
        {
            for (int b = bandFirst; b <= cellsLast; b++)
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
            // The table grows only for cells that hold something: formats alone fall off its end (`Grow Reference`).
            bool grows = false;
            for (int line = Math.Max(at, limit - count); line < limit && !grows; line++)
            {
                for (int b = bandFirst; b <= cellsLast && !grows; b++)
                {
                    grows = document.Cells.Find(rows ? line : b, rows ? b : line) is { HasValue: true };
                }
            }

            for (int line = limit - 1; line >= at; line--)
            {
                if (grows || line + count < limit)
                {
                    Move(line, line + count);
                    continue;
                }

                for (int b = bandFirst; b <= cellsLast; b++)
                {
                    Reset(document, rows ? line : b, rows ? b : line);
                }
            }
        }
        else
        {
            for (int line = at; line < Math.Min(at - count, limit); line++)
            {
                for (int b = bandFirst; b <= cellsLast; b++)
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
        return EditOutcome.Done;
    }

    // Every formula and name definition of the document, its references moved as map says: an array formula's or
    // table's too (SharedFormulas.Remap), and each memory area's areas worked out again.
    private static void AdjustAll(ExcelDocument document, Func<CellArea, CellArea?> map)
    {
        foreach (var entry in document.Cells.NonEmptyCells)
        {
            var cell = entry.GetCell();
            if (cell.Formula is not { } formula)
            {
                continue;
            }

            if (formula.IsArrayFormula || formula.IsTable)
            {
                if (SharedFormulas.Remap(formula, map) is { } remapped)
                {
                    cell.SetFormula(remapped);
                }
            }
            else if (ReferenceEditor.Adjust(formula.Expression, map) is { } expression)
            {
                var adjusted = new ExcelFormula(expression, ReferenceEditor.RebuildMemoryAreas(expression, formula.Fixups));
                adjusted.SetResult(formula.Result);
                cell.SetFormula(adjusted);
            }
        }

        foreach (var name in document.Names)
        {
            if (ReferenceEditor.Adjust(name.Definition.Span, map) is { } definition)
            {
                name.MoveDefinition(definition);
            }
        }
    }

    private static bool Overlaps(ExcelRange a, ExcelRange b)
        => a.FirstRow <= b.LastRow && a.LastRow >= b.FirstRow && a.FirstColumn <= b.LastColumn && a.LastColumn >= b.FirstColumn;

    // The rows and columns from a cell that lie on the sheet.
    private static ExcelRange Clip(int row, int column, int rows, int columns)
        => new(row, column, Math.Min(row + rows, ExcelCellGrid.MaxRows) - 1, Math.Min(column + columns, ExcelCellGrid.MaxColumns) - 1);

    // The array formulas with cells in the range, each with its first cell's formula as it is now.
    private static List<(SharedFormulas.Block Block, ExcelFormula Anchor)> ArraysIn(ExcelDocument document, ExcelRange range)
    {
        var arrays = new List<(SharedFormulas.Block, ExcelFormula)>();
        foreach (var block in SharedFormulas.Blocks(document))
        {
            if (!block.Table && Overlaps(block.Range, range) && document.Cells.Find(block.Anchor.Row, block.Anchor.Column)?.Formula is { } anchor)
            {
                arrays.Add((block, anchor));
            }
        }

        return arrays;
    }

    // Detached copies of the range's cells, null for none.
    private static ExcelCell?[,] Snapshot(ExcelDocument document, ExcelRange range)
    {
        var cells = new ExcelCell?[range.LastRow - range.FirstRow + 1, range.LastColumn - range.FirstColumn + 1];
        for (int r = 0; r < cells.GetLength(0); r++)
        {
            for (int c = 0; c < cells.GetLength(1); c++)
            {
                cells[r, c] = Snapshot(document, range.FirstRow + r, range.FirstColumn + c);
            }
        }

        return cells;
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
