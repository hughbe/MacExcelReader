using MacExcelReader.Internal;

namespace MacExcelReader;

// SORT and the database commands (docs/Calculation.md, `Sort`, `Database Commands`).
internal sealed partial class CommandSession
{
    // How SORT ranks a cell (2a.01 in 1.00): numbers first, then text, TRUE, FALSE and errors, and blanks last
    // whatever the order.
    private const int NumberRank = 0, TextRank = 1, BlankRank = 3;

    // Within text's rank: text, then logical values, then errors.
    private enum RankedKind
    {
        Text,
        Logical,
        Error,
    }

    // A key's place: its row (sorting columns) or column (sorting rows), and whether it sorts descending.
    private readonly record struct SortKey(int Line, bool Descending);

    /// <summary>
    /// SORT(1 rows or 2 columns, key, order, key, order, key, order): the selection's rows (or columns) put in order by
    /// up to three keys, each the column (or row) of a cell in the selection and 1 ascending or 2 descending; with no
    /// key, its first column (or row) ascending (2c.02, 2c.03 in 1.00). Ascending puts numbers first in their order,
    /// then text ignoring case, FALSE, TRUE and errors, all equal; descending the reverse; blanks go last either way.
    /// Lines whose keys are all equal keep their order (2a.01). The cells move whole (CellEditing.Reorder); whole rows
    /// or columns sort as far as the sheet's grid reaches, and whole columns put in order take their widths with them
    /// (`Edge Commands`). A protected document gives #VALUE!; a selection of several ranges is not carried out.
    /// </summary>
    private Operand Sort(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        // A protected document gives #VALUE! (2c.02 in 1.00).
        if (active?.Document.State.IsProtected == true)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (active is null)
        {
            return Operand.Missing;
        }

        // A selection of several ranges gives #VALUE! (2c.02 in 1.00; `Edge Arguments`).
        if (Runner.Selection.Count != 1)
        {
            return Operand.Of(ExcelError.Value);
        }

        var range = Runner.Selection[0];
        bool rows = true;
        if (arguments.Length > 0 && arguments[0].IsGiven())
        {
            // A code out of range gives #VALUE! (2c.02 in 1.00; `Command Arguments`).
            if (!TryCode(e, arguments[0], 1, 2, out int by))
            {
                return Operand.Of(ExcelError.Value);
            }

            rows = by == 1;
        }

        // The keys: a cell's column when sorting rows, its row when sorting columns, inside the range. Each key is read
        // as a reference, then its order checked, before any key is checked against the selection, so a later key that
        // names no cells gives #REF! even after an earlier one outside it (`Macro Sweep` 30), and an order out of range
        // #VALUE! before a later key that names none (`Macro Fuzz`: SORT(1,!D1,100,"x")).
        var keys = new List<SortKey> { new(rows ? range.FirstColumn : range.FirstRow, false) };
        var cells = new CellArea?[3];
        for (int i = 1; i < 7; i += 2)
        {
            var key = i < arguments.Length ? arguments[i] : Operand.Missing;
            var keyOrder = i + 1 < arguments.Length ? arguments[i + 1] : Operand.Missing;
            if (!key.IsGiven())
            {
                if (keyOrder.IsGiven() && !TryCode(e, keyOrder, 1, 2, out _))
                {
                    return Operand.Of(ExcelError.Value);
                }

                continue;
            }

            // A key is read as SELECT reads its cells (2c.02 in 1.00): text as an R1C1 reference from the active cell or a
            // name, and one naming no cells gives #REF!, as does one on another document (`Other Documents`).
            var areas = new List<CellArea>();
            if (!TryReferenceAreas(key, active, areas) || !IsOn(e, areas[0], active))
            {
                return Operand.Of(ExcelError.Reference);
            }

            cells[i / 2] = areas[0];
            if (keyOrder.IsGiven() && !TryCode(e, keyOrder, 1, 2, out _))
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        for (int i = 1; i < 7; i += 2)
        {
            var key = i < arguments.Length ? arguments[i] : Operand.Missing;
            var orderArgument = i + 1 < arguments.Length ? arguments[i + 1] : Operand.Missing;
            int slot = i / 2;
            bool descending = false;
            if (orderArgument.IsGiven())
            {
                if (!TryCode(e, orderArgument, 1, 2, out int code))
                {
                    return Operand.Of(ExcelError.Value);
                }

                descending = code == 2;
            }

            if (!key.IsGiven())
            {
                if (slot == 0)
                {
                    keys[0] = keys[0] with { Descending = descending };
                }

                continue;
            }

            // A key outside the selection gives #VALUE! (2c.03 in 1.00).
            var cell = cells[slot]!.Value;
            int line = rows ? cell.FirstColumn : cell.FirstRow;
            if (rows ? line < range.FirstColumn || line > range.LastColumn : line < range.FirstRow || line > range.LastRow)
            {
                return Operand.Of(ExcelError.Value);
            }

            var sortKey = new SortKey(line, descending);
            if (slot == 0)
            {
                keys[0] = sortKey;
            }
            else
            {
                keys.Add(sortKey);
            }
        }

        var document = active.Document;

        // Only the lines the sheet's grid reaches move; any beyond are blank and stay last.
        int first = rows ? range.FirstRow : range.FirstColumn;
        int last = Math.Min(rows ? range.LastRow : range.LastColumn, (rows ? document.Cells.RowCount : document.Cells.ColumnCount) - 1);
        if (last < first)
        {
            return Operand.Of(true);
        }

        var order = new int[last - first + 1];
        for (int i = 0; i < order.Length; i++)
        {
            order[i] = i;
        }

        Array.Sort(order, (x, y) =>
        {
            foreach (var key in keys)
            {
                var (a, b) = rows
                    ? (document.Cells.Find(first + x, key.Line), document.Cells.Find(first + y, key.Line))
                    : (document.Cells.Find(key.Line, first + x), document.Cells.Find(key.Line, first + y));
                int compared = CompareSortKeys(a, b, out bool blank);
                if (compared != 0)
                {
                    return blank || !key.Descending ? compared : -compared;
                }
            }

            return x.CompareTo(y);
        });

        var moved = rows
            ? new ExcelRange(first, range.FirstColumn, last, Math.Min(range.LastColumn, Math.Max(range.FirstColumn, document.Cells.ColumnCount - 1)))
            : new ExcelRange(range.FirstRow, first, Math.Min(range.LastRow, Math.Max(range.FirstRow, document.Cells.RowCount - 1)), last);
        if (!rows && range.FirstRow == 0 && range.LastRow == ExcelCellGrid.MaxRows - 1)
        {
            var state = document.State;
            var widths = new ushort[order.Length];
            for (int i = 0; i < order.Length; i++)
            {
                widths[i] = state.GetColumnWidth(first + order[i]);
            }

            for (int i = 0; i < order.Length; i++)
            {
                state.SetColumnWidth(first + i, widths[i]);
            }
        }

        var movedArrays = new List<ExcelRange>();
        var outcome = CellEditing.Reorder(document, moved, rows, order, movedArrays);
        foreach (var array in movedArrays)
        {
            Runner.Kept(document, array);
        }

        return Done(active, outcome);
    }

    // Two key cells in ascending order (2a.01): negative when the first goes first. Blank when a blank decided it,
    // which goes last in either order.
    private static int CompareSortKeys(ExcelCell? a, ExcelCell? b, out bool blank)
    {
        int rankA = SortRank(a), rankB = SortRank(b);
        blank = rankA != rankB && (rankA == BlankRank || rankB == BlankRank);
        if (rankA != rankB)
        {
            return rankA.CompareTo(rankB);
        }

        switch (rankA)
        {
            case NumberRank:
                return CompareSortNumbers(SortNumber(a!), SortNumber(b!));
            case TextRank:
            {
                var (kindA, valueA) = SortValue(a!);
                var (kindB, valueB) = SortValue(b!);
                if (kindA != kindB)
                {
                    return kindA.CompareTo(kindB);
                }

                return kindA switch
                {
                    RankedKind.Text => Math.Sign(ExcelText.Compare(valueA.Text!, valueB.Text!)),
                    RankedKind.Logical => valueA.Boolean.CompareTo(valueB.Boolean),
                    _ => 0,
                };
            }

            default:
                return 0;
        }
    }

    private static int SortRank(ExcelCell? cell) => cell?.Type switch
    {
        null or ExcelCellType.Empty => BlankRank,
        ExcelCellType.Integer or ExcelCellType.Number or ExcelCellType.NumericFormula => NumberRank,
        _ => TextRank,
    };

    private static double SortNumber(ExcelCell cell) => cell.Type switch
    {
        ExcelCellType.Integer => cell.IntegerValue,
        ExcelCellType.Number => cell.NumberValue,
        _ => cell.Formula!.Result.Number,
    };

    private static (RankedKind Kind, ExcelValue Value) SortValue(ExcelCell cell)
    {
        var value = cell.Formula is { } formula ? formula.Result : cell.Value;
        return (value.Kind switch
        {
            ExcelValueKind.Boolean => RankedKind.Logical,
            ExcelValueKind.Error => RankedKind.Error,
            _ => RankedKind.Text,
        }, value);
    }

    // Excel compares two numbers by their doubles' bits as whole numbers, the other way round when both are negative,
    // so −0 comes before 0 (2a.01's helper).
    private static int CompareSortNumbers(double a, double b)
    {
        long x = BitConverter.DoubleToInt64Bits(a), y = BitConverter.DoubleToInt64Bits(b);
        return (x & y) < 0 ? y.CompareTo(x) : x.CompareTo(y);
    }

    // The names the database commands work on: what SET.DATABASE and SET.CRITERIA define, as areas of the document.
    private bool TryDatabase(ExcelCalculator active, out CellArea database, out CellArea criteria)
    {
        database = criteria = default;
        if (!TryNamedArea(active, DatabaseName, out database) || !TryNamedArea(active, CriteriaName, out criteria))
        {
            return false;
        }

        return database.Rows >= 2 && criteria.Rows >= 2;
    }

    // Whether the active document lacks the Database or Criteria name, or has one that names no cells, which the database
    // commands refuse with #VALUE! (4c.13 in 1.00; `Command Arguments`: DATA.FIND(99) and EXTRACT(99) on a sheet with
    // neither; `Macro Fuzz`: EXTRACT after EDIT.DELETE deleted the database's cells).
    private static bool NoDatabase(ExcelCalculator active)
        => !TryNamedArea(active, DatabaseName, out _) || !TryNamedArea(active, CriteriaName, out _);

    private static bool TryNamedArea(ExcelCalculator active, string nameText, out CellArea area)
    {
        area = default;
        var document = active.Document;
        if (FindName(document, nameText) is not { Definition.IsEmpty: false } name
            || !ExcelRange.TryParse(name.GetDefinitionText(document).TrimStart('=').Replace("$", "", StringComparison.Ordinal), out var range))
        {
            return false;
        }

        area = new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn) { Source = active };
        return true;
    }

    /// <summary>
    /// DATA.FIND(TRUE) finds the first record matching the criteria below the active cell's row and selects it across
    /// the database, the active cell keeping its column; from outside the database it finds the first match, the active
    /// cell in the database's first column. With none it gives FALSE and leaves the selection. DATA.FIND(FALSE) leaves
    /// find mode with the record still selected. (`Database Commands`: from D1 row 3, from E6, itself a match, row 8;
    /// `Edge Commands`: from A1, H5 and E12, D3.)
    /// </summary>
    private Operand DataFind(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (findArgument, _) = arguments;
        if (active is null)
        {
            return Operand.Missing;
        }

        if (Logical(e, findArgument) is false)
        {
            Runner.FindMode = false;
            return Operand.Of(true);
        }

        if (NoDatabase(active))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryFindRecord(e, active, forward: true, out bool found))
        {
            return Operand.Missing;
        }

        Runner.FindMode |= found;
        return Operand.Of(found);
    }

    // DATA.FIND.NEXT() and DATA.FIND.PREV(): the next or previous matching record selected, TRUE; FALSE, staying, when
    // there is none. Out of find mode NEXT finds as DATA.FIND does (`Database Commands`, `Edge Commands`).
    private Operand DataFindNext(FormulaEvaluator e, ExcelCalculator? active, bool forward)
    {
        // A sheet without a database gives #VALUE!, as DATA.FIND does (`Macro Sweep`).
        if (active is not null && NoDatabase(active))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (active is null || !TryFindRecord(e, active, forward, out bool found))
        {
            return Operand.Missing;
        }

        return Operand.Of(found);
    }

    // Selects the first matching record after (or before) the active cell's row, or from outside the database the first
    // match (the last going back, `Open Commands`); false when the database or criteria will not do.
    private bool TryFindRecord(FormulaEvaluator e, ExcelCalculator active, bool forward, out bool found)
    {
        found = false;
        if (!TryDatabase(active, out var database, out var criteria) || WorksheetFunctions.MatchingRecords(e, database, criteria) is not { } matches)
        {
            return false;
        }

        var cell = Runner.ActiveCell;
        bool inside = cell.Row >= database.FirstRow && cell.Row <= database.LastRow && cell.Column >= database.FirstColumn && cell.Column <= database.LastColumn;
        int from = inside ? cell.Row : forward ? database.FirstRow : database.LastRow + 1, column = inside ? cell.Column : database.FirstColumn;
        int step = forward ? 1 : -1;
        for (int row = from + step; row > database.FirstRow && row <= database.LastRow; row += step)
        {
            if (matches[row - database.FirstRow - 1])
            {
                Runner.SetSelection(new ExcelRange(row, database.FirstColumn, row, database.LastColumn));
                Runner.ActiveCell = new ExcelCellAddress(row, column);
                found = true;
                break;
            }
        }

        return true;
    }

    /// <summary>
    /// EXTRACT(unique): empties the cells below the names the selected row holds, then copies those fields from each
    /// matching record in turn into the rows below, constants as they are stored and a formula's result as typed, and
    /// selects the names with what was copied (`Database Commands`: J1:K1 to J1:K5). With unique, a record whose fields
    /// are all equal to one already copied is left out (`Edge Commands`).
    /// </summary>
    private Operand Extract(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (uniqueArgument, _) = arguments;
        bool unique = Logical(e, uniqueArgument) ?? false;
        if (active is not null && (active.Document.State.IsProtected || NoDatabase(active)))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (active is null || !TryDatabase(active, out var database, out var criteria))
        {
            return Operand.Missing;
        }

        // Several ranges, names on more than one row, or a name that is no field of the database give #VALUE!, before
        // the records are matched (`Edge Arguments`: M19:M20, N19 holding zz, and M19 with N19; `Macro Fuzz`: D1:E2
        // selected as database and criteria).
        var document = active.Document;
        if (Runner.Selection is not [var names] || names.FirstRow != names.LastRow)
        {
            return Operand.Of(ExcelError.Value);
        }

        var fields = new int[names.LastColumn - names.FirstColumn + 1];
        for (int i = 0; i < fields.Length; i++)
        {
            fields[i] = WorksheetFunctions.DatabaseField(e, database, active.GetCellValue(names.FirstRow, names.FirstColumn + i));
            if (fields[i] < 0)
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        if (WorksheetFunctions.MatchingRecords(e, database, criteria) is not { } matches)
        {
            return Operand.Missing;
        }

        var records = new List<int>();
        for (int r = 0; r < matches.Length; r++)
        {
            int row = database.FirstRow + 1 + r;
            if (matches[r] && !(unique && records.Exists(kept => SameFields(active, database, fields, kept, row))))
            {
                records.Add(row);
            }
        }

        // An array formula or table reaching into the cells emptied is emptied whole, a table's row of formulas and
        // column of values staying outside them (`Array Editing` R13, R14, W28–W31, W39, W40).
        var emptied = new ExcelRange(names.FirstRow + 1, names.FirstColumn, ExcelCellGrid.MaxRows - 1, names.LastColumn);
        foreach (var block in SharedFormulas.Blocks(document))
        {
            var range = block.Range;
            if (range.FirstRow <= emptied.LastRow && range.LastRow >= emptied.FirstRow && range.FirstColumn <= emptied.LastColumn && range.LastColumn >= emptied.FirstColumn)
            {
                for (int row = range.FirstRow; row <= range.LastRow; row++)
                {
                    for (int column = range.FirstColumn; column <= range.LastColumn; column++)
                    {
                        document.Cells.Find(row, column)?.Clear();
                    }
                }
            }
        }

        for (int c = 0; c < fields.Length; c++)
        {
            for (int row = names.FirstRow + 1; row < document.Cells.RowCount; row++)
            {
                document.Cells.Find(row, names.FirstColumn + c)?.Clear();
            }
        }

        for (int i = 0; i < records.Count; i++)
        {
            for (int c = 0; c < fields.Length; c++)
            {
                if (document.Cells.Find(records[i], database.FirstColumn + fields[c]) is not { HasValue: true } source)
                {
                    continue;
                }

                var target = document.Cells[names.FirstRow + 1 + i, names.FirstColumn + c];
                if (source.Formula is { } formula)
                {
                    target.SetValue(formula.Result);
                }
                else
                {
                    var formats = new ExcelCell();
                    formats.CopyFrom(target);
                    target.CopyFrom(source);
                    target.CopyFormatsFrom(formats);
                }
            }
        }

        Runner.SetSelection(new ExcelRange(names.FirstRow, names.FirstColumn, names.FirstRow + records.Count, names.LastColumn));
        Runner.ActiveCell = new ExcelCellAddress(names.FirstRow, names.FirstColumn);
        Recalculate(active);
        return Operand.Of(true);
    }

    // Whether two records hold equal values in the fields EXTRACT copies (text compared ignoring case).
    private static bool SameFields(ExcelCalculator active, CellArea database, int[] fields, int a, int b)
    {
        foreach (int field in fields)
        {
            var x = active.GetCellValue(a, database.FirstColumn + field);
            var y = active.GetCellValue(b, database.FirstColumn + field);
            bool same = x.Kind == y.Kind && (x.Kind == ExcelValueKind.Text ? ExcelText.Equal(x.Text!, y.Text!) : x.Equals(y));
            if (!same)
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// DATA.DELETE(): deletes the matching records, the database's cells below each moving up as EDIT.DELETE moves
    /// them, so the name Database shrinks (`Database Commands`: D1:F8 to D1:F4 for four records).
    /// </summary>
    private Operand DataDelete(FormulaEvaluator e, ExcelCalculator? active)
    {
        // A protected document, or one without a database, gives #VALUE! (4c.14 in 1.00).
        if (active?.Document.State.IsProtected == true || active is not null && NoDatabase(active))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (active is null
            || !TryDatabase(active, out var database, out var criteria) || WorksheetFunctions.MatchingRecords(e, database, criteria) is not { } matches)
        {
            return Operand.Missing;
        }

        for (int r = matches.Length - 1; r >= 0; r--)
        {
            if (matches[r] && CellEditing.Shift(active.Document, rows: true, database.FirstRow + 1 + r, -1, database.FirstColumn, database.LastColumn) != EditOutcome.Done)
            {
                return Operand.Missing;
            }
        }

        Recalculate(active);
        return Operand.Of(true);
    }
}
