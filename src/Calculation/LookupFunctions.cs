namespace MacExcelReader;

// The reference and lookup functions: ROW, COLUMN, ROWS, COLUMNS, TYPE, INDEX, LOOKUP, HLOOKUP, VLOOKUP and MATCH.
internal static partial class WorksheetFunctions
{
    private static Operand RowOrColumn(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, bool row)
    {
        var (reference, _) = arguments;
        if (!reference.IsGiven())
        {
            return Operand.Of((row ? e.Cell.Row : e.Cell.Column) + 1);
        }

        if (reference.Kind != OperandKind.Reference)
        {
            return Operand.Of(ExcelError.Value);
        }

        // A reference of several areas is #REF! (`Calc Sweep`: ROW((D1,E1))).
        if (reference.AreaCount > 1)
        {
            return Operand.Of(ExcelError.Reference);
        }

        // An array of the rows (or columns) of a longer reference; one value takes its first (docs/Calculation.md).
        var area = reference.GetArea(0);
        int count = row ? area.Rows : area.Columns;
        if (count == 1)
        {
            return Operand.Of((row ? area.FirstRow : area.FirstColumn) + 1);
        }

        var result = row ? new ExcelValue[count, 1] : new ExcelValue[1, count];
        for (int i = 0; i < count; i++)
        {
            result[row ? i : 0, row ? 0 : i] = (row ? area.FirstRow : area.FirstColumn) + i + 1;
        }

        return Operand.Of(result);
    }

    // ROWS and COLUMNS: of a reference to several areas #REF! (`Typed Formats`: ROWS((F1:F2,G3))).
    private static Operand Dimension(in Operand operand, bool rows) => operand.Kind switch
    {
        OperandKind.Reference when operand.AreaCount > 1 => Operand.Of(ExcelError.Reference),
        OperandKind.Reference => Operand.Of(rows ? operand.GetArea(0).Rows : operand.GetArea(0).Columns),
        OperandKind.Array => Operand.Of(operand.Array!.GetLength(rows ? 0 : 1)),
        _ when operand.IsError => operand,

        // A single value has no rows or columns: ROWS(1+1) is #VALUE! (`Lookup Values`).
        _ => Operand.Of(ExcelError.Value),
    };

    private static Operand Type(FormulaEvaluator e, in Operand operand)
    {
        var value = e.ToValue(operand);
        var type = operand.Kind == OperandKind.Array ? ExcelValueTypes.Array : value.Kind switch
        {
            ExcelValueKind.Text => ExcelValueTypes.Text,
            ExcelValueKind.Boolean => ExcelValueTypes.Logical,
            ExcelValueKind.Error => ExcelValueTypes.Error,
            _ => ExcelValueTypes.Number,
        };
        return Operand.Of((int)type);
    }

    // A grid of values: a reference's first area, an array, or a single value. A memory area stored with no areas
    // (spec §15.2) is a reference to no cells, a grid of none.
    private readonly struct Grid(FormulaEvaluator e, Operand operand)
    {
        public int Rows => operand.Kind switch
        {
            OperandKind.Reference => operand.AreaCount == 0 ? 0 : operand.GetArea(0).Rows,
            OperandKind.Array => operand.Array!.GetLength(0),
            _ => 1,
        };

        public int Columns => operand.Kind switch
        {
            OperandKind.Reference => operand.AreaCount == 0 ? 0 : operand.GetArea(0).Columns,
            OperandKind.Array => operand.Array!.GetLength(1),
            _ => 1,
        };

        public ExcelValue this[int row, int column] => operand.Kind switch
        {
            OperandKind.Reference => e.CellValue(operand.GetArea(0), operand.GetArea(0).FirstRow + row, operand.GetArea(0).FirstColumn + column),
            OperandKind.Array => operand.Array![row, column],
            _ => e.ToValue(operand),
        };

        public bool IsReference => operand.Kind == OperandKind.Reference;

        // FindSorted over the cells of a single area, from what the area's document keeps.
        public bool TryFindSorted(bool down, int count, ExcelValue value, out int found)
        {
            found = -1;
            if (operand.Kind != OperandKind.Reference || operand.AreaCount != 1)
            {
                return false;
            }

            var area = operand.GetArea(0);
            return e.CalculatorOf(area).TryFindSorted(area.FirstRow, area.FirstColumn, count, down, value, out found);
        }

        public Operand Cell(int row, int column) => IsReference
            ? Operand.Of(CellArea.Of(operand.GetArea(0).FirstRow + row, operand.GetArea(0).FirstColumn + column) with { Source = operand.GetArea(0).Source })
            : Operand.Of(this[row, column]);
    }

    // INDEX: the cell or element at a row and column, counting from 1; outside its array #REF! (docs/Calculation.md).
    private static Operand Index(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (array, rowArgument, columnArgument) = arguments;
        if (array.IsError)
        {
            // An error in place of the array is the result (INDEX(MINVERSE(singular),2,3) is #NUM!, Excel 1.5).
            return array;
        }

        // A single value where the array goes is #VALUE!: the argument takes only a reference or an array (`Formula
        // Gaps`: INDEX(GET.WINDOW(13),2) of a frozen window's single value, Excel 1.5).
        if (array.Kind != OperandKind.Reference && !array.IsArrayLike)
        {
            return Operand.Of(ExcelError.Value);
        }

        double row = 0, column = 0, areaNumber = 1;
        if (rowArgument.IsGiven() && !TryNumber(e, rowArgument, out row, out var error))
        {
            return error;
        }

        if (columnArgument.IsGiven() && !TryNumber(e, columnArgument, out column, out error))
        {
            return error;
        }

        // The fourth argument picks an area of a reference of several, (D1:E2,F1:F3), counting from 1 (`Calc Sweep`).
        if (arguments.Length > 3 && !TryNumber(e, arguments[3], out areaNumber, out error))
        {
            return error;
        }

        // A negative row, column or area is #VALUE!, and so is an area below 1; one past the end is #REF!.
        if (row < 0 || column < 0 || areaNumber < 1)
        {
            return Operand.Of(ExcelError.Value);
        }

        int areas = array.Kind == OperandKind.Reference ? array.AreaCount : 1;
        if (areaNumber > areas)
        {
            return Operand.Of(ExcelError.Reference);
        }

        if (areas > 1)
        {
            array = Operand.Of(array.GetArea((int)areaNumber - 1));
        }

        // Each is taken as a word (CommandSession.ToWord), and a reference's cell worked out in 16 bits as VLOOKUP's
        // (TryPlaceInArea), so INDEX(D1:E3,2,32767) reads B2 (`Calc Sweep`).
        var grid = new Grid(e, array);
        int r = CommandSession.ToWord(row), c = CommandSession.ToWord(column);
        bool rowAsColumn = grid.Rows == 1 && arguments.Length == 2;
        if (rowAsColumn)
        {
            (r, c) = (1, r);
        }

        if (r > 0 && c > 0 && array.Kind == OperandKind.Reference)
        {
            var cellArea = array.GetArea(0);
            if (!TryPlaceInArea(cellArea, r - 1, c - 1, out int cellRow, out int cellColumn))
            {
                return Operand.Of(ExcelError.Reference);
            }

            return IsOnSheet(cellRow, cellColumn)
                ? Operand.Of(CellArea.Of(cellRow, cellColumn) with { Source = cellArea.Source })
                : Operand.Of(ExcelValue.Empty);
        }

        if (r > grid.Rows || c > grid.Columns)
        {
            return Operand.Of(ExcelError.Reference);
        }

        // A one-row array's single number, taken as its column, gives that element as an array of one: COLUMNS(INDEX({1,2},1))
        // is 1 and N(INDEX({1,2},2)) #VALUE!, where INDEX({1,2},1,1) is the value (`Index Row Choose`, Excel 1.00 and 1.5).
        if (r > 0 && c > 0)
        {
            return rowAsColumn ? Operand.Of(new[,] { { grid[0, c - 1] } }) : grid.Cell(r - 1, c - 1);
        }

        // A row or column of 0 is every row or column: INDEX(D1:E4,0,2) is E1:E4 and INDEX({1,2;3,4},0,2) {2;4}, in every
        // release (`Index Zero`).
        int firstRow = r == 0 ? 0 : r - 1, rows = r == 0 ? grid.Rows : 1;
        int firstColumn = c == 0 ? 0 : c - 1, columns = c == 0 ? grid.Columns : 1;
        if (array.Kind == OperandKind.Reference)
        {
            var area = array.GetArea(0);
            return Operand.Of(new CellArea(area.FirstRow + firstRow, area.FirstRow + firstRow + rows - 1,
                area.FirstColumn + firstColumn, area.FirstColumn + firstColumn + columns - 1) { Source = area.Source });
        }

        var part = new ExcelValue[rows, columns];
        for (int i = 0; i < rows; i++)
        {
            for (int j = 0; j < columns; j++)
            {
                part[i, j] = grid[firstRow + i, firstColumn + j];
            }
        }

        return Operand.Of(part);
    }

    // The position of the last value not greater than the one looked up in a sorted vector, as LOOKUP, VLOOKUP and
    // HLOOKUP and MATCH's type 1 find it; -1 if every value is greater. Only values of the looked-up value's type take
    // part: empty cells and the other types are passed over, so LOOKUP("c",{"a",1,"b"}) is "b" and LOOKUP(TRUE,{1,2,3})
    // #N/A (`Calc Types`).
    private static int FindSorted(Grid grid, bool down, ExcelValue value)
    {
        int count = down ? grid.Rows : grid.Columns;
        if (grid.TryFindSorted(down, count, value, out int sorted))
        {
            return sorted;
        }

        int found = -1;
        for (int i = 0; i < count; i++)
        {
            var candidate = down ? grid[i, 0] : grid[0, i];
            if (candidate.Kind != value.Kind)
            {
                continue;
            }

            if (FormulaEvaluator.CompareValues(candidate, value) > 0)
            {
                break;
            }

            found = i;
        }

        return found;
    }

    // The value looked up: an empty cell is 0 (`COMMISSION TEMPLATE` looks up an empty code and finds 0's rate).
    // The value a lookup looks for: an empty cell is 0, and so is the negative zero of a -0 constant, which then finds +0
    // but not -0: MATCH(-0,{0,1},0) is 1 and MATCH(0,{-0,0},0) 2 (`Fuzz Questions 3`).
    private static ExcelValue LookupValue(FormulaEvaluator e, in Operand operand)
        => e.ToValue(operand) is { IsEmpty: false } value ? value.Kind == ExcelValueKind.Number && value.Number == 0 ? 0 : value : 0;

    private static bool IsTwoDimensional(Grid grid) => grid.Rows > 1 && grid.Columns > 1;

    // A single value where a lookup takes an array (spec §15.3's types): its error, or where the type takes no number
    // (LOOKUP's vectors) #VALUE!; where it takes one (MATCH's array, VLOOKUP's and HLOOKUP's table) text that is not a
    // number is #VALUE!, and anything else is searched in vain, #N/A (`Calc Sweep`).
    private static bool TrySingleValueArray(FormulaEvaluator e, in Operand operand, bool takesNumber, out Operand result)
    {
        if (operand.Kind is OperandKind.Reference or OperandKind.Array)
        {
            result = default;
            return false;
        }

        var value = e.ToValue(operand);
        result = value.Kind == ExcelValueKind.Error ? Operand.Of(value)
            : !takesNumber || !e.TryNumber(value, out _, out _) ? Operand.Of(ExcelError.Value)
            : Operand.Of(ExcelError.NotAvailable);
        return true;
    }

    // A row or column number as VLOOKUP and HLOOKUP read it (`45.05` in 1.00), through a number check (`15.0c`): a
    // number, or one cell holding a number, a logical value or nothing; text in the cell, a range or an array is #REF!.
    // It is then a word as commands take one (CommandSession.ToWord, `13.0f`) less 1, in 16 bits, so -32768 and below
    // wrap round to 32767.
    private static bool TryTablePlace(FormulaEvaluator e, in Operand operand, out int place, out Operand error)
    {
        place = 0;
        ExcelValue value;

        // Excel 1.00 to 1.04 refuse an array; Excel 1.5 takes its first element, so VLOOKUP(3,K2:L5,{2,1}) is the
        // second column (`Calc Sweep`, `Lookup Array Index`).
        bool arrayElement = operand.Kind == OperandKind.Array && e.Version >= ExcelVersion.Excel150;
        if (operand.Kind == OperandKind.Array && !arrayElement
            || operand.Kind == OperandKind.Reference && (operand.AreaCount != 1 || !operand.GetArea(0).IsCell))
        {
            error = Operand.Of(ExcelError.Reference);
            return false;
        }

        value = e.ToValue(operand);
        if (value.Kind == ExcelValueKind.Text && (operand.Kind == OperandKind.Reference || arrayElement))
        {
            error = Operand.Of(ExcelError.Reference);
            return false;
        }

        if (!e.TryNumber(value, out double number, out var code))
        {
            error = Operand.Of(code);
            return false;
        }

        place = (short)(CommandSession.ToWord(number) - 1);
        error = default;
        return true;
    }

    // The cell a place in an area stands for, worked out as Excel does in 16 bits: the area's first row or column plus
    // the place, a signed word, compared with its last. A place far enough past the end wraps negative and passes; the
    // cell is then none, and reads as empty (`Calc Sweep`: VLOOKUP(3,K2:L5,32767) and INDEX(D1:E3,2,32767) are 0).
    private static bool TryPlaceInArea(in CellArea area, int row, int column, out int cellRow, out int cellColumn)
    {
        short r = (short)(area.FirstRow + row), c = (short)(area.FirstColumn + column);
        cellRow = r;
        cellColumn = c;
        return r <= area.LastRow && c <= area.LastColumn;
    }

    private static bool IsOnSheet(int row, int column) => row is >= 0 and < ExcelCellGrid.MaxRows && column is >= 0 and < ExcelCellGrid.MaxColumns;

    // A cell found by TryPlaceInArea: its value, or nothing where the place wrapped off the sheet.
    private static ExcelValue PlaceValue(FormulaEvaluator e, in CellArea area, int row, int column)
        => IsOnSheet(row, column) ? e.CellValue(area, row, column) : ExcelValue.Empty;

    // LOOKUP (docs/Calculation.md, "Lookups"): with two arguments, the first row of an array wider than tall (else its
    // first column) searched and the same place in the last row (or column) given back; with three, the place found in
    // the lookup vector taken in the result vector.
    private static Operand Lookup(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (lookupValue, lookupVector, resultVector) = arguments;
        var value = LookupValue(e, lookupValue);
        if (value.Kind == ExcelValueKind.Error)
        {
            return Operand.Of(value);
        }

        if (TrySingleValueArray(e, lookupVector, takesNumber: false, out var single)
            || arguments.Length > 2 && TrySingleValueArray(e, resultVector, takesNumber: false, out single))
        {
            return single;
        }

        // A result vector of several areas is #N/A (`Calc Sweep`: LOOKUP(2,E1:E3,(D1,E1))).
        if (arguments.Length > 2 && resultVector.Kind == OperandKind.Reference && resultVector.AreaCount > 1)
        {
            return Operand.Of(ExcelError.NotAvailable);
        }

        var vector = new Grid(e, lookupVector);
        if (arguments.Length == 2)
        {
            bool down = vector.Rows >= vector.Columns;
            int i = FindSorted(vector, down, value);
            return i < 0 ? Operand.Of(ExcelError.NotAvailable) : Operand.Of(down ? vector[i, vector.Columns - 1] : vector[vector.Rows - 1, i]);
        }

        // The lookup vector is searched down its first column when it is at least as tall as it is wide, a single value
        // or element included, and otherwise along its first row (`Lookup Values`).
        bool vertical = vector.Rows >= vector.Columns;
        int found = FindSorted(vector, vertical, value);
        var result = new Grid(e, resultVector);
        if (found < 0 || IsTwoDimensional(result))
        {
            return Operand.Of(ExcelError.NotAvailable);
        }

        if (result.IsReference)
        {
            // The cell so far along the result's own row, or its column, even past its end: LOOKUP(3,E1:E3,D1:D2) is
            // D3 and LOOKUP(2,{1,2,3},D1) E1.
            int row = result.Rows == 1 ? 0 : found, column = result.Rows == 1 ? found : 0;
            var area = resultVector.GetArea(0);
            return area.FirstRow + row < ExcelCellGrid.MaxRows && area.FirstColumn + column < ExcelCellGrid.MaxColumns
                ? Operand.Of(result[row, column])
                : Operand.Of(ExcelError.Reference);
        }

        // An array is read along the lookup vector's direction. Across an array of one column, the first place gives its
        // second element (LOOKUP(1,{1,2},{5;6;7}) is 6) and every later place reads past its end (`Lookup Values`). After a lookup vector that is a reference, down
        // an array of one row (LOOKUP(1,{1},{5}), LOOKUP(2,{1;2;3},{10,20,30})) or past its end, Excel reads what is left
        // over in memory, and this gives #VALUE! there.
        if (vector.IsReference || (vertical && result.Rows == 1))
        {
            return Operand.Of(ExcelError.Value);
        }

        int r = vertical ? found : result.Rows > 1 ? found * result.Rows + 1 : 0, c = vertical || result.Rows > 1 ? 0 : found;
        return r < result.Rows && c < result.Columns ? Operand.Of(result[r, c]) : Operand.Of(ExcelError.Value);
    }

    // VLOOKUP and HLOOKUP: the search comes first, so a value not found is #N/A whatever the index; then an index
    // below 1 is #VALUE! and one past the table #REF!, a reference's included (`Calc Types`).
    private static Operand TableLookup(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, bool vertical)
    {
        var (lookupValue, tableArgument, indexArgument) = arguments;
        var value = LookupValue(e, lookupValue);
        if (value.Kind == ExcelValueKind.Error)
        {
            return Operand.Of(value);
        }

        // A table that is a single value is an error as itself and text #VALUE!; a number or logical value is #N/A, but
        // only once a plain value given as the index has been converted, as the function table's type says, so
        // VLOOKUP(3,3,#DIV/0!) is #DIV/0!, VLOOKUP(3,3,"a") #VALUE! and HLOOKUP(2,#N/A,#DIV/0!) #N/A (`Fuzz Questions`,
        // `Match After Dollar`).
        bool singleTable = TrySingleValueArray(e, tableArgument, takesNumber: true, out var single);
        if (singleTable && (single.Value.Error != ExcelError.NotAvailable || e.ToValue(tableArgument).Kind == ExcelValueKind.Error))
        {
            return single;
        }

        if (indexArgument.Kind == OperandKind.Value && !TryNumber(e, indexArgument, out _, out var error))
        {
            return error;
        }

        if (singleTable)
        {
            return single;
        }

        var table = new Grid(e, tableArgument);
        int found = FindSorted(table, vertical, value);
        if (found < 0)
        {
            return Operand.Of(ExcelError.NotAvailable);
        }

        if (!TryTablePlace(e, indexArgument, out int place, out error))
        {
            return error;
        }

        if (place < 0)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!table.IsReference)
        {
            return place >= (vertical ? table.Columns : table.Rows) ? Operand.Of(ExcelError.Reference)
                : Operand.Of(vertical ? table[found, place] : table[place, found]);
        }

        var area = tableArgument.GetArea(0);
        return TryPlaceInArea(area, vertical ? found : place, vertical ? place : found, out int row, out int column)
            ? Operand.Of(PlaceValue(e, area, row, column))
            : Operand.Of(ExcelError.Reference);
    }

    // MATCH: type above 0 the last value not greater, 0 the first equal (ignoring case), below 0 the last not smaller,
    // among the values of the looked-up value's type; a table of more than one row and column is #N/A. Excel 1.00's type
    // 0 gives one more than the place of the last value of that type before the one found, not that one's own place, so
    // MATCH("x",{1,2,"x"},0) is 1; Excel 1.01 and later give 3 (`Calc Types`).
    private const ExcelVersion ExactMatchPlaceFixed = ExcelVersion.Excel101;

    private static Operand Match(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (lookupValue, lookupArray, matchType) = arguments;
        var value = LookupValue(e, lookupValue);
        if (value.Kind == ExcelValueKind.Error)
        {
            return Operand.Of(value);
        }

        // An error given as the array comes before the type: MATCH(2,#N/A,#DIV/0!) is #N/A (`Match After Dollar`).
        if (lookupArray.IsError)
        {
            return lookupArray;
        }

        double type = 1;
        if (matchType.IsGiven() && !TryNumber(e, matchType, out type, out var error))
        {
            // A reference or an array that gives no number fails the check MATCH reads its type through (`45.00`, `15.0c`
            // in 1.00), which reports #REF! and carries on with a type from what is left in memory; every one in the sweep
            // matched as type 1 (`Calc Sweep`).
            if (matchType.Kind == OperandKind.Value)
            {
                return error;
            }

            type = 1;
        }

        // MATCH takes the type's sign with the interpreter's sign test (45.00 in 1.00), so the negative zero of a -0
        // constant acts as -1: MATCH(2,E1:E3,-0) over 1, 2, 3 is #N/A (`Match Negative Zero`).
        int sign = ExcelArithmetic.Sign(type);
        if (TrySingleValueArray(e, lookupArray, takesNumber: true, out var single))
        {
            return single;
        }

        var grid = new Grid(e, lookupArray);
        if (IsTwoDimensional(grid))
        {
            return Operand.Of(ExcelError.NotAvailable);
        }

        bool down = grid.Columns == 1;
        int count = down ? grid.Rows : grid.Columns;
        int found = -1;
        for (int i = 0; i < count; i++)
        {
            var candidate = down ? grid[i, 0] : grid[0, i];
            if (candidate.Kind != value.Kind)
            {
                continue;
            }

            if (sign == 0)
            {
                // Text goes through the criteria's matcher, whole, so ? and * are wildcards (`Match Wildcards`). Empty
                // text matches empty text, and any other text as Excel usually leaves memory (docs/ExcelBugs.md).
                bool equal = value.Kind == ExcelValueKind.Text
                    ? value.Text!.Length == 0 || WildcardMatch(candidate.Text!, value.Text!, prefix: false)
                    : FormulaEvaluator.CompareValues(candidate, value) == 0;
                if (equal)
                {
                    found = e.Version >= ExactMatchPlaceFixed ? i : found + 1;
                    return Operand.Of(found + 1);
                }

                found = i;
                continue;
            }

            int order = FormulaEvaluator.CompareValues(candidate, value);
            if (sign > 0 ? order <= 0 : order >= 0)
            {
                found = i;
            }
            else
            {
                break;
            }
        }

        return found < 0 || sign == 0 ? Operand.Of(ExcelError.NotAvailable) : Operand.Of(found + 1);
    }
}
