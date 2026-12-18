namespace MacExcelReader;

// A rectangle of cells, inclusive.
internal readonly record struct CellArea(int FirstRow, int LastRow, int FirstColumn, int LastColumn)
{
    /// <summary>The calculator of the document the area is in when it is another document (an external reference).</summary>
    public ExcelCalculator? Source { get; init; }

    public int Rows => LastRow - FirstRow + 1;

    public int Columns => LastColumn - FirstColumn + 1;

    public bool IsCell => FirstRow == LastRow && FirstColumn == LastColumn;

    public static CellArea Of(int row, int column) => new(row, row, column, column);
}

internal enum OperandKind : byte
{
    Value,
    Reference,
    Array,
    Missing,
}

// What a token leaves on the evaluation stack: a value, a reference to one or more areas, an array, or a missing
// argument. It is copied on and off the stack all the time, so it is kept small, with one object field: a value's
// text, a reference's source document or its areas when it has more than one, or an array. A value's number (TRUE as 1,
// an error as its code) shares its bits with a reference's rows.
internal readonly struct Operand
{
    private readonly object? _object;
    private readonly long _rows;
    private readonly long _columns;
    private readonly OperandKind _kind;
    private readonly ExcelValueKind _valueKind;
    private readonly bool _arrayClass;

    private Operand(OperandKind kind, object? value, long rows = 0, long columns = 0, ExcelValueKind valueKind = default, bool arrayClass = false)
    {
        _kind = kind;
        _object = value;
        _rows = rows;
        _columns = columns;
        _valueKind = valueKind;
        _arrayClass = arrayClass;
    }

    /// <summary>
    /// Whether a reference came from an array-class token (spec §15.2): operators then work on all its cells, as on an
    /// array, where a value-class reference gives them one cell.
    /// </summary>
    public bool IsArrayClass => _arrayClass;

    public Operand AsArrayClass() => new(_kind, _object, _rows, _columns, _valueKind, arrayClass: true);

    // Whether operators work on this element by element: an array, or an array-class reference.
    public bool IsArrayLike => _kind == OperandKind.Array || (_arrayClass && _kind == OperandKind.Reference);

    public OperandKind Kind => _kind;

    public ExcelValue Value => _kind == OperandKind.Value
        ? ExcelValue.FromParts(_valueKind, BitConverter.Int64BitsToDouble(_rows), _object as string)
        : default;

    public ExcelValue[,]? Array => _kind == OperandKind.Array ? (ExcelValue[,])_object! : null;

    public int AreaCount => _kind != OperandKind.Reference ? 0 : _object is CellArea[] more ? more.Length : 1;

    public CellArea GetArea(int index) => _object is CellArea[] more
        ? more[index]
        : new CellArea((int)_rows, (int)(_rows >> 32), (int)_columns, (int)(_columns >> 32)) { Source = _object as ExcelCalculator };

    public static Operand Missing => new(OperandKind.Missing, null);

    public static Operand Of(ExcelValue value)
        => new(OperandKind.Value, value.TextOrNull, BitConverter.DoubleToInt64Bits(value.NumberBits), valueKind: value.Kind);

    // The code may be one Excel does not define, read from a damaged formula: it is kept as it came, like a cell's.
    public static Operand Of(ExcelError error) => Of(ExcelValue.FromErrorCode((byte)error));

    public static Operand Of(double number) => Of(ExcelValue.FromNumber(number));

    public static Operand Of(bool value) => Of(ExcelValue.FromBoolean(value));

    public static Operand Of(string text) => Of(ExcelValue.FromText(text));

    public static Operand Of(CellArea area)
        => new(OperandKind.Reference, area.Source, (uint)area.FirstRow | ((long)area.LastRow << 32), (uint)area.FirstColumn | ((long)area.LastColumn << 32));

    public static Operand Of(CellArea[] areas) => areas.Length == 1 ? Of(areas[0]) : new(OperandKind.Reference, areas);

    public static Operand Of(ExcelValue[,] array) => new(OperandKind.Array, array);

    public bool IsError => _kind == OperandKind.Value && _valueKind == ExcelValueKind.Error;
}
