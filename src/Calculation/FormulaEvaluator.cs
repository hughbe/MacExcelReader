using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader;

// A rectangle of cells, inclusive.
// A record a database function's computed criterion is worked out for: how many rows it is below the first record, and
// the database's columns.
internal readonly record struct RecordContext(int Shift, int FirstColumn, int LastColumn)
{
    public static RecordContext None => new(0, 0, -1);
}

// An argument of a function macro call: the operand, its value as the caller saw it, and whether it was left out.
internal readonly record struct MacroArgument(Operand Raw, ExcelValue Value, bool Missing);

// A function macro being run: its arguments, the next one ARGUMENT takes, the result's type, and where RETURN or GOTO
// leave it.
internal sealed class MacroRun(MacroArgument[] arguments)
{
    public MacroArgument[] Arguments { get; } = arguments;

    public int Next { get; set; }

    public ExcelValueTypes ResultType { get; set; } = FormulaEvaluator.AnyValue;

    // What RETURN gave (a reference keeps its cells on the macro sheet), or HALT.
    public Operand? Returned { get; set; }

    public bool Halted { get; set; }

    // The cell whose formula called the macro (CALLER).
    public CellArea Caller { get; init; }

    // For a command macro, the documents, selection and active cell it works on.
    public CommandSession? Session { get; init; }

    public ExcelCellAddress? Jump { get; set; }

    // The FOR and WHILE loops under way, innermost last.
    public List<MacroLoop> Loops { get; } = [];

    // ERROR's setting, which the function macros the run calls share.
    public MacroErrorHandling ErrorHandling { get; set; } = null!;
}

// ERROR's setting for a macro run (docs/Calculation.md, "Error checking"): whether a failed command brings up Excel's
// alert, as it does when the run starts, and the macro ERROR(TRUE, ref) sends a failure to instead.
internal sealed class MacroErrorHandling(MacroRun owner)
{
    public MacroRun Owner { get; } = owner;

    public bool Checking { get; set; } = true;

    public ExcelCellAddress? Macro { get; set; }
}

// A loop under way: the FOR or WHILE cell, and for FOR its counter's name, last value and step, and whether its start and
// step are whole numbers (so the counter is kept as an integer).
internal sealed record MacroLoop(ExcelCellAddress Start, string? Counter, double End, double Step, bool Whole);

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

    public static Operand Of(ExcelError error) => Of(ExcelValue.FromError(error));

    public static Operand Of(double number) => Of(ExcelValue.FromNumber(number));

    public static Operand Of(bool value) => Of(ExcelValue.FromBoolean(value));

    public static Operand Of(string text) => Of(ExcelValue.FromText(text));

    public static Operand Of(CellArea area)
        => new(OperandKind.Reference, area.Source, (uint)area.FirstRow | ((long)area.LastRow << 32), (uint)area.FirstColumn | ((long)area.LastColumn << 32));

    public static Operand Of(CellArea[] areas) => areas.Length == 1 ? Of(areas[0]) : new(OperandKind.Reference, areas);

    public static Operand Of(ExcelValue[,] array) => new(OperandKind.Array, array);

    public bool IsError => _kind == OperandKind.Value && _valueKind == ExcelValueKind.Error;
}

/// <summary>
/// Runs a formula's tokens on a stack, as Excel's recalculation does (spec §15): constants and references push
/// operands, operators and functions replace theirs with a result. An evaluator is reused from formula to formula.
/// </summary>
internal sealed class FormulaEvaluator
{
    private const int MaxNameDepth = 32;

    private readonly ExcelCalculator _calculator;
    private Operand[] _stack = new Operand[32];
    private int _count;
    private ExcelArithmetic _arithmetic;
    private bool _unsupported;
    private int _nameDepth;
    private RecordContext _record = RecordContext.None;

    // Inside an external reference, the calculator of the document it names, and its entry in the external-document
    // table; null for the formula's own document.
    private ExcelCalculator? _source;
    private ExcelExternalDocument? _externalEntry;

    // The calculator whose document names and references are read in.
    private ExcelCalculator Current => _source ?? _calculator;

    /// <summary>The calculator of the document the formula is worked out in.</summary>
    public ExcelCalculator Calculator => Current;

    /// <summary>The command macro under way, if one is: its runner's windows name the active document.</summary>
    public CommandSession? Session => _calculator.CurrentRun?.Session;

    // An array formula is worked out cell by cell, each cell showing its own element of the result.
    private bool _arrayFormula;
    private int _elementRow, _elementColumn;

    public FormulaEvaluator(ExcelCalculator calculator) => _calculator = calculator;

    // The cell the formula is in.
    public ExcelCellAddress Cell { get; private set; }

    public ExcelDocument Document => _calculator.Document;

    public ExcelVersion Version => _calculator.Version;

    public ref ExcelArithmetic Arithmetic => ref _arithmetic;

    // Marks the formula as one the calculator cannot work out, so it keeps its saved result.
    public void Unsupported() => _unsupported = true;

    public bool TryEvaluate(ExcelFormula formula, ExcelCellAddress cell, out ExcelValue value) => TryEvaluate(formula, cell, RecordContext.None, out value);

    /// <summary>
    /// Works out a formula with each reference into a database's columns whose row is relative moved down to a record:
    /// a computed criterion of a database function, written for the first record and worked out for each (<c>4c.1b</c>
    /// in 1.00).
    /// </summary>
    public bool TryEvaluate(ExcelFormula formula, ExcelCellAddress cell, RecordContext record, out ExcelValue value)
    {
        value = default;
        _record = record;
        _arrayFormula = false;
        ReadOnlySpan<byte> expression = formula.Expression, fixupBytes = formula.Fixups;
        if (formula.IsTable)
        {
            return false;
        }

        if (formula.IsArrayFormula)
        {
            // The shared expression in the range's top-left cell, worked out for this cell's place in the range.
            var anchor = formula.IsSharedAnchor ? formula : formula.SharedAnchor is { } at ? Document.Cells.Find(at)?.Formula : null;
            if (anchor is null || anchor.SharedRange is not { } range || anchor.SharedExpression.IsEmpty)
            {
                return false;
            }

            _arrayFormula = true;
            _elementRow = cell.Row - range.FirstRow;
            _elementColumn = cell.Column - range.FirstColumn;
            expression = anchor.SharedExpression;
            fixupBytes = anchor.SharedFixups;
        }

        Cell = cell;
        _count = 0;
        _arithmetic = default;
        _unsupported = false;
        _nameDepth = 0;
        _source = null;
        var fixups = new FormulaDecompiler.FixupSource(fixupBytes);
        Run(expression, ref fixups, definition: false);
        if (_unsupported || _count != 1)
        {
            return false;
        }

        var result = _arrayFormula ? Element(_stack[0], _elementRow, _elementColumn) : ToValue(_stack[0]);
        value = _arithmetic.Failed ? ExcelValue.FromError(_arithmetic.Error) : result.IsEmpty ? 0 : result;
        return true;
    }

    private void Run(ReadOnlySpan<byte> expression, ref FormulaDecompiler.FixupSource fixups, bool definition)
    {
        // Memory-error tokens (0x27) stand for an error in place of the subexpression that follows them, whose length in
        // bytes is their last operand byte (spec §15.2).
        Span<int> errorEnds = stackalloc int[4];
        Span<byte> errors = stackalloc byte[4];
        int pendingErrors = 0;
        bool external = false;
        ExcelCalculator? outerSource = _source;

        // IF and CHOOSE being worked out: 0 every branch, 1 the first (condition true), 2 the second (false), 3 done.
        Span<byte> branchModes = stackalloc byte[32];
        Span<int> branchBases = stackalloc int[32];
        int branches = 0;
        int skipTo = 0;
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            if (_unsupported)
            {
                return;
            }

            // A branch IF does not take, or the subexpression of a memory area Excel takes from its stored areas: its
            // fix-ups are passed over, or an array constant after it would read a skipped one's.
            if (token.Offset < skipTo)
            {
                fixups.Pass(expression, token);
                continue;
            }

            int p = token.Offset + 1;
            switch (token.Code)
            {
                case >= 0x03 and <= 0x0E:
                    Binary(token.Code);
                    break;
                case 0x0F or 0x10 or 0x11:
                    ReferenceOperator(token.Code);
                    break;
                case 0x12 or 0x15:
                    break;
                case 0x13:
                    Negate();
                    break;
                case 0x14:
                    Percent();
                    break;
                case 0x16:
                    Push(Operand.Missing);
                    break;
                case 0x17:
                    Push(Operand.Of(ExcelValue.FromText(MacRoman.GetSharedString(expression.Slice(p + 1, expression[p])))));
                    break;
                case 0x19:
                {
                    // SUM with one argument is an attribute (spec §15.2).
                    byte flags = expression[p];
                    if ((flags & 0x10) != 0)
                    {
                        // Excel 1.5's takes only numbers given directly: SUM(TRUE) and SUM("3") are #VALUE!, where
                        // SUM(TRUE,1) is 2 and earlier releases give 1 and 3 (`Sum One`).
                        ref var argument = ref _stack[_count - 1];
                        if (Version >= ExcelVersion.Excel150 && !argument.IsArrayLike && argument.Kind != OperandKind.Reference
                            && ToValue(argument).Kind is ExcelValueKind.Boolean or ExcelValueKind.Text)
                        {
                            argument = Operand.Of(ExcelError.Value);
                        }
                        else
                        {
                            CallClass = TokenClass.Value;
                            Call(FunctionNumber.Sum, 1);
                        }
                    }

                    // IF works out only the branch its condition takes, as Excel's jumps do (spec §15.2): the other
                    // stands in as a missing argument. An array of conditions takes every branch, as does CHOOSE.
                    if ((flags & 0x06) != 0)
                    {
                        if (branches == branchModes.Length)
                        {
                            Unsupported();
                            break;
                        }

                        byte mode = 0;
                        if ((flags & 0x02) != 0 && _count > 0 && !_stack[_count - 1].IsArrayLike
                            && TryBoolean(ToValue(_stack[_count - 1]), out bool condition, out _))
                        {
                            mode = condition ? (byte)1 : (byte)2;
                            if (!condition)
                            {
                                Push(Operand.Missing);
                                skipTo = Math.Max(skipTo, token.Offset + token.Length + expression[p + 1]);
                            }
                        }

                        branchBases[branches] = _count - (mode == 2 ? 2 : 1);
                        branchModes[branches++] = mode;
                    }
                    else if ((flags & 0x08) != 0 && branches > 0 && branchModes[branches - 1] == 1)
                    {
                        // The taken first branch ends: the rest, up to the IF token, are skipped.
                        branchModes[branches - 1] = 3;
                        skipTo = Math.Max(skipTo, token.Offset + token.Length + expression[p + 1] + 1 - 3);
                    }

                    break;
                }
                case 0x1A:
                {
                    // An external reference: the operand up to 1B is in another document (spec §15.4), worked out by
                    // that document's calculator, or keeps the saved result when the document is not to be had.
                    ushort index = fixups.NextWord(expression, token);
                    outerSource = _source;
                    var entries = Current.Document.ExternalDocuments;
                    _externalEntry = index >= 1 && index <= entries.Count ? entries[index - 1] : null;
                    _source = Current.ResolveExternal(index);
                    external = true;
                    if (_source is null)
                    {
                        Unsupported();
                    }

                    break;
                }

                case 0x1B:
                    external = false;
                    _source = outerSource;
                    break;
                case 0x1C:
                    Push(Operand.Of((ExcelError)expression[p]));
                    break;
                case 0x1D:
                    Push(Operand.Of(ExcelValue.FromBoolean(expression[p] != 0)));
                    break;
                case 0x1E:
                    Push(Operand.Of(ExcelValue.FromNumber(BinaryPrimitives.ReadUInt16BigEndian(expression.Slice(p)))));
                    break;
                case 0x1F:
                    Push(Operand.Of(ExcelValue.FromNumber(BinaryPrimitives.ReadDoubleBigEndian(expression.Slice(p)))));
                    break;
                case 0x20:
                    if (fixups.TryNextArray(out var block))
                    {
                        Push(Operand.Of(ReadArray(block)));
                        ApplyClass(token.RawCode);
                    }
                    else
                    {
                        Unsupported();
                    }

                    break;
                case 0x21 or 0x39:
                {
                    int number = expression[p] + (token.Code == 0x39 ? 256 : 0);
                    CallClass = (TokenClass)(token.RawCode >> 5 & 3);
                    Call((FunctionNumber)number, ExcelFunctions.Get(number)?.MinArguments ?? 0);
                    ApplyClass(token.RawCode);
                    break;
                }

                case 0x22 or 0x3A:
                {
                    var number = (FunctionNumber)(expression[p + 1] + (token.Code == 0x3A ? 256 : 0));
                    int count = expression[p] & 0x7F;
                    if (number is FunctionNumber.If or FunctionNumber.Choose && branches > 0)
                    {
                        // The branches an IF skipped stand in as missing arguments, which it never reads.
                        int start = branchBases[--branches];
                        while (branchModes[branches] != 0 && _count < start + count)
                        {
                            Push(Operand.Missing);
                        }
                    }

                    CallClass = (TokenClass)(token.RawCode >> 5 & 3);
                    Call(number, count);
                    ApplyClass(token.RawCode);
                    break;
                }
                case 0x23 or 0x30:
                {
                    ushort index = fixups.NextWord(expression, token);
                    if (external)
                    {
                        PushExternalName(index);
                    }
                    else
                    {
                        PushName(index);
                    }

                    ApplyClass(token.RawCode);
                    break;
                }

                case 0x24 or 0x31 or 0x37 or 0x2C:
                {
                    var (row, column) = Position(BinaryPrimitives.ReadUInt16BigEndian(expression.Slice(p)), expression[p + 2], token.Code == 0x2C);
                    Push(Operand.Of(CellArea.Of(row, column)));
                    ApplyClass(token.RawCode);
                    break;
                }

                case 0x25 or 0x32 or 0x2D:
                {
                    bool offsets = token.Code == 0x2D;
                    var (firstRow, firstColumn) = Position(BinaryPrimitives.ReadUInt16BigEndian(expression.Slice(p)), expression[p + 4], offsets);
                    var (lastRow, lastColumn) = Position(BinaryPrimitives.ReadUInt16BigEndian(expression.Slice(p + 2)), expression[p + 5], offsets);
                    Push(Operand.Of(new CellArea(Math.Min(firstRow, lastRow), Math.Max(firstRow, lastRow), Math.Min(firstColumn, lastColumn), Math.Max(firstColumn, lastColumn))));
                    ApplyClass(token.RawCode);
                    break;
                }

                case 0x2A or 0x2B:
                    Push(Operand.Of(ExcelError.Reference));
                    break;
                case 0x26 or 0x33:
                    // Excel takes a memory area from the areas stored in the fix-ups, not from the subexpression that
                    // follows, so an empty list (`Recalculated`) is a reference to no cells, #VALUE! as a value (spec
                    // §15.2). A name definition holds none; there the subexpression is worked out.
                    if (!definition && fixups.TryReadMemoryAreas(out var stored))
                    {
                        Push(Operand.Of(ReadAreas(stored)));
                        ApplyClass(token.RawCode);
                        skipTo = token.Offset + token.Length + expression[p + 3];
                    }

                    break;
                case 0x27 or 0x34:
                    if (pendingErrors < errorEnds.Length)
                    {
                        errorEnds[pendingErrors] = token.Offset + token.Length + expression[p + 3];
                        errors[pendingErrors++] = expression[p + 1];
                    }
                    else
                    {
                        Unsupported();
                    }

                    break;
                case 0x01 or 0x02:
                    Unsupported();
                    break;
                default:
                    // 0x28, 0x29, 0x2E, 0x2F and their marked copies only wrap the subexpression that follows them.
                    break;
            }

            int end = token.Offset + token.Length;
            while (pendingErrors > 0 && errorEnds[pendingErrors - 1] == end)
            {
                pendingErrors--;
                _stack[_count - 1] = Operand.Of((ExcelError)errors[pendingErrors]);
            }
        }
    }

    // A reference's cell. In a cell formula the row word and column hold the position; in a name definition the
    // relative parts are offsets from the cell the name is used in, which wrap round the sheet (spec §11).
    private (int Row, int Column) Position(ushort rowWord, byte column, bool offsets)
    {
        if (_record.LastColumn >= 0 && RowWord.IsRowRelative(rowWord))
        {
            var (word, moved) = offsets ? RowWord.Move(rowWord, column, Cell.Row, Cell.Column) : (rowWord, column);
            if (moved >= _record.FirstColumn && moved <= _record.LastColumn)
            {
                return (RowWord.Row(word) + _record.Shift, moved);
            }
        }

        if (offsets)
        {
            (rowWord, column) = RowWord.Move(rowWord, column, Cell.Row, Cell.Column);
        }

        return (RowWord.Row(rowWord), column);
    }

    private void PushName(ushort index)
    {
        var names = Current.Document.Names;
        if (index == 0 || index > names.Count || _nameDepth >= MaxNameDepth)
        {
            Unsupported();
            return;
        }

        // A name ARGUMENT has bound while a function macro runs holds that value.
        if (Current.MacroNames.TryGetValue(names[index - 1].Name, out var bound))
        {
            Push(bound);
            return;
        }

        RunName(names[index - 1]);
    }

    // A name after an external document (Budget!Total): the index is into that document's list in this document
    // (spec §8), and the name is looked up and worked out in the other document.
    private void PushExternalName(ushort index)
    {
        var used = _externalEntry?.Names;
        if (_source is null || used is null || index == 0 || index > used.Count || _nameDepth >= MaxNameDepth)
        {
            Unsupported();
            return;
        }

        foreach (var name in _source.Document.Names)
        {
            if (ExcelText.Equal(name.Name, used[index - 1]))
            {
                RunName(name);
                return;
            }
        }

        Push(Operand.Of(ExcelError.Name));
    }

    private void RunName(ExcelDefinedName name)
    {
        var definition = name.Definition.Span;
        if (definition.IsEmpty)
        {
            Push(Operand.Of(ExcelError.Name));
            return;
        }

        int depth = _count;
        var fixups = new FormulaDecompiler.FixupSource([], name.ArrayConstantBlocks, inPlace: true);
        _nameDepth++;
        Run(definition, ref fixups, definition: true);
        _nameDepth--;
        if (_count != depth + 1)
        {
            Unsupported();
        }
    }

    private static CellArea[] ReadAreas(ReadOnlySpan<byte> stored)
    {
        var areas = new CellArea[stored.Length / 6];
        for (int i = 0; i < areas.Length; i++)
        {
            var entry = stored.Slice(i * 6, 6);
            int firstRow = RowWord.Row(BinaryPrimitives.ReadUInt16BigEndian(entry)), lastRow = RowWord.Row(BinaryPrimitives.ReadUInt16BigEndian(entry[2..]));
            areas[i] = new CellArea(Math.Min(firstRow, lastRow), Math.Max(firstRow, lastRow), Math.Min(entry[4], entry[5]), Math.Max(entry[4], entry[5]));
        }

        return areas;
    }

    private static ExcelValue[,] ReadArray(ReadOnlySpan<byte> block)
    {
        int columns = block[0] == 0 ? 256 : block[0];
        int rows = BinaryPrimitives.ReadUInt16BigEndian(block.Slice(1));
        var array = new ExcelValue[rows, columns];
        int p = 3;
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                var type = (ExcelValueTypes)block[p++];
                if (type == ExcelValueTypes.Text)
                {
                    array[r, c] = ExcelValue.FromText(MacRoman.GetSharedString(block.Slice(p + 1, block[p])));
                    p += 1 + block[p];
                    continue;
                }

                array[r, c] = type switch
                {
                    ExcelValueTypes.Number => ExcelValue.FromNumber(BinaryPrimitives.ReadDoubleBigEndian(block.Slice(p))),
                    ExcelValueTypes.Logical => ExcelValue.FromBoolean(block[p + 1] != 0),
                    ExcelValueTypes.Error => ExcelValue.FromError((ExcelError)block[p + 1]),
                    _ => ExcelValue.Empty,
                };
                p += 8;
            }
        }

        return array;
    }

    /// <summary>Whether the formula is an array formula, worked out for one cell of its range.</summary>
    public bool IsArrayFormula => _arrayFormula;

    /// <summary>The class of the function token being called: 1 reference, 2 value, 3 array (spec §15.2).</summary>
    public TokenClass CallClass { get; private set; } = TokenClass.Value;

    // How an operand token's class takes its value (spec §15.2). A value-class token gives one value: in an array formula
    // the cell's element of a reference or array, otherwise a reference stays for the formula's row or column to pick
    // from and an array gives its first element. An array-class reference keeps all its cells for the operators.
    private void ApplyClass(byte rawCode)
    {
        if (_count == 0)
        {
            return;
        }

        ref var top = ref _stack[_count - 1];
        switch (rawCode >> 5 & 3)
        {
            case 2 when _arrayFormula && top.Kind is OperandKind.Reference or OperandKind.Array:
                top = Operand.Of(Element(top, _elementRow, _elementColumn));
                break;
            case 2 when top.Kind == OperandKind.Array:
                top = Operand.Of(ToValue(top));
                break;
            case 3 when top.Kind == OperandKind.Reference:
                top = top.AsArrayClass();
                break;
        }
    }

    /// <summary>
    /// The element of a reference or array at a row and column: a dimension of one is repeated, and past the end of
    /// a longer one is #N/A (docs/Calculation.md).
    /// </summary>
    public ExcelValue Element(in Operand operand, int row, int column)
    {
        switch (operand.Kind)
        {
            case OperandKind.Value:
                return operand.Value;
            case OperandKind.Missing:
                return ExcelValue.Empty;
            case OperandKind.Reference when operand.AreaCount != 1:
                return ExcelValue.FromError(ExcelError.Value);
        }

        var (rows, columns) = Dimensions(operand);
        int r = rows == 1 ? 0 : row, c = columns == 1 ? 0 : column;
        if (r >= rows || c >= columns)
        {
            return ExcelValue.FromError(ExcelError.NotAvailable);
        }

        if (operand.Kind == OperandKind.Array)
        {
            return operand.Array![r, c];
        }

        var area = operand.GetArea(0);
        return CellValue(area, area.FirstRow + r, area.FirstColumn + c);
    }

    // The rows and columns of an array or a reference's first area; one by one for a value.
    public static (int Rows, int Columns) Dimensions(in Operand operand) => operand.Kind switch
    {
        OperandKind.Array => (operand.Array!.GetLength(0), operand.Array.GetLength(1)),
        OperandKind.Reference => (operand.GetArea(0).Rows, operand.GetArea(0).Columns),
        _ => (1, 1),
    };

    private void Push(in Operand operand)
    {
        if (_count == _stack.Length)
        {
            System.Array.Resize(ref _stack, _stack.Length * 2);
        }

        // A reference inside an external reference is to the other document's cells.
        _stack[_count++] = _source is not null && operand.Kind == OperandKind.Reference ? OnSource(operand, _source) : operand;
    }

    private static Operand OnSource(in Operand reference, ExcelCalculator source)
    {
        Operand moved;
        if (reference.AreaCount == 1)
        {
            moved = Operand.Of(reference.GetArea(0) with { Source = source });
        }
        else
        {
            var areas = new CellArea[reference.AreaCount];
            for (int i = 0; i < areas.Length; i++)
            {
                areas[i] = reference.GetArea(i) with { Source = source };
            }

            moved = Operand.Of(areas);
        }

        return reference.IsArrayClass ? moved.AsArrayClass() : moved;
    }

    private bool Require(int operands)
    {
        if (_count >= operands)
        {
            return true;
        }

        Unsupported();
        return false;
    }

    // Calls a function on the top operands, which it reads in place, and leaves its result in their stead.
    private void Call(FunctionNumber number, int argumentCount)
    {
        if (!Require(argumentCount))
        {
            return;
        }

        int start = _count - argumentCount;
        if (number == FunctionNumber.UserDefined)
        {
            CallFunctionMacro(start, argumentCount);
            return;
        }

        if (_calculator.CurrentRun is { } run && (IsMacroControl(number) || (run.Session is not null && CommandSession.Handles(number))))
        {
            _count = start + argumentCount;
            var control = MacroControl(run, number, new ReadOnlySpan<Operand>(_stack, start, argumentCount));
            if (control.IsError && CommandSession.IsCommand(number, Version) && !TryReportFailure(run, ref control))
            {
                control = Operand.Missing;
            }

            if (control.Kind != OperandKind.Missing)
            {
                _count = start;
                Push(control);
            }
            else
            {
                Unsupported();
            }

            return;
        }

        if (WorksheetFunctions.TryCall(this, number, new ReadOnlySpan<Operand>(_stack, start, argumentCount), out var result))
        {
            _count = start;
            Push(result);
        }
        else
        {
            Unsupported();
        }
    }

    // ---- Function macros ----------------------------------------------------------------------------------------

    /// <summary>
    /// A call to a function macro (function 255, spec §15.4): the first operand is the macro's name, a reference to the
    /// cell it starts at on a macro sheet, and the rest are its arguments. The macro sheet's calculator runs it.
    /// </summary>
    private void CallFunctionMacro(int start, int argumentCount)
    {
        var target = _stack[start];
        if (target.Kind != OperandKind.Reference || target.AreaCount != 1)
        {
            Unsupported();
            return;
        }

        var area = target.GetArea(0);
        var macro = area.Source ?? Current;
        if (macro.Document.Kind != ExcelDocumentKind.MacroSheet)
        {
            Unsupported();
            return;
        }

        // Each argument as the caller sees it: its value, taken in the caller's row or column, and the operand itself
        // with its cells tied to the caller's document.
        var arguments = new MacroArgument[argumentCount - 1];
        for (int i = 1; i < argumentCount; i++)
        {
            var operand = _stack[start + i];
            arguments[i - 1] = new MacroArgument(WithSource(operand, Current), ToValue(operand), operand.Kind == OperandKind.Missing);
        }

        var caller = new CellArea(Cell.Row, Cell.Row, Cell.Column, Cell.Column) { Source = Current };
        if (!macro.TryRunFunctionMacro(new ExcelCellAddress(area.FirstRow, area.FirstColumn), arguments, caller, _calculator.CurrentRun?.Session, _calculator.CurrentRun?.ErrorHandling, out var returned, out var resultType))
        {
            Unsupported();
            return;
        }

        // A reference RETURN gave: taken whole (an array- or reference-class call) under RESULT(8), it is the same
        // cells on the calling sheet; otherwise its value, the cell in the caller's row or column of the macro sheet's.
        _count = start;
        if (returned.Kind == OperandKind.Reference && CallClass != TokenClass.Value && resultType.HasFlag(ExcelValueTypes.Reference))
        {
            var areas = new CellArea[returned.AreaCount];
            for (int i = 0; i < areas.Length; i++)
            {
                areas[i] = returned.GetArea(i) with { Source = _source };
            }

            Push(Operand.Of(areas));
            return;
        }

        // A reference RESULT allows gives its value as it is; anything else is converted to RESULT's type.
        var value = ToValue(returned);
        Push(Operand.Of(returned.Kind == OperandKind.Reference && resultType.HasFlag(ExcelValueTypes.Reference) ? value : ConvertToType(value, resultType)));
    }

    private static Operand WithSource(in Operand operand, ExcelCalculator source)
    {
        if (operand.Kind != OperandKind.Reference)
        {
            return operand;
        }

        var areas = new CellArea[operand.AreaCount];
        for (int i = 0; i < areas.Length; i++)
        {
            var area = operand.GetArea(i);
            areas[i] = area with { Source = area.Source ?? source };
        }

        return Operand.Of(areas);
    }

    /// <summary>
    /// The functions that steer a function macro as it runs: ARGUMENT (83) binds a name to the next argument,
    /// converted to its type (7, a number, text or a logical value, unless given; a missing one is #N/A); RESULT (171)
    /// sets the type of the result; RETURN (55) ends the run with its value; GOTO (53) carries on from a cell.
    /// </summary>
    // The functions that steer a macro's run and read or set its state, rather than work out a value.
    private static bool IsMacroControl(FunctionNumber number)
        => number is FunctionNumber.Goto or FunctionNumber.Halt or FunctionNumber.Return or FunctionNumber.Argument or FunctionNumber.Error
            or FunctionNumber.Caller or FunctionNumber.Result or FunctionNumber.SetValue or FunctionNumber.SetName
            or FunctionNumber.Step or FunctionNumber.For or FunctionNumber.While or FunctionNumber.Next or FunctionNumber.Break
            or FunctionNumber.Wait;

    // A command that failed, giving #VALUE! or #REF! (docs/Calculation.md, "Error checking"): with error checking on, the
    // host answers Excel's alert, Continue leaving the cell the error and Halt ending the run; after ERROR(TRUE, ref) the
    // run goes on from that macro instead; after ERROR(FALSE) the run carries on. False when it is not carried out.
    private bool TryReportFailure(MacroRun run, ref Operand result)
    {
        var handling = run.ErrorHandling;
        var kind = result.Value.Error == ExcelError.Reference ? ExcelMacroErrorKind.IllegalReference : ExcelMacroErrorKind.Failed;
        result = Operand.Of(kind == ExcelMacroErrorKind.IllegalReference ? ExcelError.Reference : ExcelError.Value);
        if (handling.Checking)
        {
            if (run.Session?.Runner.MacroError is not { } answer)
            {
                return false;
            }

            if (!answer(new ExcelMacroError(Cell, kind)))
            {
                run.Halted = true;
                handling.Owner.Halted = true;
            }
        }
        else if (handling.Macro is { } macro)
        {
            // Excel goes back to the run's own loop for it, which the runner does only from the run itself.
            if (handling.Owner != run)
            {
                return false;
            }

            run.Jump = macro;
        }

        return true;
    }

    private Operand MacroControl(MacroRun run, FunctionNumber number, ReadOnlySpan<Operand> arguments)
    {
        switch (number)
        {
            case FunctionNumber.Error:
            {
                // ERROR(checking, ref): checking on or off; on with a macro on the macro sheet sends failures to it,
                // without the alert. Left out, checking stays as it was; the macro is dropped either way.
                var (checkingArgument, macroArgument) = arguments;
                var handling = run.ErrorHandling;
                if (checkingArgument.IsGiven())
                {
                    if (!TryBoolean(ToValue(checkingArgument), out bool checking, out _))
                    {
                        return Operand.Of(ExcelError.Value);
                    }

                    handling.Checking = checking;
                }

                handling.Macro = null;
                if (handling.Checking && macroArgument.IsGiven())
                {
                    if (macroArgument.Kind != OperandKind.Reference || (macroArgument.GetArea(0).Source ?? _calculator) != _calculator)
                    {
                        return Operand.Missing;
                    }

                    var area = macroArgument.GetArea(0);
                    handling.Checking = false;
                    handling.Macro = new ExcelCellAddress(area.FirstRow, area.FirstColumn);
                }

                return Operand.Of(true);
            }

            case FunctionNumber.Argument:
            {
                var (nameArgument, typeArgument) = arguments;
                if (!nameArgument.IsGiven() || !TryText(ToValue(nameArgument), out string name, out _))
                {
                    return Operand.Missing;
                }

                var type = AnyValue;
                if (typeArgument.IsGiven())
                {
                    if (!TryNumber(ToValue(typeArgument), out double typeNumber, out _))
                    {
                        return Operand.Missing;
                    }

                    type = (ExcelValueTypes)(int)typeNumber;
                }

                var argument = run.Next < run.Arguments.Length ? run.Arguments[run.Next] : new MacroArgument(Operand.Missing, default, Missing: true);
                run.Next++;
                if (type.HasFlag(ExcelValueTypes.Reference))
                {
                    // A reference: one on the macro sheet is bound as it is. Excel leaves the name as it was for one
                    // from the calling sheet (#N/A in the Function Macros sample); the calculator does the same.
                    if (argument.Raw.Kind == OperandKind.Reference && argument.Raw.AreaCount == 1
                        && (argument.Raw.GetArea(0).Source ?? _calculator) == _calculator)
                    {
                        _calculator.MacroNames[name] = argument.Raw;
                    }
                    else if (type == ExcelValueTypes.Reference)
                    {
                        return Operand.Of(true);
                    }
                    else
                    {
                        _calculator.MacroNames[name] = Operand.Of(ConvertMacroValue(argument, type));
                    }
                }
                else
                {
                    _calculator.MacroNames[name] = Operand.Of(ConvertMacroValue(argument, type));
                }

                return Operand.Of(true);
            }

            case FunctionNumber.Result:
                if (arguments is [var resultArgument, ..] && resultArgument.IsGiven() && TryNumber(ToValue(resultArgument), out double resultType, out _))
                {
                    run.ResultType = (ExcelValueTypes)(int)resultType;
                }

                return Operand.Of(true);
            case FunctionNumber.Return:
                run.Returned = arguments is [var returned, ..] && returned.IsGiven() ? WithSource(returned, _calculator) : Operand.Of(true);
                return Operand.Of(true);
            case FunctionNumber.Halt:
                // HALT ends the run; the call is #N/A.
                run.Halted = true;
                return Operand.Of(true);
            case FunctionNumber.Caller:
                return Operand.Of(run.Caller);
            case FunctionNumber.Step or FunctionNumber.Wait:
                // STEP shows Excel's single-step dialog and WAIT pauses until a time; neither changes anything.
                return Operand.Of(true);
            case FunctionNumber.SetName:
                return SetName(run, arguments);
            case FunctionNumber.For:
                return For(run, arguments);
            case FunctionNumber.While:
                return While(run, arguments);
            case FunctionNumber.Next:
                return Next(run);
            case FunctionNumber.Break:
            {
                // BREAK leaves the innermost loop: the run carries on after its NEXT. With none it is an error.
                if (run.Loops.Count == 0)
                {
                    return Operand.Of(ExcelError.Value);
                }

                var loop = run.Loops[^1];
                run.Loops.RemoveAt(run.Loops.Count - 1);
                SkipLoop(run, loop.Start);
                return Operand.Of(true);
            }
            case var command when !IsMacroControl(command):
                return run.Session!.Command(this, number, arguments);
            case FunctionNumber.SetValue:
            {
                // SET.VALUE(cells, values): the macro sheet's cells take the values, each the matching element.
                var (cells, values) = arguments;
                if (!values.IsGiven())
                {
                    return Operand.Missing;
                }

                // A reference to another document gives #VALUE!, and so does `!N5`, the active document's, even while
                // the macro sheet is the active document (`Macro Errors 3`, `Macro Errors 4`).
                if (cells.Kind != OperandKind.Reference || cells.GetArea(0).Source is not null)
                {
                    return Operand.Of(ExcelError.Value);
                }

                for (int i = 0; i < cells.AreaCount; i++)
                {
                    var area = cells.GetArea(i);
                    for (int r = 0; r < area.Rows; r++)
                    {
                        for (int c = 0; c < area.Columns; c++)
                        {
                            var value = values.IsArrayLike ? Element(values, r, c) : ToValue(values);
                            _calculator.SetMacroValue(area.FirstRow + r, area.FirstColumn + c, value);
                        }
                    }
                }

                return Operand.Of(true);
            }

            default:
                // GOTO(cell).
                if (arguments is not [var target, ..] || target.Kind != OperandKind.Reference || target.AreaCount != 1
                    || (target.GetArea(0).Source ?? _calculator) != _calculator)
                {
                    return Operand.Missing;
                }

                run.Jump = new ExcelCellAddress(target.GetArea(0).FirstRow, target.GetArea(0).FirstColumn);
                return Operand.Of(true);
        }
    }

    /// <summary>
    /// FOR(counter, start, end, step): the counter (a name, as ARGUMENT binds one) starts at start; the cells down to
    /// the matching NEXT run while it has not passed end, NEXT adding step (1 if left out) each time. A loop that starts
    /// past its end is skipped.
    /// </summary>
    private Operand For(MacroRun run, ReadOnlySpan<Operand> arguments)
    {
        var (counterArgument, startArgument, endArgument, stepArgument) = arguments;
        if (arguments.Length < 3 || !TryText(ToValue(counterArgument), out string counter, out _))
        {
            return Operand.Missing;
        }

        double step = 1;
        if (!TryNumber(ToValue(startArgument), out double start, out var code) || !TryNumber(ToValue(endArgument), out double end, out code)
            || (stepArgument.IsGiven() && !TryNumber(ToValue(stepArgument), out step, out code)))
        {
            return Operand.Of(code);
        }

        bool whole = start == Math.Floor(start) && step == Math.Floor(step);
        if (ReadsAsReference(counter))
        {
            // Excel refuses a name that reads as a reference (r, r2): no loop starts, and the run goes on to the next
            // cell, so the body runs once and its NEXT is an error too (`Macro Loops`, `Macro Open Items`).
            return Operand.Of(ExcelError.Value);
        }

        if (!SetCounter(counter, start, whole))
        {
            return Operand.Missing;
        }

        if (step >= 0 ? start > end : start < end)
        {
            SkipLoop(run, Cell);
        }
        else
        {
            run.Loops.Add(new MacroLoop(Cell, counter, end, step, whole));
        }

        return Operand.Of(true);
    }

    /// <summary>WHILE(test): the cells down to the matching NEXT run while the test is TRUE; NEXT works it out again.</summary>
    private Operand While(MacroRun run, ReadOnlySpan<Operand> arguments)
    {
        if (arguments is not [var testArgument])
        {
            return Operand.Of(ExcelError.Value);
        }

        if (arguments.Length == 0)
        {
            return Operand.Missing;
        }

        if (!TryBoolean(ToValue(testArgument), out bool test, out var code))
        {
            return Operand.Of(code);
        }

        if (test)
        {
            run.Loops.Add(new MacroLoop(Cell, null, 0, 0, Whole: true));
        }
        else
        {
            SkipLoop(run, Cell);
        }

        return Operand.Of(true);
    }

    /// <summary>
    /// NEXT(): the end of the innermost loop. A WHILE is worked out again; a FOR's counter, read from its name (which
    /// SET.NAME may have changed), takes its step, and the loop runs again unless that passes the end.
    /// </summary>
    private Operand Next(MacroRun run)
    {
        if (run.Loops.Count == 0)
        {
            // A NEXT with no loop is an error, and the run goes on.
            return Operand.Of(ExcelError.Value);
        }

        var loop = run.Loops[^1];
        if (loop.Counter is not { } counter)
        {
            run.Loops.RemoveAt(run.Loops.Count - 1);
            run.Jump = loop.Start;
            return Operand.Of(true);
        }

        // A counter that is no longer a number, or a fraction where start and step were whole (SET.NAME of 1.5 in a loop
        // from 1, `Macro Open Items`), ends the loop.
        if (!TryNumber(NameValue(counter), out double value, out _) || (loop.Whole && value != Math.Floor(value)))
        {
            run.Loops.RemoveAt(run.Loops.Count - 1);
            return Operand.Of(true);
        }

        value += loop.Step;
        if (!SetCounter(counter, value, loop.Whole))
        {
            return Operand.Missing;
        }

        if (loop.Step >= 0 ? value <= loop.End : value >= loop.End)
        {
            run.Jump = new ExcelCellAddress(loop.Start.Row + 1, loop.Start.Column);
        }
        else
        {
            run.Loops.RemoveAt(run.Loops.Count - 1);
        }

        return Operand.Of(true);
    }

    // Whether a name reads as a reference, which Excel 1.5 refuses as a name to set (15.08 there): a cell in A1 style
    // (R2) or rows, columns or a cell in R1C1 style (R, R2, C3, R1C1, R[-1]C).
    internal static bool ReadsAsReference(string name)
    {
        var span = name.AsSpan();
        int letters = 0;
        while (letters < span.Length && char.IsAsciiLetter(span[letters]))
        {
            letters++;
        }

        if (letters is 1 or 2 && letters < span.Length && Digits(span[letters..]) is > 0 and <= 16384
            && (letters == 1 || char.ToUpperInvariant(span[0]) < 'I' || (char.ToUpperInvariant(span[0]) == 'I' && char.ToUpperInvariant(span[1]) <= 'V')))
        {
            return true;
        }

        int i = 0;
        bool any = Part(span, 'R', ref i);
        any |= Part(span, 'C', ref i);
        return any && i == span.Length;

        static int Digits(ReadOnlySpan<char> s)
        {
            foreach (char c in s)
            {
                if (!char.IsAsciiDigit(c))
                {
                    return -1;
                }
            }

            return s.Length <= 5 ? int.Parse(s, System.Globalization.CultureInfo.InvariantCulture) : int.MaxValue;
        }

        static bool Part(ReadOnlySpan<char> s, char letter, ref int i)
        {
            if (i >= s.Length || char.ToUpperInvariant(s[i]) != letter)
            {
                return false;
            }

            i++;
            if (i < s.Length && s[i] == '[')
            {
                int close = s[i..].IndexOf(']');
                if (close < 0)
                {
                    return false;
                }

                i += close + 1;
            }
            else
            {
                while (i < s.Length && char.IsAsciiDigit(s[i]))
                {
                    i++;
                }
            }

            return true;
        }
    }

    // FOR's counter is a name on the macro sheet holding its value: an integer while start and step are whole numbers,
    // else a double even when whole (`n` is 3 as 1F 4008… in Macro Loops), as Excel 1.5 saves it.
    private bool SetCounter(string counter, double value, bool whole)
    {
        var document = _calculator.Document;
        _calculator.MacroNames.Remove(counter);
        var name = document.FindName(counter);
        if (name is null)
        {
            name = new ExcelDefinedName(counter);
            document.Names.Add(name);
        }

        return CommandSession.DefineAsValue(name, value, document, fraction: !whole);
    }

    // A name's value as a formula on the macro sheet sees it: a number constant read straight from its definition.
    private ExcelValue NameValue(string name)
    {
        if (!_calculator.MacroNames.ContainsKey(name) && _calculator.Document.FindName(name) is { } defined)
        {
            var tokens = defined.Definition.Span;
            if (tokens.Length == 3 && tokens[0] == 0x1E)
            {
                return BinaryPrimitives.ReadUInt16BigEndian(tokens[1..]);
            }

            if (tokens.Length == 9 && tokens[0] == 0x1F)
            {
                return BinaryPrimitives.ReadDoubleBigEndian(tokens[1..]);
            }
        }

        try
        {
            return _calculator.TryEvaluate(ExcelFormula.Parse("=" + name, _calculator.Document), Cell, out var value) ? value : ExcelValue.FromError(ExcelError.Name);
        }
        catch (ExcelFormulaSyntaxException)
        {
            return ExcelValue.FromError(ExcelError.Name);
        }
    }

    // Carries the run on after the NEXT that matches a FOR or WHILE: the first below it, in its column, that closes no
    // loop opened in between; past the sheet's end when there is none.
    private void SkipLoop(MacroRun run, ExcelCellAddress start)
    {
        var cells = _calculator.Document.Cells;
        int depth = 0;
        for (int row = start.Row + 1; row < cells.RowCount; row++)
        {
            if (cells.Find(row, start.Column)?.Formula is not { } formula)
            {
                continue;
            }

            if (Calls(formula.Expression, FunctionNumber.For) || Calls(formula.Expression, FunctionNumber.While))
            {
                depth++;
            }
            else if (Calls(formula.Expression, FunctionNumber.Next) && depth-- == 0)
            {
                run.Jump = new ExcelCellAddress(row + 1, start.Column);
                return;
            }
        }

        run.Jump = new ExcelCellAddress(cells.RowCount, start.Column);
    }

    // Whether a formula calls a function.
    private static bool Calls(ReadOnlySpan<byte> expression, FunctionNumber function)
    {
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            int p = token.Offset + 1;
            int number = token.Code switch
            {
                0x21 or 0x39 => expression[p] + (token.Code == 0x39 ? 256 : 0),
                0x22 or 0x3A => expression[p + 1] + (token.Code == 0x3A ? 256 : 0),
                _ => -1,
            };
            if (number == (int)function)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// SET.NAME(name, value): defines a name on the macro sheet as a reference, written absolute (one on another
    /// document as an external reference to it), or as a value, worked out now; with no value the name is deleted, so
    /// formulas that use it are #NAME?. It replaces what ARGUMENT bound to the name.
    /// </summary>
    private Operand SetName(MacroRun run, ReadOnlySpan<Operand> arguments)
    {
        var (nameArgument, valueArgument) = arguments;
        if (arguments.Length == 0)
        {
            return Operand.Missing;
        }

        // An error for the name, or text that is not a name, is refused with #VALUE! (`Macro Errors 2`: SET.NAME(1/0,1),
        // SET.NAME("1x",1)); so is a name that reads as a reference, and the name is left as it was.
        if (!TryText(ToValue(nameArgument), out string text, out _))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (ReadsAsReference(text) || !CommandSession.IsLabelName(text))
        {
            return Operand.Of(ExcelError.Value);
        }

        bool given = valueArgument.IsGiven();
        string? reference = null;
        if (given && (valueArgument.Kind == OperandKind.Reference ? (reference = ReferenceDefinition(run, valueArgument)) is null : valueArgument.IsArrayLike))
        {
            return Operand.Missing;
        }

        var document = _calculator.Document;
        _calculator.MacroNames.Remove(text);
        var name = document.FindName(text);
        if (!given)
        {
            if (name is not null)
            {
                name.Definition = ReadOnlyMemory<byte>.Empty;
            }

            return Operand.Of(true);
        }

        if (name is null)
        {
            name = new ExcelDefinedName(text);
            document.Names.Add(name);
        }

        if (reference is null)
        {
            return CommandSession.DefineAsValue(name, ToValue(valueArgument), document) ? Operand.Of(true) : Operand.Missing;
        }

        name.SetDefinition(reference, default, document);
        return Operand.Of(true);
    }

    // A reference as a name's definition: absolute, and on another document named by the window it is in. Null for one
    // the runner cannot name.
    private string? ReferenceDefinition(MacroRun run, in Operand reference)
    {
        if (reference.AreaCount != 1)
        {
            return null;
        }

        var area = reference.GetArea(0);
        if ((area.Source ?? _calculator) == _calculator)
        {
            return "=" + CommandSession.Absolute(area);
        }

        if (run.Session is { } session && area.Source == session.Active && session.Runner.Windows.Count > 0)
        {
            // The macro sheet links to the document, as the definition's external reference needs.
            string document = session.Runner.Windows[0];
            var links = _calculator.Document.ExternalDocuments;
            if (!links.Exists(link => ExcelText.Equal(link.Name, document)))
            {
                links.Add(new ExcelExternalDocument(document));
            }

            return "='" + document.Replace("'", "''") + "'!" + CommandSession.Absolute(area);
        }

        return null;
    }

    // ARGUMENT's and RESULT's type when none is given: a number, text or a logical value.
    internal const ExcelValueTypes AnyValue = ExcelValueTypes.Number | ExcelValueTypes.Text | ExcelValueTypes.Logical;

    private ExcelValue ConvertMacroValue(in MacroArgument argument, ExcelValueTypes type)
        => argument.Missing ? ExcelValue.FromError(ExcelError.NotAvailable) : ConvertToType(argument.Value, type);

    /// <summary>
    /// A value as ARGUMENT's or RESULT's type wants it (1 number, 2 text, 4 logical, added together): an error, or a
    /// value of an accepted kind, stays; anything else is converted to the first accepted kind it can be, or #VALUE!.
    /// </summary>
    public ExcelValue ConvertToType(ExcelValue value, ExcelValueTypes type)
    {
        var kind = value.Kind switch
        {
            ExcelValueKind.Number or ExcelValueKind.Empty => ExcelValueTypes.Number,
            ExcelValueKind.Text => ExcelValueTypes.Text,
            ExcelValueKind.Boolean => ExcelValueTypes.Logical,
            _ => ExcelValueTypes.Error,
        };
        if (kind == ExcelValueTypes.Error || (type & kind) != 0)
        {
            return value.IsEmpty ? 0 : value;
        }

        if (type.HasFlag(ExcelValueTypes.Number) && TryNumber(value, out double number, out _))
        {
            return number;
        }

        if (type.HasFlag(ExcelValueTypes.Text) && TryText(value, out string text, out _))
        {
            return text;
        }

        if (type.HasFlag(ExcelValueTypes.Logical) && TryBoolean(value, out bool logical, out _))
        {
            return logical;
        }

        return ExcelValue.FromError(ExcelError.Value);
    }

    // ---- Values -------------------------------------------------------------------------------------------------

    // A cell's value as a formula sees it.
    public ExcelValue CellValue(int row, int column) => _calculator.GetCellValue(row, column);

    // A cell of an area, read from the document the area is in.
    public ExcelValue CellValue(in CellArea area, int row, int column) => CalculatorOf(area).GetCellValue(row, column);

    // The calculator of the document an area is in.
    public ExcelCalculator CalculatorOf(in CellArea area) => area.Source ?? _calculator;

    // NOW's clock and RAND's generator are the calculator's.
    public DateTime LocalNow => _calculator.TimeProvider.GetLocalNow().DateTime;

    public int NextRandom() => _calculator.NextRandom();

    // A computed criterion worked out for a record, on another evaluator.
    public bool TryEvaluateForRecord(ExcelFormula formula, ExcelCellAddress cell, in CellArea database, int row, out ExcelValue value)
        => _calculator.TryEvaluate(formula, cell, new RecordContext(row - database.FirstRow - 1, database.FirstColumn, database.LastColumn), out value);

    /// <summary>
    /// An operand as a single value: a reference to one cell gives its value; a reference to more gives the cell in
    /// the formula's row or column, or #VALUE! when the formula is beside none of them; an array its first element.
    /// </summary>
    public ExcelValue ToValue(in Operand operand)
    {
        switch (operand.Kind)
        {
            case OperandKind.Value:
                return operand.Value;
            case OperandKind.Missing:
                return ExcelValue.Empty;
            case OperandKind.Array:
                return operand.Array!.Length > 0 ? operand.Array[0, 0] : ExcelValue.Empty;
        }

        if (operand.AreaCount != 1)
        {
            return ExcelValue.FromError(ExcelError.Value);
        }

        var area = operand.GetArea(0);
        if (area.IsCell)
        {
            return CellValue(area, area.FirstRow, area.FirstColumn);
        }

        if (area.FirstColumn == area.LastColumn && Cell.Row >= area.FirstRow && Cell.Row <= area.LastRow)
        {
            return CellValue(area, Cell.Row, area.FirstColumn);
        }

        if (area.FirstRow == area.LastRow && Cell.Column >= area.FirstColumn && Cell.Column <= area.LastColumn)
        {
            return CellValue(area, area.FirstRow, Cell.Column);
        }

        return ExcelValue.FromError(ExcelError.Value);
    }

    /// <summary>A value as a number: TRUE and FALSE are 1 and 0, an empty cell 0, and text that reads as a number
    /// that number, as the release's VALUE reads it (`Arithmetic Typed`, `Arithmetic Typed 1.5`); other text is
    /// #VALUE!.</summary>
    public bool TryNumber(ExcelValue value, out double number, out ExcelError error)
    {
        error = default;
        number = 0;
        switch (value.Kind)
        {
            case ExcelValueKind.Number:
                number = value.Number;
                return true;
            case ExcelValueKind.Boolean:
                number = value.Boolean ? 1 : 0;
                return true;
            case ExcelValueKind.Empty:
                return true;
            case ExcelValueKind.Text:
                if (ExcelNumberText.TryParse(value.Text, Version, LocalNow.Year, out number, out _))
                {
                    return true;
                }

                error = ExcelError.Value;
                return false;
            default:
                error = value.Error;
                return false;
        }
    }

    /// <summary>A value as text: a number as General shows it, TRUE or FALSE, an empty cell empty.</summary>
    /// <summary>A value as text, a logical value written as the evaluator's release writes it.</summary>
    public bool TryText(ExcelValue value, out string text, out ExcelError error) => TryText(value, Version, out text, out error);

    public static bool TryText(ExcelValue value, ExcelVersion version, out string text, out ExcelError error)
    {
        error = default;
        switch (value.Kind)
        {
            case ExcelValueKind.Text:
                text = value.Text;
                return true;
            case ExcelValueKind.Number:
                text = ExcelValueFormatter.FormatGeneral(value.Number);
                return true;
            case ExcelValueKind.Boolean:
                text = BooleanText.Of(value.Boolean, version);
                return true;
            case ExcelValueKind.Empty:
                text = string.Empty;
                return true;
            default:
                text = string.Empty;
                error = value.Error;
                return false;
        }
    }

    /// <summary>A value as TRUE or FALSE: a number is TRUE unless 0, and the text TRUE or FALSE reads as itself.</summary>
    public static bool TryBoolean(ExcelValue value, out bool result, out ExcelError error)
    {
        error = default;
        result = false;
        switch (value.Kind)
        {
            case ExcelValueKind.Boolean:
                result = value.Boolean;
                return true;
            case ExcelValueKind.Number:
                result = value.Number != 0;
                return true;
            case ExcelValueKind.Empty:
                return true;
            case ExcelValueKind.Text:
                if (BooleanText.TryParse(value.Text, out result))
                {
                    return true;
                }

                error = ExcelError.Value;
                return false;
            default:
                error = value.Error;
                return false;
        }
    }

    // ---- Operators ----------------------------------------------------------------------------------------------

    private void Binary(byte code)
    {
        if (!Require(2))
        {
            return;
        }

        var leftOperand = _stack[_count - 2];
        var rightOperand = _stack[_count - 1];
        _count--;
        if (leftOperand.IsArrayLike || rightOperand.IsArrayLike)
        {
            // Element by element, over the larger of each dimension (docs/Calculation.md).
            var (leftRows, leftColumns) = Dimensions(leftOperand);
            var (rightRows, rightColumns) = Dimensions(rightOperand);
            var result = new ExcelValue[Math.Max(leftRows, rightRows), Math.Max(leftColumns, rightColumns)];
            for (int r = 0; r < result.GetLength(0); r++)
            {
                for (int c = 0; c < result.GetLength(1); c++)
                {
                    result[r, c] = Operate(code, Element(leftOperand, r, c), Element(rightOperand, r, c));
                }
            }

            _stack[_count - 1] = Operand.Of(result);
            return;
        }

        _stack[_count - 1] = Operand.Of(Operate(code, ToValue(leftOperand), ToValue(rightOperand)));
    }

    private ExcelValue Operate(byte code, ExcelValue left, ExcelValue right) => code switch
    {
        >= 0x03 and <= 0x07 => Calculate(code, left, right),
        0x08 => Concatenate(left, right),
        _ => Compare(code, left, right),
    };

    // A unary operator, on each element of an array.
    private void Unary(Func<ExcelValue, ExcelValue> operation)
    {
        if (!Require(1))
        {
            return;
        }

        ref var top = ref _stack[_count - 1];
        if (!top.IsArrayLike)
        {
            top = Operand.Of(operation(ToValue(top)));
            return;
        }

        var (rows, columns) = Dimensions(top);
        var result = new ExcelValue[rows, columns];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                result[r, c] = operation(Element(top, r, c));
            }
        }

        top = Operand.Of(result);
    }

    // An operator returns the error of its first operand that has one (docs/Calculation.md).
    private ExcelValue Calculate(byte code, ExcelValue left, ExcelValue right)
    {
        if (!TryNumber(left, out double a, out var error) || !TryNumber(right, out double b, out error))
        {
            return ExcelValue.FromError(error);
        }

        if (code == 0x06 && b == 0)
        {
            return ExcelValue.FromError(ExcelError.DivideByZero);
        }

        double result = code switch
        {
            0x03 => _arithmetic.Add(a, b),
            0x04 => _arithmetic.Subtract(a, b),
            0x05 => _arithmetic.Multiply(a, b),
            0x06 => _arithmetic.Divide(a, b),
            _ => _arithmetic.Power(a, b),
        };

        // An overflow makes this operation's result the error, which ISERROR and TYPE then see (`Calc Types`).
        return _arithmetic.TakeError() is { } failed ? ExcelValue.FromError(failed) : result;
    }

    private ExcelValue Concatenate(ExcelValue left, ExcelValue right)
    {
        if (!TryText(left, out string a, out var error) || !TryText(right, out string b, out error))
        {
            return ExcelValue.FromError(error);
        }

        // Text is at most 255 characters: a longer join is cut short (`Joins and Times 1.00`).
        string joined = string.Concat(a, b);
        return joined.Length > 255 ? joined[..255] : joined;
    }

    // Comparisons return the first error; otherwise numbers sort before text and text before TRUE and FALSE
    // (docs/Calculation.md).
    private static ExcelValue Compare(byte code, ExcelValue left, ExcelValue right)
    {
        if (left.Kind == ExcelValueKind.Error)
        {
            return left;
        }

        if (right.Kind == ExcelValueKind.Error)
        {
            return right;
        }

        int order = CompareValues(left, right);
        return code switch
        {
            0x09 => order < 0,
            0x0A => order <= 0,
            0x0B => order == 0,
            0x0C => order >= 0,
            0x0D => order > 0,
            _ => order != 0,
        };
    }

    /// <summary>
    /// Orders two values as Excel's comparisons do: an empty cell as 0, empty text or FALSE beside the other, numbers
    /// before text before TRUE and FALSE, and text without regard to case.
    /// </summary>
    public static int CompareValues(ExcelValue left, ExcelValue right)
    {
        if (left.IsEmpty)
        {
            left = EmptyLike(right);
        }

        if (right.IsEmpty)
        {
            right = EmptyLike(left);
        }

        int rank = Rank(left) - Rank(right);
        if (rank != 0)
        {
            return rank;
        }

        return left.Kind switch
        {
            ExcelValueKind.Number => left.Number.CompareTo(right.Number),
            ExcelValueKind.Text => ExcelText.Compare(left.Text, right.Text),
            _ => left.Boolean.CompareTo(right.Boolean),
        };

        static ExcelValue EmptyLike(ExcelValue other) => other.Kind switch
        {
            ExcelValueKind.Text => string.Empty,
            ExcelValueKind.Boolean => false,
            _ => 0,
        };

        static int Rank(ExcelValue value) => value.Kind switch
        {
            ExcelValueKind.Number => 0,
            ExcelValueKind.Text => 1,
            _ => 2,
        };
    }

    private void Negate() => Unary(value
        => TryNumber(value, out double number, out var error) ? ExcelValue.FromNumber(ExcelArithmetic.Negate(number)) : ExcelValue.FromError(error));

    private void Percent() => Unary(value
        => TryNumber(value, out double number, out var error) ? _arithmetic.Divide(number, 100) : ExcelValue.FromError(error));

    // The reference operators: intersection (space), union (comma) and range (colon).
    private void ReferenceOperator(byte code)
    {
        if (!Require(2))
        {
            return;
        }

        var left = _stack[_count - 2];
        var right = _stack[_count - 1];
        _count--;
        if (left.Kind != OperandKind.Reference || right.Kind != OperandKind.Reference)
        {
            _stack[_count - 1] = Operand.Of(left.IsError ? left.Value.Error : right.IsError ? right.Value.Error : ExcelError.Value);
            return;
        }

        _stack[_count - 1] = code switch
        {
            0x10 => Union(left, right),
            0x11 => Operand.Of(Bounds(left, right)),
            _ => Intersection(left, right),
        };

        if (code != 0x11)
        {
            GrowToUnion(_stack[_count - 1]);
        }
    }

    // Excel 1.00 to 1.04 grow a worksheet's cells in use (spec §6.1) to take in the areas a union or intersection in a
    // macro gives on it, as the format commands do: `=AREAS((!A1:A2,!E1:E2))` takes columns C to E in, and so does
    // SELECT of a union, which a single range does not (`Union Growth`). Excel 1.5 grows nothing.
    private void GrowToUnion(in Operand result)
    {
        if (Version >= ExcelVersion.Excel150 || result.Kind != OperandKind.Reference
            || Current.Document.Kind != ExcelDocumentKind.MacroSheet)
        {
            return;
        }

        for (int i = 0; i < result.AreaCount; i++)
        {
            var area = result.GetArea(i);
            if (area.Source?.Document is { Kind: ExcelDocumentKind.Worksheet } sheet)
            {
                sheet.GrowCellsInUse([new ExcelRange(area.FirstRow, area.FirstColumn, area.LastRow, area.LastColumn)]);
            }
        }
    }

    private static Operand Union(in Operand left, in Operand right)
    {
        var areas = new CellArea[left.AreaCount + right.AreaCount];
        for (int i = 0; i < left.AreaCount; i++)
        {
            areas[i] = left.GetArea(i);
        }

        for (int i = 0; i < right.AreaCount; i++)
        {
            areas[left.AreaCount + i] = right.GetArea(i);
        }

        return Operand.Of(areas);
    }

    // The range operator: the smallest area holding every area of both operands.
    private static CellArea Bounds(in Operand left, in Operand right)
    {
        var bounds = left.GetArea(0);
        Widen(ref bounds, left);
        Widen(ref bounds, right);
        return bounds;

        static void Widen(ref CellArea bounds, in Operand operand)
        {
            for (int i = 0; i < operand.AreaCount; i++)
            {
                var a = operand.GetArea(i);
                bounds = new CellArea(Math.Min(bounds.FirstRow, a.FirstRow), Math.Max(bounds.LastRow, a.LastRow),
                    Math.Min(bounds.FirstColumn, a.FirstColumn), Math.Max(bounds.LastColumn, a.LastColumn)) { Source = bounds.Source };
            }
        }
    }

    // The intersection operator: the cells both operands share, #NULL! when there are none.
    private static Operand Intersection(in Operand left, in Operand right)
    {
        var found = new CellArea[16];
        int count = 0;
        for (int i = 0; i < left.AreaCount; i++)
        {
            var a = left.GetArea(i);
            for (int j = 0; j < right.AreaCount; j++)
            {
                var b = right.GetArea(j);
                int firstRow = Math.Max(a.FirstRow, b.FirstRow), lastRow = Math.Min(a.LastRow, b.LastRow);
                int firstColumn = Math.Max(a.FirstColumn, b.FirstColumn), lastColumn = Math.Min(a.LastColumn, b.LastColumn);
                if (firstRow <= lastRow && firstColumn <= lastColumn && count < found.Length)
                {
                    found[count++] = new CellArea(firstRow, lastRow, firstColumn, lastColumn) { Source = a.Source };
                }
            }
        }

        return count switch
        {
            0 => Operand.Of(ExcelError.Null),
            1 => Operand.Of(found[0]),
            _ => Operand.Of(found[..count].ToArray()),
        };
    }
}
