using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader;

// A record a database function's computed criterion is worked out for: how many rows it is below the first record, and
// the database's columns.
internal readonly record struct RecordContext(int Shift, int FirstColumn, int LastColumn)
{
    public static RecordContext None => new(0, 0, -1);
}

/// <summary>
/// Runs a formula's tokens on a stack, as Excel's recalculation does (spec §15): constants and references push
/// operands, operators and functions replace theirs with a result. An evaluator is reused from formula to formula.
/// </summary>
internal sealed partial class FormulaEvaluator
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

    public ExcelLanguage Language => _calculator.Language;

    public ref ExcelArithmetic Arithmetic => ref _arithmetic;

    // Marks the formula as one the calculator cannot work out, so it keeps its saved result.
    public void Unsupported() => _unsupported = true;

    // Inside an external reference to a document that is not open, where references give #REF!.
    private bool _missingExternal;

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

        // A formula that is nothing but a link to another document's cells (=Budget!$A$1) takes the value remembered
        // for the link, which a new import has none of, so 0, when that document is not open (`BREAKEVEN`).
        if (Current.MissingDocumentsAreErrors && FormulaTokens.TryGetExternalLink(expression, fixupBytes, out int document, out _, out _)
            && Current.ResolveExternal(document) is null)
        {
            value = ExcelValue.FromNumber(0);
            return true;
        }

        Cell = cell;
        _count = 0;
        _arithmetic = default;
        _unsupported = false;
        _missingExternal = false;
        _nameDepth = 0;
        _source = null;
        var fixups = new FormulaDecompiler.FixupSource(fixupBytes);
        Run(expression, ref fixups, definition: false);
        // A formula left with more than one operand, which an import can enter (=1 ABS(2) from Multiplan), gives the
        // last (`M Calls`).
        if (_unsupported || _count < 1)
        {
            return false;
        }

        var top = _stack[_count - 1];
        var result = _arrayFormula ? Element(top, _elementRow, _elementColumn) : ToValue(top);
        value = _arithmetic.Failed ? ExcelValue.FromError(_arithmetic.Error) : result.IsEmpty ? 0 : result;
        return true;
    }

    // How many operands an operator takes off the stack: two for a binary operator, and one for a unary one, an
    // attribute that acts on the value below it (SUM, IF, CHOOSE, a skip) and parentheses. A function call checks
    // its own arguments, as an IF's skipped branches stand in for some of them.
    private static int OperandsTaken(FormulaToken token, ReadOnlySpan<byte> expression)
    {
        int p = token.Offset + 1;
        return token.Code switch
        {
            >= 0x03 and <= 0x11 => 2,
            >= 0x12 and <= 0x15 => 1,
            0x19 => (expression[p] & ~VolatileAttribute) != 0 ? 1 : 0,
            _ => 0,
        };
    }

    private const byte VolatileAttribute = 0x01;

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
            if (_count < OperandsTaken(token, expression))
            {
                // A damaged formula whose operator has too few operands: Excel would read what lies below its stack,
                // so the formula keeps the value it was saved with.
                Unsupported();
                return;
            }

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
                        // An array-class reference to one cell is a single condition too (`WKS Precedence`).
                        if ((flags & 0x02) != 0 && _count > 0 && _stack[_count - 1] is var test
                            && (!test.IsArrayLike || (test.Kind == OperandKind.Reference && test.AreaCount == 1 && test.GetArea(0).IsCell)))
                        {
                            // A condition that is not a logical value skips the first branch as FALSE does, and IF then
                            // gives its error (`WKS Precedence`, Excel 1.5: IF(A1,B1+B2,FALSE()) with text in A1 is
                            // #VALUE! where B2 is a circular reference, which working B1+B2 out would reach).
                            bool condition = TryBoolean(ToValue(_stack[_count - 1]), Language, out bool logical, out _) && logical;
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
                        // Just after an import, a document that is not open gives #REF! (docs/Import.md).
                        if (Current.MissingDocumentsAreErrors)
                        {
                            _missingExternal = true;
                        }
                        else
                        {
                            Unsupported();
                        }
                    }

                    break;
                }

                case 0x1B:
                    external = false;
                    _missingExternal = false;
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
                        if (BinaryPrimitives.ReadUInt16BigEndian(block[1..]) == 0)
                        {
                            // An array of no rows, which only a damaged formula holds.
                            Unsupported();
                            return;
                        }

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
                if (_count == 0)
                {
                    Unsupported();
                    return;
                }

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
        if (_missingExternal)
        {
            Push(Operand.Of(ExcelError.Reference));
            return;
        }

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
                    ExcelValueTypes.Error => ExcelValue.FromErrorCode(block[p + 1]),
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
    // the cell's element of a reference or array, otherwise a single cell its value, a larger reference stays for the
    // formula's row or column to pick from and an array gives its first element. Excel compiles a function's reference
    // arguments reference-class, but a WKS import leaves a cell value-class where it adds 1 to it, and then
    // HLOOKUP(A1,$A$1:$J$3,B1) with text in B1 is #VALUE!, not #REF! (`WKS Precedence`). An array-class reference keeps
    // all its cells for the operators.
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
            case 2 when top.Kind == OperandKind.Array || top.Kind == OperandKind.Reference && top.AreaCount == 1 && top.GetArea(0).IsCell:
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

        // A damaged array formula can have a cell before its anchor, whose element is not in the array either.
        if (r >= rows || c >= columns || r < 0 || c < 0)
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

        // A reference inside an external reference is to the other document's cells, or #REF! when it is not open
        // (`BREAKEVEN`: =D17/CASHBUDGET!$B$11 and =SUM(CASHBUDGET!$B$35:$B$41) are #REF!).
        if (_missingExternal && operand.Kind == OperandKind.Reference)
        {
            _stack[_count++] = Operand.Of(ExcelError.Reference);
            return;
        }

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

        if (_calculator.CurrentRun is { } run)
        {
            // A formula a command entered on the running macro sheet is worked out then, not run: a command in it gives
            // FALSE and does nothing (`Macro Sheet Recalculation`: =FORMULA(7) entered in A1 is FALSE, and A1 keeps it).
            if (_calculator.IsRecalculating)
            {
                if (CommandSession.IsCommand(number, Version))
                {
                    _count = start;
                    Push(Operand.Of(false));
                    return;
                }
            }
            else if (IsMacroControl(number) || (run.Session is not null && CommandSession.Handles(number)))
            {
                RunControl(run, number, start, argumentCount);
                return;
            }
        }

        if (TryRefuseArguments(number, start, argumentCount, out var refused))
        {
            _count = start;
            Push(refused);
            return;
        }

        if (WorksheetFunctions.TryCall(this, number, new ReadOnlySpan<Operand>(_stack, start, argumentCount), out var result))
        {
            // An overflow is the result of the function it happened in, which the formula goes on from:
            // ISERROR(STDEV(-1E+300,2,0.5)) is TRUE and #VALUE!&STDEV(-1E+300,2,0.5) #VALUE! (`Fuzz Questions 2`).
            if (_arithmetic.TakeError() is { } overflow && !result.IsError)
            {
                result = Operand.Of(overflow);
            }

            _count = start;
            Push(result);
        }
        else
        {
            Unsupported();
        }
    }

    // A worksheet function's arguments as the function table's types (spec §15.3) take them, before it runs
    // (docs/Calculation.md, "Arguments"). An empty place (=COUNT(,1)) is the first kind its type takes: the number 0,
    // else empty text, else FALSE; a type that marks an empty place as left out keeps it so (DCOUNT's field). A single
    // value where the type takes only a reference or an array (LOOKUP's vectors, IRR's values) refuses the call: an
    // error is the result, anything else #VALUE!, the first such argument deciding. Macro functions and commands keep
    // their arguments as given.
    private bool TryRefuseArguments(FunctionNumber number, int start, int argumentCount, out Operand result)
    {
        result = default;
        ExcelFunction? function = null;
        Operand? firstError = null;
        for (int i = 0; i < argumentCount; i++)
        {
            ref var argument = ref _stack[start + i];
            if (argument.Kind is not (OperandKind.Missing or OperandKind.Value or OperandKind.Array))
            {
                continue;
            }

            function ??= ExcelFunctions.Get((int)number, Version);
            if (function is null || function.IsMacroOnly)
            {
                return false;
            }

            var type = function.GetArgumentType(i);
            if (argument.Kind == OperandKind.Array)
            {
                // An array a function gave back, where the argument takes values and references but no array, refuses
                // the call: N(IF({1,2,3},5)), ISNUMBER(CHOOSE({1,2},5,6)) and DSUM(J1:L5,IF({1,2},"Price"),J1:J2) are
                // #VALUE!. An array constant there has already become its first element, so N({1,2,3}) is 1
                // (`If Array Condition`, `Array To Reference Argument`, Excel 1.00 and 1.5).
                if ((type & ExcelValueTypes.Reference) != 0 && (type & ExcelValueTypes.Array) == 0
                    && (type & (ExcelValueTypes.Number | ExcelValueTypes.Text | ExcelValueTypes.Logical)) != 0)
                {
                    result = firstError ?? Operand.Of(ExcelError.Value);
                    return true;
                }

                continue;
            }

            if (argument.Kind == OperandKind.Missing)
            {
                if ((type & ExcelValueTypes.EmptyMeansOmitted) == 0)
                {
                    argument = (type & ExcelValueTypes.Number) != 0 ? Operand.Of(0.0)
                        : (type & ExcelValueTypes.Text) != 0 ? Operand.Of(string.Empty)
                        : (type & ExcelValueTypes.Logical) != 0 ? Operand.Of(false)
                        : Operand.Of(ExcelError.Value);
                }

                continue;
            }

            if ((type & (ExcelValueTypes.Number | ExcelValueTypes.Text | ExcelValueTypes.Logical)) == 0
                && (type & (ExcelValueTypes.Reference | ExcelValueTypes.Array)) != 0)
            {
                // An error given to an earlier argument comes first: LOOKUP(#N/A,E1:E3,"x") is #N/A (`Calc Fuzz S9`).
                result = firstError ?? (argument.Value.Kind == ExcelValueKind.Error ? argument : Operand.Of(ExcelError.Value));
                return true;
            }

            if (argument.Value.Kind == ExcelValueKind.Error)
            {
                firstError ??= argument;
            }
        }

        return false;
    }

    // A macro control or command, run as the macro's next step.
    private void RunControl(MacroRun run, FunctionNumber number, int start, int argumentCount)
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
                if (ExcelNumberText.TryParse(value.Text, Version, Language.International, LocalNow.Year, out number, out _))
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

    /// <summary>A value as text, a logical value in the evaluator's language (the French 1.01's VRAI).</summary>
    public bool TryText(ExcelValue value, out string text, out ExcelError error) => TryText(value, Language, out text, out error);

    /// <summary>A value as text: a number as General shows it, a logical value in the language, an empty cell empty.</summary>
    public static bool TryText(ExcelValue value, ExcelLanguage language, out string text, out ExcelError error)
    {
        error = default;
        switch (value.Kind)
        {
            case ExcelValueKind.Text:
                text = value.Text;
                return true;
            case ExcelValueKind.Number:
                // The negative zero of a -0 constant keeps its sign: -0&"x" is "-0x" (`Fuzz Questions 2`).
                text = value.Number == 0 && double.IsNegative(value.Number) ? "-0" : ExcelValueFormatter.FormatGeneral(value.Number, language.International.DecimalSeparator);
                return true;
            case ExcelValueKind.Boolean:
                text = language.BooleanText(value.Boolean);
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

    /// <summary>
    /// A value as TRUE or FALSE: a number is TRUE unless 0, and the language's names for them read as themselves, the
    /// French 1.01's VRAI and FAUX (`French Formats`).
    /// </summary>
    public static bool TryBoolean(ExcelValue value, ExcelLanguage language, out bool result, out ExcelError error)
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
                if (language.TryParseBoolean(value.Text, out result))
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
}
