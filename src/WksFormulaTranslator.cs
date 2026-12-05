using System.Buffers;
using System.Buffers.Binary;

using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// Translates Excel formulas into Lotus 1-2-3's reverse-Polish formula bytes, as Excel 1.00's WKS export does
/// (docs/Wks.md). Each operand on the stack is a run of bytes in one buffer, in stack order, so combining operands is
/// appending an operator and reordering arguments is moving runs. A formula Lotus cannot express is refused.
/// </summary>
internal sealed class FormulaTranslator : IDisposable
{
    // Excel's token codes, class normalised (spec §15).
    private enum Token : byte
    {
        Add = 0x03,
        Subtract = 0x04,
        Multiply = 0x05,
        Divide = 0x06,
        Power = 0x07,
        LessThan = 0x09,
        LessEqual = 0x0A,
        Equal = 0x0B,
        GreaterEqual = 0x0C,
        GreaterThan = 0x0D,
        NotEqual = 0x0E,
        UnaryPlus = 0x12,
        UnaryMinus = 0x13,
        Percent = 0x14,
        Parentheses = 0x15,
        Attribute = 0x19,
        Error = 0x1C,
        Boolean = 0x1D,
        Integer = 0x1E,
        Number = 0x1F,
        Function = 0x21,
        FunctionVarArgs = 0x22,
        Name = 0x23,
        Reference = 0x24,
        Area = 0x25,
        DeletedReference = 0x2A,
        DeletedArea = 0x2B,
        NameReference = 0x2C,
        NameArea = 0x2D,
    }

    // Lotus's formula codes.
    private const byte LotusNumber = 0x00, LotusCell = 0x01, LotusRange = 0x02, LotusParentheses = 0x04,
        LotusInteger = 0x05, LotusNegate = 0x08, LotusAdd = 0x09, LotusSubtract = 0x0A, LotusDivide = 0x0C,
        LotusAnd = 0x14, LotusOr = 0x15, LotusNa = 0x1F, LotusErr = 0x20;

    /// <summary>Lotus's code ending a formula.</summary>
    public const byte Return = 0x03;

    /// <summary>Lotus's @FALSE.</summary>
    public const byte False = 0x33;

    /// <summary>Lotus's @TRUE.</summary>
    public const byte True = 0x34;

    // An attribute token's flag for a SUM of one argument (spec §15.2).
    private const byte SumAttribute = 0x10;

    // How strongly Lotus's operators 08–17 bind, from Excel's table. An operand that binds less tightly than the
    // operator taking it is put in parentheses; functions and constants bind tightest, and a function takes its
    // arguments as they are.
    private static ReadOnlySpan<byte> Precedences => [6, 4, 4, 5, 5, 7, 3, 3, 3, 3, 3, 3, 1, 1, 2, 6];
    private const byte FirstOperatorCode = 0x08;
    private const byte Tightest = 23, Loosest = 1;

    // Excel's capacity: a formula is refused once it reaches 246 bytes, or 40 operands are waiting.
    private const int MaxLength = 246;
    private const int MaxOperands = 40;

    // The value Excel gives IRR's guess when it is left out: Lotus's ERR.
    private const double MissingGuess = double.PositiveInfinity;

    private enum Shape : byte
    {
        Other,
        Integer,      // a leaf 05 constant
        Cell,         // a leaf cell reference
        Range,        // a leaf range
        Negation,     // ends with Lotus's negation
        PlusOne,      // ends with + 1
    }

    private struct Operand
    {
        public int Start;
        public byte Precedence;
        public Shape Shape;
    }

    private readonly ExcelDocument _document;
    private readonly Operand[] _operands = new Operand[MaxOperands + 2];
    private readonly List<int> _expanding = [];
    private byte[] _code = ArrayPool<byte>.Shared.Rent(512);
    private int _length;
    private int _count;
    private int _row, _column;
    private ushort[] _fixups = [];
    private int _nextFixup;
    private bool _endedWithArea;

    public FormulaTranslator(ExcelDocument document) => _document = document;

    public void Dispose()
    {
        ArrayPool<byte>.Shared.Return(_code);
        _code = [];
    }

    /// <summary>
    /// Translates the formula of the cell at <paramref name="row"/>, <paramref name="column"/>; the bytes stay valid
    /// until the next call.
    /// </summary>
    public bool TryTranslate(ExcelFormula formula, int row, int column, out ReadOnlySpan<byte> code)
    {
        _length = 0;
        _count = 0;
        _row = row;
        _column = column;
        _expanding.Clear();
        _fixups = formula.FixupWords.ToArray();
        _nextFixup = 0;
        code = default;
        try
        {
            if (!TranslateExpression(formula.Expression, definition: false, valueContext: false))
            {
                return false;
            }
        }
        catch (ExcelFormatException)
        {
            return false;
        }

        Append([Return]);
        code = _code.AsSpan(0, _length);
        return true;
    }

    private bool TranslateExpression(ReadOnlySpan<byte> expression, bool definition, bool valueContext)
    {
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            if (_count >= MaxOperands || _length >= MaxLength)
            {
                return false;
            }

            _endedWithArea = false;
            var data = expression.Slice(token.Offset + 1, token.Length - 1);
            bool translated = (Token)token.Code switch
            {
                Token.Add => Operator(LotusAdd, 2),
                Token.Subtract => Operator(LotusSubtract, 2),
                Token.Multiply => Operator(0x0B, 2),
                Token.Divide => Operator(LotusDivide, 2),
                Token.Power => Operator(0x0D, 2),
                Token.Equal => Operator(0x0E, 2),
                Token.NotEqual => Operator(0x0F, 2),
                Token.LessEqual => Operator(0x10, 2),
                Token.GreaterEqual => Operator(0x11, 2),
                Token.LessThan => Operator(0x12, 2),
                Token.GreaterThan => Operator(0x13, 2),
                Token.UnaryMinus => Operator(LotusNegate, 1),
                Token.UnaryPlus => Operator(0x17, 1),
                Token.Parentheses => Operator(LotusParentheses, 1),
                Token.Percent => Adjust(0, Adjustment.Percent),
                Token.Attribute => (data[0] & SumAttribute) == 0 || Function(FunctionNumber.Sum, 1, variable: true),
                Token.Error => Leaf([(ExcelError)data[0] == ExcelError.NotAvailable ? LotusNa : LotusErr]),
                Token.Boolean => Leaf([data[0] != 0 ? True : False]),
                Token.Integer => Constant(BinaryPrimitives.ReadUInt16BigEndian(data)),
                Token.Number => Constant(BinaryPrimitives.ReadDoubleBigEndian(data)),
                Token.Function => Function((FunctionNumber)data[0], ExcelFunctions.Get(data[0])?.MinArguments ?? 0, variable: false),
                Token.FunctionVarArgs => Function((FunctionNumber)data[1], data[0], variable: true),
                Token.Name => Name(definition ? BinaryPrimitives.ReadUInt16BigEndian(data) : NextFixup(),
                    valueClass: token.RawCode >= 0x40, last: token.Offset + token.Length == expression.Length, valueContext),
                Token.Reference => Reference(new Area(BinaryPrimitives.ReadUInt16BigEndian(data), data[2]), referenceClass: true, nameArea: false),
                Token.Area => Reference(new Area(BinaryPrimitives.ReadUInt16BigEndian(data), BinaryPrimitives.ReadUInt16BigEndian(data[2..]), data[4], data[5]),
                    referenceClass: token.RawCode < 0x40, nameArea: false),
                Token.DeletedReference or Token.DeletedArea => Leaf([LotusErr]),
                Token.NameReference or Token.NameArea => Reference(Area.ReadDefinition(token.Code, data, _row, _column),
                    referenceClass: token.RawCode < 0x40, nameArea: true),
                _ => false,
            };

            if (!translated)
            {
                return false;
            }
        }

        return true;
    }

    private int NextFixup() => _nextFixup < _fixups.Length ? _fixups[_nextFixup++] : 0;

    // A name stands for its definition. Used for a value, it cannot be an area of several cells.
    private bool Name(int index, bool valueClass, bool last, bool valueContext)
    {
        var names = _document.Names;
        if (index < 1 || index > names.Count || _expanding.Contains(index) || names[index - 1].Definition.IsEmpty)
        {
            return false;
        }

        bool value = valueClass || (!last && valueContext);
        _expanding.Add(index);
        bool translated = TranslateExpression(names[index - 1].Definition.Span, definition: true, value)
            && !(value && _endedWithArea);
        _expanding.RemoveAt(_expanding.Count - 1);
        return translated;
    }

    // A cell, or a range when taken as a reference; `nameArea` marks a definition's area, which a name used for a value
    // cannot end with.
    private bool Reference(Area area, bool referenceClass, bool nameArea)
    {
        Span<byte> bytes = stackalloc byte[9];
        if (area.IsCell)
        {
            bytes[0] = LotusCell;
            area.WriteFirst(bytes[1..], _row, _column);
            return Leaf(bytes[..5], Shape.Cell);
        }

        // A value taken from an area (an implicit intersection) has no Lotus equivalent.
        if (!referenceClass)
        {
            return false;
        }

        _endedWithArea = nameArea;
        bytes[0] = LotusRange;
        area.WriteFirst(bytes[1..], _row, _column);
        area.WriteLast(bytes[5..], _row, _column);
        return Leaf(bytes, Shape.Range);
    }

    private bool Constant(double value)
    {
        if (WksWriter.TryGetInteger(value, out short integer))
        {
            return Constant(integer);
        }

        Span<byte> bytes = stackalloc byte[9];
        bytes[0] = LotusNumber;
        BinaryPrimitives.WriteDoubleLittleEndian(bytes[1..], value);
        return Leaf(bytes);
    }

    private bool Constant(short value)
    {
        Span<byte> bytes = [LotusInteger, 0, 0];
        BinaryPrimitives.WriteInt16LittleEndian(bytes[1..], value);
        return Leaf(bytes, Shape.Integer);
    }

    private bool Leaf(ReadOnlySpan<byte> bytes, Shape shape = Shape.Other)
    {
        InsertOperand(_count, bytes, shape);
        return true;
    }

    private bool Operator(byte code, int operands) => Combine(operands, keep: 0, code, argumentCount: -1);

    private bool Function(FunctionNumber number, int argumentCount, bool variable)
    {
        if (LotusFunction(number) is not byte code)
        {
            return false;
        }

        switch (number)
        {
            case FunctionNumber.Row or FunctionNumber.Column:
                // The formula's own row or column, as a constant.
                return argumentCount == 0 && Constant((short)((number == FunctionNumber.Row ? _row : _column) + 1));
            case FunctionNumber.And or FunctionNumber.Or:
                // Lotus's #AND# and #OR# take two operands, and no range: a, b, c is (a op b) op c.
                if (argumentCount < 2)
                {
                    return false;
                }

                for (int i = _count - argumentCount; i < _count; i++)
                {
                    if (_operands[i].Shape == Shape.Range)
                    {
                        return false;
                    }
                }

                for (; argumentCount > 2; argumentCount--)
                {
                    Combine(2, keep: argumentCount - 2, code, argumentCount: -1);
                }

                variable = false;
                break;
            case FunctionNumber.If:
                // @IF always has three arguments: a missing else is @FALSE.
                if (argumentCount == 2)
                {
                    Leaf([False]);
                    argumentCount = 3;
                }

                variable = false;
                break;
            case FunctionNumber.Npv:
                // @NPV(rate, range).
                if (argumentCount != 2 || !IsReference(0))
                {
                    return false;
                }

                variable = false;
                break;
            case FunctionNumber.Pv or FunctionNumber.Fv or FunctionNumber.Pmt:
                // @PV(payment, rate, term): Excel's last argument goes first, negated, as Lotus counts payments
                // the other way.
                if (argumentCount != 3)
                {
                    return false;
                }

                Move(from: 0, to: 2);
                Adjust(2, Adjustment.Negate);
                variable = false;
                break;
            case FunctionNumber.Irr:
                // @IRR(guess, range).
                if (argumentCount == 1)
                {
                    Constant(MissingGuess);
                    argumentCount = 2;
                }

                Move(from: 1, to: 0);
                variable = false;
                break;
            case FunctionNumber.Choose:
                // Lotus counts from 0.
                Adjust(argumentCount - 1, Adjustment.Decrement);
                break;
            case FunctionNumber.Hlookup or FunctionNumber.Vlookup:
                if (!IsReference(1))
                {
                    return false;
                }

                Adjust(0, Adjustment.Decrement);
                break;
            case FunctionNumber.Dcount or FunctionNumber.Dsum or FunctionNumber.Daverage or FunctionNumber.Dmin
                or FunctionNumber.Dmax or FunctionNumber.Dstdev or FunctionNumber.Dvar:
                // The field, counted from 0.
                Adjust(1, Adjustment.Decrement);
                break;
        }

        return _count >= argumentCount && Combine(argumentCount, keep: 0, code, variable ? argumentCount : -1);
    }

    // Whether the operand `depth` from the top is a cell or range, as Lotus's range arguments need.
    private bool IsReference(int depth)
    {
        if (depth >= _count)
        {
            return false;
        }

        ref var operand = ref _operands[_count - 1 - depth];
        return operand.Shape == Shape.Cell || _code[operand.Start] == LotusRange;
    }

    private enum Adjustment : byte
    {
        Negate,
        Decrement,
        Percent,
    }

    // Negates the operand `depth` from the top, takes 1 from it or divides it by 100, folding a constant or undoing a
    // negation or a + 1 where it can.
    private bool Adjust(int depth, Adjustment adjustment)
    {
        if (depth >= _count)
        {
            return false;
        }

        int index = _count - 1 - depth;
        ref var operand = ref _operands[index];
        int end = End(index);
        switch (adjustment, operand.Shape)
        {
            case (Adjustment.Negate or Adjustment.Decrement, Shape.Integer):
            {
                int value = BinaryPrimitives.ReadInt16LittleEndian(_code.AsSpan(operand.Start + 1));
                value = adjustment == Adjustment.Negate ? -value : value - 1;
                if (value is >= short.MinValue and <= short.MaxValue)
                {
                    BinaryPrimitives.WriteInt16LittleEndian(_code.AsSpan(operand.Start + 1), (short)value);
                    return true;
                }

                Span<byte> number = stackalloc byte[9];
                number[0] = LotusNumber;
                BinaryPrimitives.WriteDoubleLittleEndian(number[1..], value);
                Remove(operand.Start + 1, 2, index + 1);
                Insert(operand.Start + 1, number[1..], index + 1);
                _code[operand.Start] = LotusNumber;
                operand.Shape = Shape.Other;
                return true;
            }

            case (Adjustment.Negate, Shape.Negation):
                Remove(end - 1, 1, index + 1);
                operand.Precedence = Tightest;
                operand.Shape = Shape.Other;
                return true;
            case (Adjustment.Decrement, Shape.PlusOne):
                Remove(end - 4, 4, index + 1);
                operand.Precedence = Tightest;
                operand.Shape = Shape.Other;
                return true;
            case (Adjustment.Negate, _):
                return Combine(1, keep: depth, LotusNegate, argumentCount: -1);
            default:
                InsertOperand(index + 1, [LotusInteger, adjustment == Adjustment.Percent ? (byte)100 : (byte)1, 0], Shape.Integer);
                return Combine(2, keep: depth, adjustment == Adjustment.Percent ? LotusDivide : LotusSubtract, argumentCount: -1);
        }
    }

    // Applies an operator or function to `count` operands below the top `keep`: each operand that binds less tightly
    // gets parentheses, then the code (and a function's argument count) follows the last operand.
    private bool Combine(int count, int keep, byte code, int argumentCount)
    {
        int first = _count - keep - count;
        int last = first + count - 1;
        byte precedence = OperatorPrecedence(code);
        bool plusOne = code == LotusAdd && count == 2 && IsOne(last);
        for (int i = last; i >= first; i--)
        {
            if (_operands[i].Precedence < precedence)
            {
                Insert(End(i), [LotusParentheses], i + 1);
            }
        }

        Span<byte> bytes = [code, (byte)argumentCount];
        var codeBytes = argumentCount < 0 ? bytes[..1] : bytes;
        if (count == 0)
        {
            InsertOperand(first, codeBytes, Shape.Other);
            _operands[first].Precedence = OperandPrecedence(code);
            return true;
        }

        Insert(End(last), codeBytes, last + 1);
        ref var result = ref _operands[first];
        result.Precedence = OperandPrecedence(code);
        result.Shape = code == LotusNegate && count == 1 ? Shape.Negation : plusOne ? Shape.PlusOne : Shape.Other;
        Array.Copy(_operands, last + 1, _operands, first + 1, _count - last - 1);
        _count -= count - 1;
        return true;
    }

    private bool IsOne(int index)
        => _operands[index].Shape == Shape.Integer && _code[_operands[index].Start + 1] == 1 && _code[_operands[index].Start + 2] == 0;

    // Moves the operand `from` from the top so that it is `to` from the top.
    private void Move(int from, int to)
    {
        int index = _count - 1 - from;
        var operand = _operands[index];
        int length = End(index) - operand.Start;
        var bytes = ArrayPool<byte>.Shared.Rent(length);
        _code.AsSpan(operand.Start, length).CopyTo(bytes);
        Remove(operand.Start, length, index + 1);
        Array.Copy(_operands, index + 1, _operands, index, _count - index - 1);
        _count--;

        int target = _count - to;
        InsertOperand(target, bytes.AsSpan(0, length), operand.Shape);
        _operands[target].Precedence = operand.Precedence;
        ArrayPool<byte>.Shared.Return(bytes);
    }

    private static byte OperandPrecedence(byte code)
        => code is >= FirstOperatorCode and < FirstOperatorCode + 16 ? Precedences[code - FirstOperatorCode] : Tightest;

    private static byte OperatorPrecedence(byte code)
        => code is >= FirstOperatorCode and < FirstOperatorCode + 16 ? Precedences[code - FirstOperatorCode] : Loosest;

    private int End(int index) => index + 1 < _count ? _operands[index + 1].Start : _length;

    private void InsertOperand(int index, ReadOnlySpan<byte> bytes, Shape shape)
    {
        int start = index < _count ? _operands[index].Start : _length;
        Insert(start, bytes, index);
        Array.Copy(_operands, index, _operands, index + 1, _count - index);
        _operands[index] = new Operand { Start = start, Precedence = Tightest, Shape = shape };
        _count++;
    }

    private void Append(ReadOnlySpan<byte> bytes) => Insert(_length, bytes, _count);

    // Inserts bytes at a position, moving the operands from `firstMoved` on.
    private void Insert(int position, ReadOnlySpan<byte> bytes, int firstMoved)
    {
        if (_length + bytes.Length > _code.Length)
        {
            var larger = ArrayPool<byte>.Shared.Rent(Math.Max(_code.Length * 2, _length + bytes.Length));
            _code.AsSpan(0, _length).CopyTo(larger);
            ArrayPool<byte>.Shared.Return(_code);
            _code = larger;
        }

        _code.AsSpan(position, _length - position).CopyTo(_code.AsSpan(position + bytes.Length));
        bytes.CopyTo(_code.AsSpan(position));
        _length += bytes.Length;
        for (int i = firstMoved; i < _count; i++)
        {
            _operands[i].Start += bytes.Length;
        }
    }

    private void Remove(int position, int length, int firstMoved)
    {
        _code.AsSpan(position + length, _length - position - length).CopyTo(_code.AsSpan(position));
        _length -= length;
        for (int i = firstMoved; i < _count; i++)
        {
            _operands[i].Start -= length;
        }
    }

    // Lotus's function codes for Excel's functions; the others have none.
    private static byte? LotusFunction(FunctionNumber number) => number switch
    {
        FunctionNumber.And => LotusAnd,
        FunctionNumber.Or => LotusOr,
        FunctionNumber.Not => 0x16,
        FunctionNumber.Na => LotusNa,
        FunctionNumber.Abs => 0x21,
        FunctionNumber.Int => 0x22,
        FunctionNumber.Sqrt => 0x23,
        FunctionNumber.Log10 => 0x24,
        FunctionNumber.Ln => 0x25,
        FunctionNumber.Pi => 0x26,
        FunctionNumber.Sin => 0x27,
        FunctionNumber.Cos => 0x28,
        FunctionNumber.Tan => 0x29,
        FunctionNumber.Atan2 => 0x2A,
        FunctionNumber.Atan => 0x2B,
        FunctionNumber.Asin => 0x2C,
        FunctionNumber.Acos => 0x2D,
        FunctionNumber.Exp => 0x2E,
        FunctionNumber.Mod => 0x2F,
        FunctionNumber.Choose => 0x30,
        FunctionNumber.Isna => 0x31,
        FunctionNumber.Iserror => 0x32,
        FunctionNumber.False => False,
        FunctionNumber.True => True,
        FunctionNumber.Rand => 0x35,
        FunctionNumber.Date => 0x36,
        FunctionNumber.Now => 0x37,
        FunctionNumber.Pmt => 0x38,
        FunctionNumber.Pv => 0x39,
        FunctionNumber.Fv => 0x3A,
        FunctionNumber.If => 0x3B,
        FunctionNumber.Day => 0x3C,
        FunctionNumber.Month => 0x3D,
        FunctionNumber.Year => 0x3E,
        FunctionNumber.Round => 0x3F,
        FunctionNumber.Sum => 0x50,
        FunctionNumber.Average => 0x51,
        FunctionNumber.Count => 0x52,
        FunctionNumber.Min => 0x53,
        FunctionNumber.Max => 0x54,
        FunctionNumber.Vlookup => 0x55,
        FunctionNumber.Npv => 0x56,
        FunctionNumber.Var => 0x57,
        FunctionNumber.Stdev => 0x58,
        FunctionNumber.Irr => 0x59,
        FunctionNumber.Hlookup => 0x5A,
        FunctionNumber.Dsum => 0x5B,
        FunctionNumber.Daverage => 0x5C,
        FunctionNumber.Dcount => 0x5D,
        FunctionNumber.Dmin => 0x5E,
        FunctionNumber.Dmax => 0x5F,
        FunctionNumber.Dvar => 0x60,
        FunctionNumber.Dstdev => 0x61,
        FunctionNumber.Row or FunctionNumber.Column => 0,
        _ => null,
    };

    /// <summary>
    /// A cell or area: rows as Excel's row words (bit 15 a relative row, bit 14 a relative column, spec §15.2) and
    /// absolute columns.
    /// </summary>
    internal readonly record struct Area(ushort FirstRowWord, ushort LastRowWord, byte FirstColumn, byte LastColumn)
    {
        public Area(ushort rowWord, byte column)
            : this(rowWord, rowWord, column, column)
        {
        }

        public bool IsCell => FirstRowWord == LastRowWord && FirstColumn == LastColumn;

        public bool IsRelative => ((FirstRowWord | LastRowWord) & RowWord.Flags) != 0;

        // A name's area: a definition that is one 2C or 2D token (spec §11), its relative parts offsets from the cell
        // at `row`, `column`, in order.
        public static Area ReadDefinition(byte code, ReadOnlySpan<byte> data, int row, int column)
        {
            var area = (Token)code == Token.NameReference
                ? new Area(BinaryPrimitives.ReadUInt16BigEndian(data), data[2])
                : new Area(BinaryPrimitives.ReadUInt16BigEndian(data), BinaryPrimitives.ReadUInt16BigEndian(data[2..]), data[4], data[5]);
            var (firstRow, firstColumn) = RowWord.Move(area.FirstRowWord, area.FirstColumn, row, column);
            var (lastRow, lastColumn) = RowWord.Move(area.LastRowWord, area.LastColumn, row, column);
            if (RowWord.Row(firstRow) > RowWord.Row(lastRow))
            {
                (firstRow, lastRow) = (lastRow, firstRow);
            }

            if (firstColumn > lastColumn)
            {
                (firstColumn, lastColumn) = (lastColumn, firstColumn);
            }

            return new Area(firstRow, lastRow, firstColumn, lastColumn);
        }

        public static bool TryReadDefinition(ReadOnlySpan<byte> definition, out Area area)
        {
            area = default;
            if (definition.IsEmpty)
            {
                return false;
            }

            byte code = FormulaTokens.Normalize(definition[0]);
            int length = (Token)code switch { Token.NameReference => 4, Token.NameArea => 7, _ => 0 };
            if (length == 0 || definition.Length != length)
            {
                return false;
            }

            area = ReadDefinition(code, definition[1..], 0, 0);
            return true;
        }

        /// <summary>Writes the area as Lotus's first column, first row, last column and last row, for a name.</summary>
        public void Write(Span<byte> destination)
        {
            WriteFirst(destination, 0, 0);
            WriteLast(destination[4..], 0, 0);
        }

        public void WriteFirst(Span<byte> destination, int row, int column) => Write(destination, FirstRowWord, FirstColumn, row, column);

        public void WriteLast(Span<byte> destination, int row, int column) => Write(destination, LastRowWord, LastColumn, row, column);

        // Lotus's column and row words: absolute, or with bit 15 set the offset from the formula's cell in bits 13–0.
        private static void Write(Span<byte> destination, ushort rowWord, byte column, int atRow, int atColumn)
        {
            int row = RowWord.Row(rowWord);
            BinaryPrimitives.WriteUInt16LittleEndian(destination, RowWord.IsColumnRelative(rowWord) ? Offset(column - atColumn) : column);
            BinaryPrimitives.WriteUInt16LittleEndian(destination[2..], RowWord.IsRowRelative(rowWord) ? Offset(row - atRow) : (ushort)row);
        }

        private static ushort Offset(int offset) => (ushort)(LotusRelative | (offset & RowWord.RowMask));

        private const ushort LotusRelative = 0x8000;
    }

    /// <summary>Reads a name's definition as one cell or area, as Lotus's names and query ranges need.</summary>
    public static bool TryReadDefinitionArea(ReadOnlySpan<byte> definition, out Area area) => Area.TryReadDefinition(definition, out area);
}
