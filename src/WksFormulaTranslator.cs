using System.Buffers.Binary;

using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// Translates Excel formulas into Lotus 1-2-3's reverse-Polish formula bytes, as Excel 1.00's WKS export does
/// (docs/Wks.md). Each operand on the stack is a run of bytes in one buffer, in stack order, so combining operands is
/// appending an operator and reordering arguments is moving runs. A formula Lotus cannot express is refused.
/// </summary>
internal sealed class FormulaTranslator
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
        MissingArgument = 0x16,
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
        FunctionHigh = 0x39,          // Excel 1.5: functions numbered from 256
        FunctionVarArgsHigh = 0x3A,
    }

    // Excel 1.5's function tokens add 256 to their byte.
    private const int HighFunctions = 256;

    // The count byte of a call with a variable number of arguments; Excel 1.5 sets bit 7 for a command's dialog form.
    private const byte ArgumentCountMask = 0x7F;

    // What Excel 1.5's @YEAR is given, as Lotus counts years from 1900: a + 1900 after it.
    private const short LotusYearBase = 1900;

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
    // operator or function taking it is put in parentheses. Any other code binds loosest as an operator and tightest as
    // an operand.
    private static ReadOnlySpan<byte> Precedences => [6, 4, 4, 5, 5, 7, 3, 3, 3, 3, 3, 3, 1, 1, 2, 6];
    private const byte FirstOperatorCode = 0x08;
    private const byte Tightest = 23, Loosest = 1;

    // An operand whose negation or + 1 was taken off has no byte to bind by: Excel 1.00 reads the byte at address 0 of
    // its memory, which binds as a comparison does.
    private const int Cleared = -1;
    private const byte ClearedPrecedence = 3;

    // Excel's capacity: a formula is refused once it reaches 246 bytes, or 40 operands are waiting.
    private const int MaxLength = 246;
    private const int MaxOperands = 40;

    // The value Excel gives IRR's guess when it is left out: Lotus's ERR in Excel 1.00 to 1.04, 0.1 (Excel's own
    // default) in 1.5.
    private const double MissingGuess = double.PositiveInfinity, MissingGuess15 = 0.1;

    // An operand on the stack: a run of bytes from Start to the next operand's start, and the byte its precedence is
    // read from when an operator or function takes it, which is where the token that made it began. Excel keeps that
    // position rather than the precedence, so moving, folding or parenthesising the bytes before it changes what it
    // binds as.
    private struct Operand
    {
        public int Start;
        public int Mark;
        public int TopMark;      // the mark of the last operand it took, to find a + 1
        public bool TopIsLeaf;   // whether that operand was a constant or reference
    }

    private readonly ExcelDocument _document;
    private readonly bool _excel15;
    private readonly Operand[] _operands = new Operand[MaxOperands + 8];
    private readonly List<int> _expanding = [];

    // Excel translates every formula into the same buffer, so a byte past a formula's end is left over from the
    // formulas before it; a function whose arguments shrank reads its precedence from there.
    private byte[] _code = new byte[512];
    private int _length;
    private int _count;
    private int _row, _column;
    // The formula's fix-up words, in a buffer kept from formula to formula.
    private ushort[] _fixups = new ushort[16];
    private int _fixupCount;
    private int _nextFixup;
    private bool _endedWithArea;

    public FormulaTranslator(ExcelDocument document, ExcelVersion version = ExcelVersion.Excel100)
    {
        _document = document;
        _excel15 = version >= ExcelVersion.Excel150;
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
        _fixupCount = 0;
        foreach (ushort word in formula.FixupWords)
        {
            if (_fixupCount == _fixups.Length)
            {
                Array.Resize(ref _fixups, _fixups.Length * 2);
            }

            _fixups[_fixupCount++] = word;
        }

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

        Write([Return]);
        code = _code.AsSpan(0, _length);
        return true;
    }

    private bool TranslateExpression(ReadOnlySpan<byte> expression, bool definition, bool valueContext)
    {
        int skipTo = 0;
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            if (token.Offset < skipTo)
            {
                continue;
            }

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
                Token.FunctionVarArgs => Function((FunctionNumber)data[1], data[0] & ArgumentCountMask, variable: true),
                Token.FunctionHigh when _excel15 => Function((FunctionNumber)(HighFunctions + data[0]),
                    ExcelFunctions.Get(HighFunctions + data[0])?.MinArguments ?? 0, variable: false),
                Token.FunctionVarArgsHigh when _excel15 => Function((FunctionNumber)(HighFunctions + data[1]), data[0] & ArgumentCountMask, variable: true),
                Token.MissingArgument when _excel15 => Constant((short)0),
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

            if (_excel15 && (Token)token.Code == Token.Function && (FunctionNumber)data[0] == FunctionNumber.Year)
            {
                // Lotus's @YEAR counts from 1900: Excel 1.5 adds 1900, or takes off a - 1900 that follows.
                int next = token.Offset + token.Length;
                if (SubtractsYearBase(expression[next..]))
                {
                    skipTo = next + SubtractYearBaseLength;
                }
                else if (!Adjust(0, Adjustment.AddYearBase))
                {
                    return false;
                }
            }
        }

        return true;
    }

    // An integer token holding 1900, then subtraction: Excel 1.5 looks for these bytes after YEAR's token.
    private const int SubtractYearBaseLength = 4;

    private static bool SubtractsYearBase(ReadOnlySpan<byte> rest)
        => rest.Length >= SubtractYearBaseLength && rest[0] == (byte)Token.Integer
            && BinaryPrimitives.ReadInt16BigEndian(rest[1..]) == LotusYearBase && rest[3] == (byte)Token.Subtract;

    private int NextFixup() => _nextFixup < _fixupCount ? _fixups[_nextFixup++] : 0;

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
            return Leaf(bytes[..5]);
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
        return Leaf(bytes);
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
        return Leaf(bytes);
    }

    // A constant or reference: an operand that binds by its own first byte.
    private bool Leaf(ReadOnlySpan<byte> bytes)
    {
        int start = _length;
        Write(bytes);
        Combine(keep: 0, count: 0, start);
        return true;
    }

    // An operator, unless the formula holds too few operands for it, as some of Multiplan's damaged formulas do: the
    // cell is then written as its value.
    private bool Operator(byte code, int operands)
    {
        if (_count < operands)
        {
            return false;
        }

        int mark = _length;
        Write([code]);
        Combine(keep: 0, operands, mark);
        return true;
    }

    private bool Function(FunctionNumber number, int argumentCount, bool variable)
    {
        if (LotusFunction(number, _excel15) is not byte code || _count < argumentCount)
        {
            return false;
        }

        if (_excel15)
        {
            // LOG of one argument is @LOG; with a base Lotus has nothing.
            if (number == FunctionNumber.Log)
            {
                if (argumentCount != 1)
                {
                    return false;
                }

                variable = false;
            }
        }

        // Where the function's token began: the byte there, once its arguments are moved and folded, decides how
        // tightly it binds.
        int mark = _length;
        switch (number)
        {
            case FunctionNumber.Row or FunctionNumber.Column:
                // The formula's own row or column, as a constant.
                return argumentCount == 0 && Constant((short)((number == FunctionNumber.Row ? _row : _column) + 1));
            case FunctionNumber.And or FunctionNumber.Or:
                if (!Chain(code, argumentCount))
                {
                    return false;
                }

                argumentCount = 2;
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
                    Constant(_excel15 ? MissingGuess15 : MissingGuess);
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
                or FunctionNumber.Dmax or FunctionNumber.Dstdev or FunctionNumber.Dvar
                or FunctionNumber.Dcounta or FunctionNumber.Dstdevp or FunctionNumber.Dvarp:
                // The field, counted from 0.
                Adjust(1, Adjustment.Decrement);
                break;
        }

        Write(variable ? [code, (byte)argumentCount] : [code]);
        Combine(keep: 0, argumentCount, mark);
        return true;
    }

    // Lotus's #AND# and #OR# take two operands, and no range: a, b, c is a b op c op. Excel puts each operator before
    // the next argument but one, at the start the stack held for it before the last combination moved the arguments
    // down: from the fourth argument on that is the argument after it, or a start that no longer counts the operators
    // put in since.
    private bool Chain(byte code, int argumentCount)
    {
        if (argumentCount < 2)
        {
            return false;
        }

        for (int i = _count - argumentCount; i < _count; i++)
        {
            if (IsLeaf(i) && _code[_operands[i].Start] == LotusRange)
            {
                return false;
            }
        }

        int slot = _count - argumentCount + 2;
        for (int remaining = argumentCount; remaining > 2; remaining--, slot++)
        {
            if (_excel15)
            {
                // Excel 1.5 finds the next argument from the top of the stack each time.
                slot = _count - remaining + 2;
            }

            int at = _operands[slot].Start;
            Insert(at, [code]);
            Shift(slot, _count - 1, 1);
            Combine(keep: remaining - 2, count: 2, at);
        }

        return true;
    }

    private bool IsLeaf(int index) => _operands[index].Start == _operands[index].Mark;

    // Whether the operand `depth` from the top is a reference, as Lotus's range arguments need: a cell, or anything
    // that starts with a range.
    private bool IsReference(int depth)
    {
        if (depth >= _count)
        {
            return false;
        }

        int index = _count - 1 - depth;
        byte first = _code[_operands[index].Start];
        return (IsLeaf(index) && first == LotusCell) || first == LotusRange;
    }

    private enum Adjustment : byte
    {
        Negate,
        Decrement,
        Percent,
        AddYearBase,
    }

    // Negates the operand `depth` from the top, takes 1 from it or divides it by 100. A negation or + 1 that made the
    // operand is taken off, leaving it with no byte to bind by, and a constant is changed in place; anything else gets
    // 08, or 05 0100 0A, after it.
    private bool Adjust(int depth, Adjustment adjustment)
    {
        if (depth >= _count)
        {
            return false;
        }

        int index = _count - 1 - depth;
        ref var operand = ref _operands[index];
        int end = End(index);
        if (adjustment is Adjustment.Negate or Adjustment.Decrement && operand.Mark != Cleared)
        {
            if (!IsLeaf(index))
            {
                int undone = adjustment switch
                {
                    Adjustment.Negate when _code[operand.Mark] == LotusNegate => 1,
                    Adjustment.Decrement when _code[operand.Mark] == LotusAdd && operand.TopIsLeaf && IsIntegerOne(operand.TopMark) => 4,
                    _ => 0,
                };

                if (undone > 0)
                {
                    Remove(end - undone, undone);
                    operand.Mark = Cleared;
                    Shift(index + 1, _count - 1, -undone);
                    return true;
                }
            }
            else if (_code[operand.Start] == LotusInteger)
            {
                FoldConstant(index, adjustment);
                return true;
            }
            else if (_excel15 && _code[operand.Start] == LotusNumber)
            {
                FoldNumber(index, adjustment);
                return true;
            }
        }

        if (adjustment == Adjustment.Negate)
        {
            Insert(end, [LotusNegate]);
            Combine(keep: depth, count: 1, end);
            Shift(index + 1, _count - 1, 1);
            return true;
        }

        // The constant becomes an operand above this one, then the operator takes both.
        Span<byte> bytes = [LotusInteger, 0, 0, 0];
        (short constant, bytes[3]) = adjustment switch
        {
            Adjustment.Percent => ((short)100, LotusDivide),
            Adjustment.AddYearBase => (LotusYearBase, LotusAdd),
            _ => ((short)1, LotusSubtract),
        };
        BinaryPrimitives.WriteInt16LittleEndian(bytes[1..], constant);
        Insert(end, bytes);
        Combine(keep: depth, count: 0, end);
        Combine(keep: depth, count: 2, end + 3);
        Shift(index + 1, _count - 1, 4);
        return true;
    }

    // Negates a constant or takes 1 from it in place, as a double when it no longer fits a word.
    private void FoldConstant(int index, Adjustment adjustment)
    {
        int start = _operands[index].Start;
        int value = BinaryPrimitives.ReadInt16LittleEndian(_code.AsSpan(start + 1));
        value = adjustment == Adjustment.Negate ? -value : value - 1;
        if (value is >= short.MinValue and <= short.MaxValue)
        {
            BinaryPrimitives.WriteInt16LittleEndian(_code.AsSpan(start + 1), (short)value);
            return;
        }

        const int Growth = 6;
        Insert(start + 3, stackalloc byte[Growth]);
        _code[start] = LotusNumber;
        BinaryPrimitives.WriteDoubleLittleEndian(_code.AsSpan(start + 1), value);
        Shift(index + 1, _count - 1, Growth);
    }

    // Excel 1.5 also negates a number constant or takes 1 from it in place, writing it as a whole number when it
    // becomes one that fits a word.
    private void FoldNumber(int index, Adjustment adjustment)
    {
        int start = _operands[index].Start;
        double value = BinaryPrimitives.ReadDoubleLittleEndian(_code.AsSpan(start + 1));
        value = adjustment == Adjustment.Negate ? -value : value - 1;
        if (WksWriter.TryGetInteger(value, out short integer))
        {
            const int Shrink = 6;
            Remove(start + 3, Shrink);
            _code[start] = LotusInteger;
            BinaryPrimitives.WriteInt16LittleEndian(_code.AsSpan(start + 1), integer);
            Shift(index + 1, _count - 1, -Shrink);
            return;
        }

        BinaryPrimitives.WriteDoubleLittleEndian(_code.AsSpan(start + 1), value);
    }

    private bool IsIntegerOne(int at) => at >= 0 && _code[at] == LotusInteger && _code[at + 1] == 1 && _code[at + 2] == 0;

    // Applies the operator or function whose code was written at the end to `count` operands below the top `keep`.
    // Each operand that binds less tightly than the byte at `mark` gets parentheses after it, the top operand's going at
    // `mark` itself; the result binds by the byte after the last parenthesis put in, or by `mark`. With no operands,
    // pushes the constant or reference at `mark`.
    private void Combine(int keep, int count, int mark)
    {
        int top = _count - 1 - keep;
        int lowest = top - count + 1;
        byte binding = OperatorPrecedence(_code[mark]);
        int topMark = count > 0 ? _operands[top].Mark : Cleared;
        bool topIsLeaf = count > 0 && IsLeaf(top);
        int inserted = 0;
        for (int i = top; i >= lowest; i--)
        {
            if (OperandPrecedence(_operands[i].Mark) < binding)
            {
                int at = i == _count - 1 ? mark : _operands[i + 1].Start;
                Insert(at, [LotusParentheses]);
                mark = at + 1;
                inserted++;
            }
        }

        int start = count > 0 ? _operands[lowest].Start : mark;
        int slot = count > 0 ? lowest : top + 1;
        Array.Copy(_operands, top + 1, _operands, slot + 1, keep);
        _count = slot + 1 + keep;
        Shift(slot + 1, _count - 1, inserted);
        _operands[slot] = new Operand { Start = start, Mark = mark, TopMark = topMark, TopIsLeaf = topIsLeaf };
    }

    // Moves the operand `from` from the top so that it is `to` from the top, its mark moving with it.
    private void Move(int from, int to)
    {
        int index = _count - 1 - from;
        var operand = _operands[index];
        int length = End(index) - operand.Start;
        Span<byte> bytes = length <= 256 ? stackalloc byte[length] : new byte[length];
        _code.AsSpan(operand.Start, length).CopyTo(bytes);
        Remove(operand.Start, length);
        Array.Copy(_operands, index + 1, _operands, index, _count - index - 1);
        _count--;
        Shift(index, _count - 1, -length);

        int target = _count - to;
        int at = to == 0 ? _length : _operands[target].Start;
        Insert(at, bytes);
        Array.Copy(_operands, target, _operands, target + 1, _count - target);
        _count++;
        int offset = at - operand.Start;
        _operands[target] = new Operand
        {
            Start = at,
            Mark = operand.Mark == Cleared ? Cleared : operand.Mark + offset,
            TopMark = operand.TopMark == Cleared ? Cleared : operand.TopMark + offset,
            TopIsLeaf = operand.TopIsLeaf,
        };
        Shift(target + 1, _count - 1, length);
    }

    private static byte OperandPrecedence(byte code)
        => code is >= FirstOperatorCode and < FirstOperatorCode + 16 ? Precedences[code - FirstOperatorCode] : Tightest;

    private byte OperandPrecedence(int mark) => mark == Cleared ? ClearedPrecedence : OperandPrecedence(_code[mark]);

    private static byte OperatorPrecedence(byte code)
        => code is >= FirstOperatorCode and < FirstOperatorCode + 16 ? Precedences[code - FirstOperatorCode] : Loosest;

    private int End(int index) => index + 1 < _count ? _operands[index + 1].Start : _length;

    // Moves the operands from `first` to `last` along by `delta` bytes.
    private void Shift(int first, int last, int delta)
    {
        for (int i = first; i <= last; i++)
        {
            ref var operand = ref _operands[i];
            operand.Start += delta;
            if (operand.Mark != Cleared)
            {
                operand.Mark += delta;
            }

            if (operand.TopMark != Cleared)
            {
                operand.TopMark += delta;
            }
        }
    }

    private void Write(ReadOnlySpan<byte> bytes) => Insert(_length, bytes);

    // Puts bytes in at a position, moving what follows along; the operands are left to the caller.
    private void Insert(int position, ReadOnlySpan<byte> bytes)
    {
        if (_length + bytes.Length + 1 > _code.Length)
        {
            Array.Resize(ref _code, Math.Max(_code.Length * 2, _length + bytes.Length + 1));
        }

        _code.AsSpan(position, _length - position).CopyTo(_code.AsSpan(position + bytes.Length));
        bytes.CopyTo(_code.AsSpan(position));
        _length += bytes.Length;
    }

    // Takes bytes out, leaving those past the new end as they were.
    private void Remove(int position, int length)
    {
        _code.AsSpan(position + length, _length - position - length).CopyTo(_code.AsSpan(position));
        _length -= length;
    }

    // Lotus's function codes for Excel's functions; the others have none. Excel 1.5 also writes its own functions
    // that do what a Lotus function does (Lotus's @COUNT counts what COUNTA does, @STD and @VAR are STDEVP's and VARP's).
    private static byte? LotusFunction(FunctionNumber number, bool excel15) => number switch
    {
        FunctionNumber.Counta when excel15 => LotusFunction(FunctionNumber.Count, false),
        FunctionNumber.Stdevp when excel15 => LotusFunction(FunctionNumber.Stdev, false),
        FunctionNumber.Varp when excel15 => LotusFunction(FunctionNumber.Var, false),
        FunctionNumber.Trunc when excel15 => LotusFunction(FunctionNumber.Int, false),
        FunctionNumber.Iserr when excel15 => LotusFunction(FunctionNumber.Iserror, false),
        FunctionNumber.Log when excel15 => LotusFunction(FunctionNumber.Log10, false),
        FunctionNumber.Dcounta when excel15 => LotusFunction(FunctionNumber.Dcount, false),
        FunctionNumber.Dstdevp when excel15 => LotusFunction(FunctionNumber.Dstdev, false),
        FunctionNumber.Dvarp when excel15 => LotusFunction(FunctionNumber.Dvar, false),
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
