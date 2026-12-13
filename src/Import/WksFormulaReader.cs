using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader.Import;

// Translates a Lotus 1-2-3 formula, in Lotus's reverse Polish bytes, into Excel's tokens as Excel 1.00's WKS reader does
// (docs/Import.md, "WKS formulas"). Excel builds the tokens in a buffer that keeps its bytes from one formula to the
// next, with a stack of operands that point into it: where each operand's tokens start, and the byte that made it,
// whose precedence decides whether an operator around it needs parentheses. Excel does not keep all those pointers up
// to date when it rearranges a function's arguments, and the parentheses it writes follow from the bytes they then
// point at, so this keeps the same buffer and pointers.
internal sealed class WksFormulaReader(ExcelDocument document, ExcelVersion version)
{
    // Excel's tokens (spec §15).
    private const byte Add = 0x03, Subtract = 0x04, Multiply = 0x05, Divide = 0x06, Power = 0x07, LessThan = 0x09,
        LessOrEqual = 0x0A, EqualTo = 0x0B, GreaterOrEqual = 0x0C, GreaterThan = 0x0D, NotEqual = 0x0E,
        Concatenate = 0x08, UnaryPlus = 0x12, Negate = 0x13, Percent = 0x14, Parentheses = 0x15,
        MissingArgument = 0x16, StringConstant = 0x17, Attribute = 0x19, ErrorConstant = 0x1C,
        IntegerConstant = 0x1E, NumberConstant = 0x1F, FixedCall = 0x41, VariableCall = 0x42, Name = 0x43,
        Cell = 0x44, Area = 0x45;

    // A call's token as FormulaTokens gives its code, fixed and variable, and for functions numbered 256 and up, whose
    // tokens are 0x18 further on and hold the number less 256 (spec §15.3); the count's bit 7 marks a dialog form.
    private const byte FunctionCode = 0x21, VariableFunctionCode = 0x22, HighFunctionCode = 0x39,
        HighVariableFunctionCode = 0x3A, HighCallOffset = 0x18, CountMask = 0x7F;
    private const int HighFunctions = 256;

    // The value-class tokens become reference-class ones by this much (spec §15.4); FormulaTokens gives a name token's
    // code in the reference class.
    private const byte ValueToReference = 0x20, NameCode = Name - ValueToReference;

    // Attribute flags: a volatile formula, and SUM of one argument (spec §15.2).
    private const byte VolatileAttribute = 0x01, SumAttribute = 0x10;

    // Lotus's tokens.
    private const byte LotusNumber = 0x00, LotusCell = 0x01, LotusRange = 0x02, LotusReturn = 0x03,
        LotusParentheses = 0x04, LotusInteger = 0x05, LotusString = 0x06, LotusNegate = 0x08, LotusFirstBinary = 0x09,
        LotusLastBinary = 0x13, LotusAnd = 0x14, LotusOr = 0x15, LotusUnaryPlus = 0x17, LotusConcatenate = 0x18,
        LotusError = 0x20, LotusPmt = 0x38, LotusPv = 0x39, LotusFv = 0x3A, LotusIf = 0x3B, LotusYear = 0x3E,
        LotusFind = 0x4C, LotusNpv = 0x56, LotusIrr = 0x59, LotusSum = 0x50, LotusAverage = 0x51, LotusCount = 0x52,
        LotusMin = 0x53, LotusMax = 0x54, LotusVar = 0x57, LotusStdev = 0x58, LotusRate = 0x74, LotusTerm = 0x75,
        LotusCterm = 0x76;

    // The Lotus bytes Excel 1.5 drops after @FIND (+1) and @YEAR (+1900), which its own -1 and -1900 would cancel.
    private static ReadOnlySpan<byte> PlusOne => [LotusInteger, 1, 0, 0x09];
    private static ReadOnlySpan<byte> PlusNineteenHundred => [LotusInteger, 0x6C, 0x07, 0x09];
    private const int NineteenHundred = 1900;

    // How tightly each token from Add to Percent binds, the same whether it is the operator being written or the byte
    // that made an operand. Any other byte binds loosest as an operator and tightest as an operand.
    private static ReadOnlySpan<byte> Precedences => [3, 3, 4, 4, 5, 2, 1, 1, 1, 1, 1, 1, 21, 20, 22, 9, 9, 7];
    private const int LoosestOperator = 1, TightestOperand = 23;

    // The limits checked before each Lotus token: operands waiting, bytes written and functions nested.
    private const int MaxOperands = 20, MaxExpression = 255, MaxNesting = 8;

    // The tokens start at Output. The bytes before it stand for the memory a pointer Excel has cleared reads, whose
    // content is not known (taken as 0). The buffer runs past the limit, as a token is written before it is checked.
    private const int Output = 64, BufferLength = Output + 320;
    private const int Unknown = -1;

    private const int NameOperandLength = 7;
    private const ushort RowWordMask = 0x3FFF, NoColumn = 0xFFFF;

    private readonly byte[] _memory = new byte[BufferLength];
    private readonly Entry[] _stack = new Entry[MaxOperands + 12];
    private readonly List<(ExcelRange Area, int Index)> _names = [];
    private readonly bool _excel15 = version >= ExcelVersion.Excel150;
    private int _top, _end;

    // The mask relative rows wrap with: 2,048 rows in a 1-2-3 release 1A file, 8,192 in any other.
    public ushort RowMask { get; set; } = 0x1FFF;

    // An operand: where its tokens start, the byte that made it (0 once Excel clears it), the byte that made its
    // operator's last operand and whether that operand was a single token (both Unknown where Excel leaves them over
    // from memory), and how deeply functions nest in it.
    private record struct Entry(int Start, int MadeBy, int Last, int Single, int Depth)
    {
        public readonly Entry Moved(int distance) => this with
        {
            Start = Start + distance,
            MadeBy = MadeBy + distance,
            Last = Last == Unknown ? Unknown : Last + distance,
        };
    }

    // A range name formulas write for its area (NAME records): the last defined is found first.
    public void AddName(ExcelRange area, int index) => _names.Add((area, index));

    // A Lotus number: ERR (+∞) and a negative NaN are #VALUE!, NA (−∞) #N/A, and a positive NaN nothing.
    public static ExcelValue? ReadNumber(ReadOnlySpan<byte> data)
    {
        long bits = BinaryPrimitives.ReadInt64LittleEndian(data);
        double value = BitConverter.Int64BitsToDouble(bits);
        if (double.IsPositiveInfinity(value))
        {
            return ExcelValue.FromError(ExcelError.Value);
        }

        if (double.IsNegativeInfinity(value))
        {
            return ExcelValue.FromError(ExcelError.NotAvailable);
        }

        if (double.IsNaN(value))
        {
            return bits < 0 ? ExcelValue.FromError(ExcelError.Value) : (ExcelValue?)null;
        }

        return ExcelValue.FromNumber(value);
    }

    public ExcelFormula? TryTranslate(ReadOnlySpan<byte> lotus, ExcelCellAddress cell)
    {
        _top = 0;
        _end = Output;
        _stack[0] = new Entry(Unknown, Unknown, Unknown, Unknown, 0);
        bool volatileCall = false;
        int at = 0;
        while (true)
        {
            if (_top > MaxOperands || _end > Output && _top <= 0 || _end > Output + MaxExpression
                || _stack[_top].Depth > MaxNesting || at >= lotus.Length)
            {
                return null;
            }

            int before = _end;
            byte token = lotus[at++];
            switch (token)
            {
                case LotusNumber:
                    // ERR, NA and NaN fail the formula, which then keeps the value Lotus saved (`W Constants`, `W Irr`).
                    if (lotus.Length - at < sizeof(double))
                    {
                        return null;
                    }

                    double number = BinaryPrimitives.ReadDoubleLittleEndian(lotus[at..]);
                    if (double.IsFinite(number))
                    {
                        _end = WriteNumber(_end, number);
                    }
                    else if (_excel15 && ReadNumber(lotus[at..]) is { Kind: ExcelValueKind.Error } error)
                    {
                        // Excel 1.5: ERR and a negative NaN are #VALUE!, NA #N/A (`W Err Constant`, `W Constants`).
                        _end = WriteError(_end, error.Error);
                    }
                    else
                    {
                        return null;
                    }

                    at += sizeof(double);
                    Merge(0, 0, before, null);
                    break;
                case LotusString when _excel15:
                    // Excel 1.5: a text constant, its NUL-ended bytes (`W String Formula 1.5`).
                    int nul = lotus[at..].IndexOf((byte)0);
                    if (nul < 0 || nul > byte.MaxValue)
                    {
                        return null;
                    }

                    _memory[_end] = StringConstant;
                    _memory[_end + 1] = (byte)nul;
                    lotus.Slice(at, nul).CopyTo(_memory.AsSpan(_end + 2));
                    _end += 2 + nul;
                    at += nul + 1;
                    Merge(0, 0, before, null);
                    break;
                case LotusInteger:
                    if (lotus.Length - at < sizeof(short))
                    {
                        return null;
                    }

                    short integer = BinaryPrimitives.ReadInt16LittleEndian(lotus[at..]);
                    at += sizeof(short);
                    _end = integer < 0 ? WriteDouble(_end, integer) : WriteInteger(_end, (ushort)integer);
                    Merge(0, 0, before, null);
                    break;
                case LotusCell:
                    if (_excel15 && lotus.Length - at >= 4 && BinaryPrimitives.ReadUInt16LittleEndian(lotus[at..]) == NoColumn)
                    {
                        // Excel 1.5: a cell whose column word is FFFF is #VALUE! (`W Err Constant`).
                        at += 4;
                        _end = WriteError(_end, ExcelError.Value);
                        Merge(0, 0, before, null);
                        break;
                    }

                    if (!TryCorner(lotus, ref at, cell, out ushort rowWord, out byte column))
                    {
                        return null;
                    }

                    int row = rowWord & RowWordMask;
                    if (!TryWriteName(new ExcelRange(row, column, row, column)))
                    {
                        _memory[_end] = Cell;
                        BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(_end + 1), rowWord);
                        _memory[_end + 3] = column;
                        _end += 4;
                    }

                    Merge(0, 0, before, null);
                    break;
                case LotusRange:
                    if (!TryRange(lotus, ref at, cell))
                    {
                        return null;
                    }

                    Merge(0, 0, before, null);
                    break;
                case LotusError:
                    _end = WriteError(_end, ExcelError.Value);
                    Merge(0, 0, before, null);
                    break;
                case LotusReturn:
                    return at == lotus.Length && _top == 1 ? Finish(volatileCall) : null;
                case >= LotusFirstBinary and <= LotusLastBinary:
                case LotusConcatenate when _excel15:
                    if (_top < 2)
                    {
                        return null;
                    }

                    _memory[_end++] = BinaryOperator(token);
                    Merge(0, 2, before, null);
                    break;
                case LotusParentheses or LotusNegate or LotusUnaryPlus:
                    if (_top < 1)
                    {
                        return null;
                    }

                    _memory[_end++] = token switch
                    {
                        LotusParentheses => Parentheses,
                        LotusNegate => Negate,
                        _ => UnaryPlus,
                    };
                    Merge(0, 1, before, null);
                    break;
                default:
                    if (!TryFunction(token, lotus, ref at, before, ref volatileCall))
                    {
                        return null;
                    }

                    break;
            }
        }
    }

    // The tokens with the volatile attribute in front, and each name token's index moved to the fix-ups.
    private ExcelFormula Finish(bool volatileCall)
    {
        RestoreParentheses();
        int length = _end - Output;
        if (volatileCall && length > 0)
        {
            if (_memory[Output] == Attribute)
            {
                _memory[Output + 1] |= VolatileAttribute;
            }
            else
            {
                // The tokens move along three bytes and the attribute is written over the first two, so its data byte
                // is the formula's own third byte.
                _memory.AsSpan(Output, length).CopyTo(_memory.AsSpan(Output + 3));
                _memory[Output] = Attribute;
                _memory[Output + 1] = VolatileAttribute;
                length += 3;
            }
        }

        Span<byte> expression = stackalloc byte[length];
        _memory.AsSpan(Output, length).CopyTo(expression);
        Span<byte> fixups = stackalloc byte[length];
        int fixupLength = 0;
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            if (token.Code == NameCode)
            {
                expression.Slice(token.Offset + 1, 2).CopyTo(fixups[fixupLength..]);
                expression.Slice(token.Offset + 1, NameOperandLength).Clear();
                fixupLength += 2;
            }
        }

        var formula = ExcelFormula.FromCompiled(expression, fixups[..fixupLength]);
        return _excel15 && CallsReferenceFunction(expression) ? Recompile(formula) : formula;
    }

    // Excel 1.5 compiles a formula calling a function that can give a reference (IF, CHOOSE, INDEX) again from its text,
    // so it gets the compiler's attributes (`W If Jumps`), compiled as an array formula's is, so its value operands are
    // array-class (`WKS Precedence`: IF(A1,…) over text in A1 is then #VALUE!); the translation stands when the text
    // does not compile.
    private ExcelFormula Recompile(ExcelFormula formula)
    {
        const int MaxText = 1023;
        string text = formula.ToText(document);
        if (text.Length - 1 > MaxText)
        {
            return formula;
        }

        try
        {
            return ExcelFormula.ParseArrayFormula(text, document, version, ExcelLanguage.English);
        }
        catch (ExcelFormulaSyntaxException)
        {
            return formula;
        }
    }

    private bool CallsReferenceFunction(ReadOnlySpan<byte> expression)
    {
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            int number = token.Code switch
            {
                FunctionCode => expression[token.Offset + 1],
                VariableFunctionCode => expression[token.Offset + 2],
                HighFunctionCode => expression[token.Offset + 1] + HighFunctions,
                HighVariableFunctionCode => expression[token.Offset + 2] + HighFunctions,
                _ => -1,
            };
            if (number >= 0 && ExcelFunctions.Get(number, version) is { } function
                && (function.ReturnType & ExcelValueTypes.Reference) != 0)
            {
                return true;
            }
        }

        return false;
    }

    // Excel's stale pointers can leave out a parenthesis the tokens need, so the formula shows as something it does not
    // calculate: Lotus's ((A1+B1)*(C1+D1))^2 shows as =($A$1+$B$1)*($C$1+$D$1)^2 (docs/ExcelBugs.md). Excel's bug is
    // not kept: every operand that binds less tightly than its operator, or as tightly on an operator's right, gets
    // the parenthesis its text needs, so the formula reads as it calculates. Excel's harmless extra parentheses stay.
    private void RestoreParentheses()
    {
        const int MaxDepth = 64;
        Span<(int Start, int Binding)> stack = stackalloc (int, int)[MaxDepth];
        int depth = 0, at = Output;
        while (at < _end)
        {
            var tokens = FormulaTokens.Enumerate(_memory.AsSpan(at, _end - at));
            if (!tokens.MoveNext())
            {
                return;
            }

            var token = tokens.Current;
            int length = token.Length, operands, binding = TightestOperand;
            switch (token.Code)
            {
                case >= Add and <= NotEqual:
                    operands = 2;
                    binding = Precedences[token.Code - Add];
                    break;
                case UnaryPlus or Negate or Percent:
                    operands = 1;
                    binding = Precedences[token.Code - Add];
                    break;
                case Parentheses:
                    operands = 1;
                    break;
                case Attribute:
                    operands = (_memory[at + 1] & SumAttribute) != 0 ? 1 : 0;
                    if (operands == 0)
                    {
                        at += length;
                        continue;
                    }

                    break;
                case FunctionCode or HighFunctionCode:
                    int number = _memory[at + 1] + (token.Code == HighFunctionCode ? HighFunctions : 0);
                    operands = ExcelFunctions.Get(number, version)?.MinArguments ?? 0;
                    break;
                case VariableFunctionCode or HighVariableFunctionCode:
                    operands = _memory[at + 1] & CountMask;
                    break;
                default:
                    operands = 0;
                    break;
            }

            if (operands > depth || depth == MaxDepth)
            {
                return;
            }

            if (binding != TightestOperand)
            {
                // The right operand first, which ends at the operator, then the left, which ends where the right starts.
                for (int i = 0; i < operands; i++)
                {
                    var (start, inner) = stack[depth - 1 - i];
                    bool right = operands == 2 && i == 0;
                    if ((inner < binding || right && inner == binding) && _end < BufferLength)
                    {
                        int end = i == 0 ? at : stack[depth - i].Start;
                        _end = Move(end, end + 1, _end - end);
                        _memory[end] = Parentheses;
                        at++;
                    }
                }
            }

            int first = operands == 0 ? at : stack[depth - operands].Start;
            depth -= operands;
            stack[depth++] = (first, binding);
            at += length;
        }
    }

    private byte Read(int address) => (uint)address < BufferLength ? _memory[address] : (byte)0;

    private static int Precedence(byte token, bool operand) => token is >= Add and <= Percent
        ? Precedences[token - Add]
        : operand ? TightestOperand : LoosestOperator;

    // Moves count bytes from source to target, as memmove does, and gives the end of the bytes moved.
    private int Move(int source, int target, int count)
    {
        if (count > 0)
        {
            _memory.AsSpan(source, count).CopyTo(_memory.AsSpan(target));
        }

        return target + count;
    }

    private void Shift(int first, int last, int distance)
    {
        for (int i = first; i <= last; i++)
        {
            _stack[i] = _stack[i].Moved(distance);
        }
    }

    // Combines the top operands with the operator just written at op. Each operand, from the top down, whose making
    // byte binds less tightly than op gets parentheses after it, and op then stands one past them, so the operands
    // below are compared with whatever byte is there and the result is made by it. A function's argument that is a
    // single reference or name in a place that takes references is made reference-class. The kept entries above the
    // operands stay above the result.
    private void Merge(int kept, int count, int op, ExcelFunction? function)
    {
        int top = _top, entry = top - kept, end = _end, depth = 0, parentheses = 0;
        int last = Unknown, single = Unknown, start = op;
        int operatorPrecedence = Precedence(Read(op), operand: false);
        if (count > 0)
        {
            last = _stack[entry].MadeBy;
            single = _stack[entry].Start == _stack[entry].MadeBy ? 1 : 0;
            while (count > 0)
            {
                count--;
                ref var operand = ref _stack[entry];
                if (Precedence(Read(operand.MadeBy), operand: true) < operatorPrecedence)
                {
                    int at = entry == top ? op : _stack[entry + 1].Start;
                    end = Move(at, at + 1, end - at);
                    _memory[at] = Parentheses;
                    op = at + 1;
                    parentheses++;
                }
                else if (function is not null && operand.Start == operand.MadeBy
                    && (function.GetArgumentType(count == 0 ? 0 : 1) & ExcelValueTypes.Reference) != 0
                    && Read(operand.MadeBy) is Name or Cell or Area)
                {
                    _memory[operand.MadeBy] -= ValueToReference;
                }

                depth = Math.Max(depth, operand.Depth);
                entry--;
            }

            start = _stack[entry + 1].Start;
        }

        entry++;
        Array.Copy(_stack, top - kept + 1, _stack, entry + 1, kept);
        _top = entry + kept;
        Shift(entry + 1, _top, parentheses);
        _stack[entry] = new Entry(start, op, last, single, depth + (function is null ? 0 : 1));
        _end = end;
    }

    // Negates the operand distance entries below the top, or adds 1 to it: a constant is worked out, a negation or a
    // "- 1" taken off (and the byte that made the operand cleared), or else the operator appended.
    private bool TryFix(int distance, bool negate)
    {
        if (_top < distance + 1)
        {
            return false;
        }

        int end = _end, change = 0, index = _top - distance;
        int after = index == _top ? _end : _stack[index + 1].Start;
        ref var operand = ref _stack[index];
        int start = operand.Start;
        bool done = false;
        if (operand.MadeBy != 0 && start != operand.MadeBy)
        {
            if (Read(operand.MadeBy) == (negate ? Negate : Subtract))
            {
                bool minusOne = negate || operand.Last is not (Unknown or 0) && operand.Single is not (Unknown or 0)
                    && Read(operand.Last) == IntegerConstant && Read(operand.Last + 1) == 0 && Read(operand.Last + 2) == 1;
                if (minusOne)
                {
                    change = negate ? -1 : -4;
                    end = Move(after, after + change, end - after);
                    operand.MadeBy = 0;
                    done = true;
                }
            }
        }
        else if (operand.MadeBy != 0)
        {
            int value = start + 1;
            double? number = null;
            if (_memory[start] == IntegerConstant)
            {
                int integer = BinaryPrimitives.ReadUInt16BigEndian(_memory.AsSpan(value));
                if (!negate && integer != ushort.MaxValue)
                {
                    BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(value), (ushort)(integer + 1));
                    done = true;
                }
                else
                {
                    // Widened to a number constant first.
                    number = integer;
                    change = sizeof(double) - sizeof(ushort);
                    end = Move(after, after + change, end - after);
                    after += change;
                }
            }
            else if (_memory[start] == NumberConstant)
            {
                number = BinaryPrimitives.ReadDoubleBigEndian(_memory.AsSpan(value));
            }

            if (number is { } result)
            {
                int shrink = WriteNumber(start, negate ? -result : result + 1) - value - sizeof(double);
                if (shrink != 0)
                {
                    end = Move(after, after + shrink, end - after);
                    change += shrink;
                }

                done = true;
            }
        }

        if (!done)
        {
            change = negate ? 1 : 4;
            end = Move(after, after + change, end - after);
            _end = end;
            if (!negate)
            {
                WriteInteger(after, 1);
                after += 3;
                Merge(distance, 0, after - 3, null);
            }

            _memory[after] = negate ? Negate : Add;
            Merge(distance, negate ? 1 : 2, after, null);
            end = _end;
        }

        Shift(index + 1, _top, change);
        _end = end;
        return true;
    }

    // Moves the argument from entries below the top to to entries below the top, its tokens and its entry with it.
    private bool TryMoveArgument(int from, int to)
    {
        if (Math.Max(from, to) + 1 > _top)
        {
            return false;
        }

        // Taken out.
        int end = _end, index = _top - from;
        int next = from == 0 ? end : _stack[index + 1].Start;
        int start = _stack[index].Start, length = next - start;
        Span<byte> tokens = stackalloc byte[length];
        _memory.AsSpan(start, length).CopyTo(tokens);
        var moved = _stack[index].Moved(-start);
        end = Move(next, start, end - next);
        Array.Copy(_stack, index + 1, _stack, index, from);
        int top = index + from - 1;
        Shift(index, top, -length);

        // Put back.
        int place = top - to + 1;
        int at = to == 0 ? end : _stack[place].Start;
        end = Move(at, at + length, end - at);
        Array.Copy(_stack, place, _stack, place + 1, to);
        tokens.CopyTo(_memory.AsSpan(at));
        _stack[place] = moved.Moved(at);
        _top = place + to;
        Shift(place + 1, _top, length);
        _end = end;
        return true;
    }

    // A whole number from 0 to 65,535 as an integer constant, any other as a number constant.
    private int WriteNumber(int at, double value) => value == Math.Floor(value) && value is >= 0 and <= ushort.MaxValue
        ? WriteInteger(at, (ushort)value)
        : WriteDouble(at, value);

    private int WriteError(int at, ExcelError error)
    {
        _memory[at] = ErrorConstant;
        _memory[at + 1] = (byte)error;
        return at + 2;
    }

    private int WriteInteger(int at, ushort value)
    {
        _memory[at] = IntegerConstant;
        BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(at + 1), value);
        return at + 1 + sizeof(ushort);
    }

    private int WriteDouble(int at, double value)
    {
        _memory[at] = NumberConstant;
        BinaryPrimitives.WriteDoubleBigEndian(_memory.AsSpan(at + 1), value);
        return at + 1 + sizeof(double);
    }

    // A formula's reference: a column word then a row word, a word with bit 15 set an offset from the formula's cell
    // that wraps at 256 columns and the file's rows. Excel 1.00 takes an absolute row as it is, bits 14 and 15 and all;
    // Excel 1.5 wraps it as it wraps the rows of cell records (`W Ref Row 16384` is $A$1).
    private bool TryCorner(ReadOnlySpan<byte> lotus, ref int at, ExcelCellAddress cell, out ushort rowWord, out byte column)
    {
        const ushort Relative = 0x8000, RelativeRow = 0x8000, RelativeColumn = 0x4000;
        rowWord = 0;
        column = 0;
        if (lotus.Length - at < 4)
        {
            return false;
        }

        ushort columnWord = BinaryPrimitives.ReadUInt16LittleEndian(lotus[at..]);
        ushort row = BinaryPrimitives.ReadUInt16LittleEndian(lotus[(at + 2)..]);
        at += 4;
        if (columnWord == NoColumn)
        {
            return false;
        }

        bool relativeColumn = (columnWord & Relative) != 0;
        column = (byte)(relativeColumn ? cell.Column + columnWord : columnWord);
        rowWord = (row & Relative) != 0 ? (ushort)(((cell.Row + row) & RowMask) | RelativeRow)
            : _excel15 ? (ushort)(row & RowMask) : row;
        if (relativeColumn)
        {
            rowWord |= RelativeColumn;
        }

        return true;
    }

    // A range: its corners put in order, rows and columns each.
    private bool TryRange(ReadOnlySpan<byte> lotus, ref int at, ExcelCellAddress cell)
    {
        if (!TryCorner(lotus, ref at, cell, out ushort firstRow, out byte firstColumn)
            || !TryCorner(lotus, ref at, cell, out ushort lastRow, out byte lastColumn))
        {
            return false;
        }

        if ((firstRow & RowWordMask) > (lastRow & RowWordMask))
        {
            (firstRow, lastRow) = (lastRow, firstRow);
        }

        if (firstColumn > lastColumn)
        {
            (firstColumn, lastColumn) = (lastColumn, firstColumn);
        }

        // Excel 1.5: an area down to Lotus's last row, from any other, runs to the sheet's last (`W Whole Column`).
        if (_excel15 && (lastRow & RowWordMask) == RowMask && (firstRow & RowWordMask) != RowMask)
        {
            lastRow |= ExcelCellGrid.MaxRows - 1;
        }

        if (!TryWriteName(new ExcelRange(firstRow & RowWordMask, firstColumn, lastRow & RowWordMask, lastColumn)))
        {
            _memory[_end] = Area;
            BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(_end + 1), firstRow);
            BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(_end + 3), lastRow);
            _memory[_end + 5] = firstColumn;
            _memory[_end + 6] = lastColumn;
            _end += 7;
        }

        return true;
    }

    // A reference whose rows and columns are a range name's, whatever its relative flags, is written as the name. Its
    // token holds the name's index until Finish moves it to the fix-ups.
    private bool TryWriteName(ExcelRange area)
    {
        for (int i = _names.Count - 1; i >= 0; i--)
        {
            if (_names[i].Area == area)
            {
                _memory[_end] = Name;
                BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(_end + 1), (ushort)_names[i].Index);
                _memory.AsSpan(_end + 3, NameOperandLength - 2).Clear();
                _end += 1 + NameOperandLength;
                return true;
            }
        }

        return false;
    }

    private static byte BinaryOperator(byte lotus) => lotus switch
    {
        0x09 => Add,
        0x0A => Subtract,
        0x0B => Multiply,
        0x0C => Divide,
        0x0D => Power,
        0x0E => EqualTo,
        0x0F => NotEqual,
        0x10 => LessOrEqual,
        0x11 => GreaterOrEqual,
        0x12 => LessThan,
        0x13 => GreaterThan,
        _ => Concatenate,
    };

    // A function: its argument count (AND, OR, NPV and IRR take 2, and PMT, PV, FV and IF 3, with no count byte and a
    // variable call; in Excel 1.5 the functions Lotus fixes and Excel does not take Lotus's count too; any other takes
    // Excel's count when Excel's is fixed, and otherwise the count byte that follows), the arguments rearranged where
    // Excel's differ, then the call, combined with its arguments as though written at before, where the output ended
    // before the rearranging, and in Excel 1.5 whatever its result needs after it.
    private bool TryFunction(byte code, ReadOnlySpan<byte> lotus, ref int at, int before, ref bool volatileCall)
    {
        if (LotusFunction(code) is not { } number || ExcelFunctions.Get((int)number, version) is not { } function)
        {
            return false;
        }

        int count;
        bool variable = true;
        if (code is LotusAnd or LotusOr or LotusNpv or LotusIrr)
        {
            count = 2;
        }
        else if (code is LotusPmt or LotusPv or LotusFv or LotusIf)
        {
            count = 3;
        }
        else if (_excel15 && ForcedCount(code) is { } lotusCount)
        {
            count = lotusCount;
        }
        else if (function.HasFixedArguments)
        {
            count = function.MinArguments;
            variable = false;
        }
        else
        {
            if (at >= lotus.Length)
            {
                return false;
            }

            count = lotus[at++];
            // Excel 1.5 takes any count for the statistical functions (`W Sum 20`, `W Count Zero`).
            bool anyCount = _excel15 && code is LotusSum or LotusAverage or LotusCount or LotusMin or LotusMax
                or LotusVar or LotusStdev;
            if (!anyCount && (count < function.MinArguments || count > function.MaxArguments))
            {
                return false;
            }
        }

        if (_top < count)
        {
            return false;
        }

        switch (number)
        {
            case FunctionNumber.Sum when count == 1:
                // SUM of one argument is an attribute, whose data byte is left in the buffer, combined as COUNT's
                // argument would be.
                _memory[_end] = Attribute;
                _memory[_end + 1] = SumAttribute;
                _end += 3;
                Merge(0, 1, _end - 3, ExcelFunctions.Get((int)FunctionNumber.Count, version));
                return true;
            case FunctionNumber.Dcount or FunctionNumber.Dsum or FunctionNumber.Daverage or FunctionNumber.Dmin
                or FunctionNumber.Dmax or FunctionNumber.Dstdev or FunctionNumber.Dvar or FunctionNumber.Dcounta
                or FunctionNumber.Dstdevp or FunctionNumber.Dvarp:
                // The field counts from 1.
                if (!TryFix(1, negate: false))
                {
                    return false;
                }

                break;
            case FunctionNumber.Pv or FunctionNumber.Fv or FunctionNumber.Pmt:
                // @PMT(principal, interest, term) becomes PMT(interest, term, -principal), and so on.
                if (!TryMoveArgument(2, 0) || !TryFix(0, negate: true))
                {
                    return false;
                }

                break;
            case FunctionNumber.Irr:
                // @IRR(guess, range) becomes IRR(range, guess).
                if (!TryMoveArgument(1, 0))
                {
                    return false;
                }

                break;
            case FunctionNumber.Choose:
                // The index counts from 1.
                if (!TryFix(count - 1, negate: false))
                {
                    return false;
                }

                break;
            case FunctionNumber.Hlookup or FunctionNumber.Vlookup:
                // The offset counts from 1.
                if (!TryFix(0, negate: false))
                {
                    return false;
                }

                break;
            case FunctionNumber.Mid or FunctionNumber.Find:
                // Excel 1.5: the start counts from 1 (`W New Functions`).
                if (!TryFix(code == LotusFind ? 0 : 1, negate: false))
                {
                    return false;
                }

                break;
            case FunctionNumber.Replace:
                if (!TryFix(2, negate: false))
                {
                    return false;
                }

                break;
            case FunctionNumber.Index:
                // @INDEX(range, column, row) becomes INDEX(range, row + 1, column + 1).
                if (!TryMoveArgument(1, 0) || !TryFix(0, negate: false) || !TryFix(1, negate: false))
                {
                    return false;
                }

                break;
            case FunctionNumber.Rate:
                // @RATE(future, present, term) becomes RATE(term, , -present, future).
                if (!TryMoveArgument(0, 2) || !TryFix(0, negate: true) || !TryMoveArgument(1, 0) || !TryMissing(2))
                {
                    return false;
                }

                count++;
                break;
            case FunctionNumber.Nper when code == LotusTerm:
                // @TERM(payment, interest, future) becomes NPER(interest, -payment, , future).
                if (!TryMoveArgument(2, 0) || !TryFix(0, negate: true) || !TryMoveArgument(1, 0) || !TryMissing(1))
                {
                    return false;
                }

                count++;
                break;
            case FunctionNumber.Nper:
                // @CTERM(interest, future, present) becomes NPER(interest, , -present, future).
                if (!TryFix(0, negate: true) || !TryMoveArgument(1, 0) || !TryMissing(2))
                {
                    return false;
                }

                count++;
                break;
            case FunctionNumber.And or FunctionNumber.Or when _excel15:
                // Excel 1.5: each argument that is a cell or area alone is taken as a number (`W And Refs`).
                for (int distance = count - 1; distance >= 0; distance--)
                {
                    ref var operand = ref _stack[_top - distance];
                    if (operand.Start == operand.MadeBy && Read(operand.MadeBy) is Cell or Area)
                    {
                        WrapInCall(distance, FunctionNumber.Abs);
                    }
                }

                break;
        }

        int high = (int)number >= HighFunctions ? HighCallOffset : 0;
        if (variable)
        {
            _memory[_end++] = (byte)(VariableCall + high);
            _memory[_end++] = (byte)count;
        }
        else
        {
            _memory[_end++] = (byte)(FixedCall + high);
        }

        _memory[_end++] = (byte)number;
        Merge(0, count, before, function);
        volatileCall |= function.IsVolatile;
        if (!_excel15)
        {
            return true;
        }

        switch (number)
        {
            case FunctionNumber.Find:
                // FIND(...) - 1, unless Lotus adds 1 straight after, which is dropped.
                if (lotus[at..].StartsWith(PlusOne))
                {
                    at += PlusOne.Length;
                }
                else
                {
                    Append(1, Subtract);
                }

                break;
            case FunctionNumber.Year:
                // YEAR(...) - 1900, unless Lotus adds 1900 straight after, which is dropped.
                if (lotus[at..].StartsWith(PlusNineteenHundred))
                {
                    at += PlusNineteenHundred.Length;
                }
                else
                {
                    Append(NineteenHundred, Subtract);
                }

                break;
            case FunctionNumber.Exact:
                // ABS(EXACT(...)): Lotus's 1 or 0.
                WrapInCall(0, FunctionNumber.Abs);
                break;
        }

        return true;
    }

    // An integer constant then an operator after the top operand, combined with it.
    private void Append(ushort value, byte op)
    {
        int at = _end;
        _end = WriteInteger(_end, value);
        Merge(0, 0, at, null);
        _memory[_end] = op;
        Merge(0, 2, _end++, null);
    }

    // A call of a one-argument function after the operand distance entries below the top, combined with it.
    private void WrapInCall(int distance, FunctionNumber number)
    {
        int index = _top - distance;
        int after = index == _top ? _end : _stack[index + 1].Start;
        _end = Move(after, after + 2, _end - after);
        // Written reference-class (`W And Refs`: 21 18).
        _memory[after] = FixedCall - ValueToReference;
        _memory[after + 1] = (byte)number;
        Merge(distance, 1, after, ExcelFunctions.Get((int)number, version));
        Shift(index + 1, _top, 2);
    }

    // A missing argument put in to entries below the top.
    private bool TryMissing(int to)
    {
        int at = _end;
        _memory[_end++] = MissingArgument;
        Merge(0, 0, at, null);
        return TryMoveArgument(0, to);
    }

    // The argument count Excel 1.5 takes from Lotus where Excel's own count varies.
    private static int? ForcedCount(byte code) => code switch
    {
        0x24 => 1, // @LOG
        0x48 => 2, // @STRING
        0x4C => 3, // @FIND
        0x4F => 1, // @CELLPOINTER
        0x62 => 3, // @INDEX
        0x68 or 0x69 => 2, // @LEFT, @RIGHT
        0x6C => 2, // @CELL
        0x73 => 1, // @@
        LotusRate or LotusTerm or LotusCterm => 3,
        _ => null,
    };

    // Excel's function for a Lotus function: Excel 1.00's 53, or Excel 1.5's 92, some of the 53 changed.
    private FunctionNumber? LotusFunction(byte code) => _excel15 ? LotusFunction15(code) : LotusFunction100(code);

    private static FunctionNumber? LotusFunction15(byte code) => code switch
    {
        0x22 => FunctionNumber.Trunc,
        0x24 => FunctionNumber.Log,
        0x32 => FunctionNumber.Iserr,
        0x40 => FunctionNumber.Time,
        0x41 => FunctionNumber.Hour,
        0x42 => FunctionNumber.Minute,
        0x43 => FunctionNumber.Second,
        0x44 => FunctionNumber.Isnontext,
        0x45 => FunctionNumber.Istext,
        0x46 => FunctionNumber.Len,
        0x47 => FunctionNumber.Value,
        0x48 => FunctionNumber.Fixed,
        0x49 => FunctionNumber.Mid,
        0x4A => FunctionNumber.Char,
        0x4B => FunctionNumber.Code,
        0x4C => FunctionNumber.Find,
        0x4D => FunctionNumber.Datevalue,
        0x4E => FunctionNumber.Timevalue,
        0x4F => FunctionNumber.Cell,
        0x52 => FunctionNumber.Counta,
        0x57 => FunctionNumber.Varp,
        0x58 => FunctionNumber.Stdevp,
        0x5D => FunctionNumber.Dcounta,
        0x60 => FunctionNumber.Dvarp,
        0x61 => FunctionNumber.Dstdevp,
        0x62 => FunctionNumber.Index,
        0x63 => FunctionNumber.Columns,
        0x64 => FunctionNumber.Rows,
        0x65 => FunctionNumber.Rept,
        0x66 => FunctionNumber.Upper,
        0x67 => FunctionNumber.Lower,
        0x68 => FunctionNumber.Left,
        0x69 => FunctionNumber.Right,
        0x6A => FunctionNumber.Replace,
        0x6B => FunctionNumber.Proper,
        0x6C => FunctionNumber.Cell,
        0x6D => FunctionNumber.Trim,
        0x6E => FunctionNumber.Clean,
        0x6F => FunctionNumber.T,
        0x70 => FunctionNumber.N,
        0x71 => FunctionNumber.Exact,
        0x73 => FunctionNumber.Indirect,
        LotusRate => FunctionNumber.Rate,
        LotusTerm or LotusCterm => FunctionNumber.Nper,
        0x77 => FunctionNumber.Sln,
        0x78 => FunctionNumber.Syd,
        0x79 => FunctionNumber.Ddb,
        _ => LotusFunction100(code),
    };

    private static FunctionNumber? LotusFunction100(byte code) => code switch

    {
        0x14 => FunctionNumber.And,
        0x15 => FunctionNumber.Or,
        0x16 => FunctionNumber.Not,
        0x1F => FunctionNumber.Na,
        0x21 => FunctionNumber.Abs,
        0x22 => FunctionNumber.Int,
        0x23 => FunctionNumber.Sqrt,
        0x24 => FunctionNumber.Log10,
        0x25 => FunctionNumber.Ln,
        0x26 => FunctionNumber.Pi,
        0x27 => FunctionNumber.Sin,
        0x28 => FunctionNumber.Cos,
        0x29 => FunctionNumber.Tan,
        0x2A => FunctionNumber.Atan2,
        0x2B => FunctionNumber.Atan,
        0x2C => FunctionNumber.Asin,
        0x2D => FunctionNumber.Acos,
        0x2E => FunctionNumber.Exp,
        0x2F => FunctionNumber.Mod,
        0x30 => FunctionNumber.Choose,
        0x31 => FunctionNumber.Isna,
        0x32 => FunctionNumber.Iserror,
        0x33 => FunctionNumber.False,
        0x34 => FunctionNumber.True,
        0x35 => FunctionNumber.Rand,
        0x36 => FunctionNumber.Date,
        0x37 => FunctionNumber.Now,
        0x38 => FunctionNumber.Pmt,
        0x39 => FunctionNumber.Pv,
        0x3A => FunctionNumber.Fv,
        0x3B => FunctionNumber.If,
        0x3C => FunctionNumber.Day,
        0x3D => FunctionNumber.Month,
        0x3E => FunctionNumber.Year,
        0x3F => FunctionNumber.Round,
        0x50 => FunctionNumber.Sum,
        0x51 => FunctionNumber.Average,
        0x52 => FunctionNumber.Count,
        0x53 => FunctionNumber.Min,
        0x54 => FunctionNumber.Max,
        0x55 => FunctionNumber.Vlookup,
        0x56 => FunctionNumber.Npv,
        0x57 => FunctionNumber.Var,
        0x58 => FunctionNumber.Stdev,
        0x59 => FunctionNumber.Irr,
        0x5A => FunctionNumber.Hlookup,
        0x5B => FunctionNumber.Dsum,
        0x5C => FunctionNumber.Daverage,
        0x5D => FunctionNumber.Dcount,
        0x5E => FunctionNumber.Dmin,
        0x5F => FunctionNumber.Dmax,
        0x60 => FunctionNumber.Dvar,
        0x61 => FunctionNumber.Dstdev,
        _ => null,
    };
}
