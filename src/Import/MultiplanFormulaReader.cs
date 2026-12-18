using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader.Import;

// Translates a Multiplan formula into Excel's tokens as Excel 1.00's Multiplan reader does (docs/Import.md, "Multiplan
// formulas"). Multiplan's bytes are reverse Polish with parentheses marked where they open and close. Excel writes each
// token as it reads it, counting the operands in each open call or parenthesis to know when a parenthesis is complete,
// and tracks runs of reference-class tokens so that a union, intersection or range in one is wrapped in a memory
// token. It keeps no checks on what a formula means: the counts go unchecked and an unbalanced formula is entered as
// it comes out.
internal sealed class MultiplanFormulaReader(ExcelVersion version)
{
    // Excel's tokens (spec §15). Classed tokens are written in the reference class and moved to the value class by
    // ValueClass.
    private const byte Intersection = 0x0F, Union = 0x10, Range = 0x11, Parentheses = 0x15, Text = 0x17,
        Attribute = 0x19, IntegerConstant = 0x1E, NumberConstant = 0x1F, FixedCall = 0x21, VariableCall = 0x22,
        Name = 0x23, Cell = 0x24, Area = 0x25, DeletedReference = 0x2A, MemoryNoMemory = 0x28, MemoryFunction = 0x29;
    private const byte ValueClass = 0x20, VolatileAttribute = 0x01;

    // Multiplan's bytes. An odd byte carries its class in bits 6–5 (01 for the reference class) and its code in its low
    // five bits; an even byte is its code.
    private const byte ClassMask = 0x60, ReferenceClassBits = 0x20, OddCodeMask = 0x1F;

    private enum Code : byte
    {
        AbsoluteCell = 1,
        Deleted1 = 3,
        Deleted2 = 5,
        Deleted3 = 7,
        IntersectionOperator = 9,
        UnionOperator = 11,
        RangeOperator = 13,
        AbsoluteCell2 = 15,
        EndCall = 17,
        StartCall = 18,
        RelativeCell = 19,
        NameReference = 21,
        RelativeCell2 = 23,
        Deleted4 = 25,
        Deleted5 = 27,
        Ignored1 = 28,
        Deleted6 = 29,
        Ignored2 = 30,
        Ignored3 = 52,
        HoldOpen1 = 54,
        HoldOpen2 = 56,
        EndReferences = 58,
        Close = 60,
        Open = 62,
        Concatenate = 80,
        TextConstant = 86,
        LessThan = 96,
        LessOrEqual = 98,
        EqualTo = 100,
        GreaterOrEqual = 102,
        GreaterThan = 112,
        NotEqual = 114,
        Add = 130,
        Subtract = 132,
        Multiply = 134,
        Divide = 136,
        Power = 138,
        UnaryPlus = 140,
        Negate = 142,
        NumberConstant = 148,
        Percent = 152,
    }

    // A relative reference's column byte: bit 7 negates the row offset, bit 6 the column offset, bits 5–0 the column.
    private const byte NegativeRow = 0x80, NegativeColumn = 0x40, ColumnOffsetMask = 0x3F;

    // Row 255 stands for every row and column 63 for every column; Excel's relative row word carries both flags.
    private const int AllRows = 255, AllColumns = 63;
    private const ushort RelativeFlags = 0xC000, RowMask = 0x3FFF, ColumnRelativeFlag = 0x4000;

    // Multiplan's function numbers: 0–39 are Excel's own, 42–48 Excel's 58–64 (PV to IRR).
    private const int SharedFunctions = 40, FirstFinancial = 42, LastFinancial = 48, FinancialShift = 16;

    // Excel's limits: 256 bytes of tokens (checked after each token), 19 open calls or parentheses, 8 nested calls.
    private const int MaxExpression = 256, MaxFrames = 20, MaxCalls = 8;

    private const int NameOperandLength = 7;
    private const int Unknown = -1;

    // The buffer runs past the limit, as a token is written before it is checked: the longest is text, 257 bytes, and
    // a memory token's five can move it along.
    private readonly byte[] _memory = new byte[MaxExpression + 300];
    // The frames, from one below the formula's own: a closing parenthesis with nothing open closes the formula's frame
    // too, into the one below (`(1)+2` from 1, close, 2, +).
    private readonly Frame[] _frames = new Frame[MaxFrames + 2];

    private ref Frame Frames(int frame) => ref _frames[frame + 1];
    private readonly Dictionary<int, int> _names = [];

    private int _end;
    private int _current, _boundary, _calls;
    private int _runStart;
    private bool _runHasOperator, _endRun;
    private byte _runClass, _memoryCode;
    private int _last, _previous;
    private bool _volatile;

    // An open call or parenthesis: the function a call ends with, its operands, and how many unary operators it waits
    // for before it can close.
    private struct Frame
    {
        public ExcelFunction? Function;
        public int Number;
        public int Operands;
        public int Pending;
    }

    // A name, by the offset of its entry from the name table's base, that name tokens refer to.
    public void AddName(int offset, int index) => _names[offset] = index;

    // Excel's constant token for a Multiplan number: a whole number from 0 to 65,535 as an integer, any other as a
    // double.
    public static bool IsInteger(double value) => value >= 0 && value <= ushort.MaxValue && value == Math.Floor(value);

    // A Multiplan number: a sign bit and an exponent of 64 more than ten's power, then 14 decimal digits after the
    // point, two to a byte.
    public static double ReadNumber(ReadOnlySpan<byte> data)
    {
        const byte SignBit = 0x80, ExponentMask = 0x7F;
        const int ExponentBias = 64, DigitBytes = 7;
        Span<byte> digits = stackalloc byte[ExcelDecimal.MaxDigits];
        for (int i = 0; i < DigitBytes; i++)
        {
            digits[2 * i] = (byte)(data[1 + i] >> 4);
            digits[2 * i + 1] = (byte)(data[1 + i] & 0x0F);
        }

        double value = ExcelDecimal.ToDouble(digits, (data[0] & ExponentMask) - ExponentBias);
        return (data[0] & SignBit) != 0 ? -value : value;
    }

    // A formula whose one token is a constant, as Excel enters a cell record marked as a formula of length 1: a number
    // as an integer or a double, text, an error code, or a logical with its byte as it is.
    public static ExcelFormula ConstantFormula(ExcelValue value, byte logical)
    {
        const byte ErrorConstant = 0x1C, LogicalConstant = 0x1D;
        Span<byte> tokens = stackalloc byte[2 + byte.MaxValue];
        int length;
        switch (value.Kind)
        {
            case ExcelValueKind.Number when IsInteger(value.Number):
                tokens[0] = IntegerConstant;
                BinaryPrimitives.WriteUInt16BigEndian(tokens[1..], (ushort)value.Number);
                length = 3;
                break;
            case ExcelValueKind.Number:
                tokens[0] = NumberConstant;
                BinaryPrimitives.WriteDoubleBigEndian(tokens[1..], value.Number);
                length = 9;
                break;
            case ExcelValueKind.Text:
                tokens[0] = Text;
                tokens[1] = (byte)MacRoman.GetBytes(value.Text!, tokens[2..]);
                length = 2 + tokens[1];
                break;
            case ExcelValueKind.Error:
                tokens[0] = ErrorConstant;
                tokens[1] = (byte)value.Error;
                length = 2;
                break;
            default:
                tokens[0] = LogicalConstant;
                tokens[1] = logical;
                length = 2;
                break;
        }

        return ExcelFormula.FromCompiled(tokens[..length], default);
    }

    // Translates the formula of length bytes at start in the data block, for the cell it is in; null where Excel refuses
    // it. Its operands may read past its end into the rest of the block, as Excel reads memory.
    public ExcelFormula? TryTranslate(ReadOnlySpan<byte> data, int start, int length, ExcelCellAddress cell)
    {
        _end = 0;
        _current = _boundary = _calls = 0;
        Frames(-1) = Frames(0) = default;
        _runStart = Unknown;
        _runHasOperator = _endRun = false;
        _runClass = 0;
        _memoryCode = MemoryNoMemory;
        _last = _previous = Unknown;
        _volatile = false;

        var reader = new Reader(data, start);
        int end = start + length;
        while (reader.At < end && _end <= MaxExpression)
        {
            if (!TryToken(ref reader, cell))
            {
                return null;
            }
        }

        if (_end <= MaxExpression && _runStart != Unknown && _runHasOperator)
        {
            InsertMemoryToken();
        }

        return _end > MaxExpression ? null : Finish();
    }

    // The bytes of the data block, read on past its end as zeros.
    private ref struct Reader(ReadOnlySpan<byte> data, int at)
    {
        private readonly ReadOnlySpan<byte> _data = data;
        public int At = at;

        public byte Next() => (uint)At < (uint)_data.Length ? _data[At++] : Skip(1);

        public void Fill(scoped Span<byte> buffer)
        {
            for (int i = 0; i < buffer.Length; i++)
            {
                buffer[i] = Next();
            }
        }

        private byte Skip(int count)
        {
            At += count;
            return 0;
        }
    }

    private bool TryToken(ref Reader reader, ExcelCellAddress cell)
    {
        byte raw = reader.Next();
        bool odd = (raw & 1) != 0;
        bool referenceClass = odd && (raw & ClassMask) == ReferenceClassBits;
        var code = (Code)(odd ? raw & OddCodeMask : raw);
        byte cls = referenceClass ? (byte)0 : ValueClass;
        int tokenStart = _end;

        switch (code)
        {
            case Code.Ignored1 or Code.Ignored2 or Code.Ignored3:
                return true;
            case Code.HoldOpen1 or Code.HoldOpen2:
                Frames(_current).Pending++;
                return true;
            case Code.Open or Code.Close:
                break;
            default:
                // A run of reference-class tokens ends at a value-class token other than an operator, or at the token
                // after a value-class operator: a union, intersection or unmerged range in it is wrapped in a memory
                // token.
                bool isOperator = code is Code.IntersectionOperator or Code.UnionOperator or Code.RangeOperator;
                if (_endRun || (!referenceClass && !isOperator && _runStart != Unknown))
                {
                    if (_runHasOperator)
                    {
                        int moved = InsertMemoryToken();
                        _last = Moved(_last, moved);
                        _previous = Moved(_previous, moved);
                        tokenStart = _end;
                    }

                    _runStart = Unknown;
                }

                if (referenceClass && _runStart == Unknown)
                {
                    _runStart = _end;
                    _runHasOperator = false;
                    _memoryCode = MemoryNoMemory;
                }

                _endRun = isOperator && !referenceClass;
                if (code == Code.EndReferences)
                {
                    return true;
                }

                break;
        }

        switch (code)
        {
            case Code.AbsoluteCell or Code.AbsoluteCell2 or Code.RelativeCell or Code.RelativeCell2:
                WriteReference(ref reader, code is Code.RelativeCell or Code.RelativeCell2, cls, cell);
                Frames(_current).Operands++;
                break;
            case Code.Deleted1 or Code.Deleted2 or Code.Deleted3 or Code.Deleted4 or Code.Deleted5 or Code.Deleted6:
                reader.Next();
                reader.Next();
                WriteDeleted(cls);
                Frames(_current).Operands++;
                break;
            case Code.IntersectionOperator or Code.UnionOperator:
                WriteOperator(code == Code.IntersectionOperator ? Intersection : Union, cls);
                break;
            case Code.RangeOperator:
                if (!TryMerge(cls))
                {
                    WriteOperator(Range, cls);
                }
                else
                {
                    tokenStart = _previous;
                    _last = tokenStart;
                    Frames(_current).Operands--;
                }

                break;
            case Code.StartCall:
                _calls++;
                if (!TryOpen())
                {
                    return false;
                }

                int number = reader.Next();
                if (number is >= FirstFinancial and <= LastFinancial)
                {
                    number += FinancialShift;
                }
                else if (number >= SharedFunctions)
                {
                    return false;
                }

                if (ExcelFunctions.Get(number, version) is not { } function)
                {
                    return false;
                }

                Frames(_current).Function = function;
                Frames(_current).Number = number;
                break;
            case Code.Open:
                if (!TryOpen())
                {
                    return false;
                }

                break;
            case Code.Close:
                _boundary--;
                break;
            case Code.EndCall:
                if (!TryEndCall(cls))
                {
                    return false;
                }

                break;
            case Code.NameReference:
                int offset = reader.Next() << 8;
                offset |= reader.Next();
                if (!_names.TryGetValue(offset, out int index))
                {
                    return false;
                }

                _memory[_end] = (byte)(Name + cls);
                BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(_end + 1), (ushort)index);
                _end += 1 + NameOperandLength;
                Frames(_current).Operands++;
                _memoryCode = MemoryFunction;
                break;
            case Code.NumberConstant:
                Span<byte> bytes = stackalloc byte[sizeof(double)];
                reader.Fill(bytes);
                WriteNumber(ReadNumber(bytes));
                Frames(_current).Operands++;
                break;
            case Code.TextConstant:
                int textLength = reader.Next();
                _memory[_end++] = Text;
                _memory[_end++] = (byte)textLength;
                for (int i = 0; i < textLength; i++)
                {
                    _memory[_end++] = reader.Next();
                }

                Frames(_current).Operands++;
                break;
            case Code.Concatenate or Code.LessThan or Code.LessOrEqual or Code.EqualTo or Code.GreaterOrEqual
                or Code.GreaterThan or Code.NotEqual or Code.Add or Code.Subtract or Code.Multiply or Code.Divide
                or Code.Power:
                Frames(_current).Operands--;
                _memory[_end++] = Operator(code);
                break;
            case Code.UnaryPlus or Code.Negate:
                _memory[_end++] = Operator(code);
                Frames(_current).Pending--;
                break;
            case Code.Percent:
                _memory[_end++] = Operator(code);
                break;
            default:
                return false;
        }

        CloseParentheses(tokenStart);
        return true;
    }

    private static int Moved(int position, int distance) => position == Unknown ? Unknown : position + distance;

    // A cell: an absolute row and column, or offsets from the formula's cell. Row 255 makes it every row of the column,
    // column 63 every column of the row, and both a deleted reference.
    private void WriteReference(ref Reader reader, bool relative, byte cls, ExcelCellAddress cell)
    {
        int row = reader.Next();
        int column = reader.Next();
        if (relative)
        {
            byte flags = (byte)column;
            if ((flags & NegativeRow) != 0)
            {
                row = -row;
            }

            column = flags & ColumnOffsetMask;
            if ((flags & NegativeColumn) != 0)
            {
                column = -column;
            }
        }

        bool allRows = row == AllRows, allColumns = column == AllColumns;
        if (relative)
        {
            if (!allRows)
            {
                row += cell.Row;
            }

            if (!allColumns)
            {
                column += cell.Column;
            }
        }

        if (allRows && allColumns)
        {
            WriteDeleted(cls);
            return;
        }

        ushort flagsWord = relative ? RelativeFlags : (ushort)0;
        if (allRows || allColumns)
        {
            // A whole row (column 63) or a whole column (row 255).
            ushort firstRow = allColumns ? (ushort)row : (ushort)0, lastRow = allColumns ? (ushort)row : RowMask;
            byte firstColumn = allColumns ? (byte)0 : (byte)column, lastColumn = allColumns ? byte.MaxValue : (byte)column;
            _memory[_end] = (byte)(Area + cls);
            BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(_end + 1), (ushort)(firstRow | flagsWord));
            BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(_end + 3), (ushort)(lastRow | flagsWord));
            _memory[_end + 5] = firstColumn;
            _memory[_end + 6] = lastColumn;
            _end += 7;
            return;
        }

        _memory[_end] = (byte)(Cell + cls);
        BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(_end + 1), (ushort)((ushort)row | flagsWord));
        _memory[_end + 3] = (byte)column;
        _end += 4;
    }

    // A deleted reference: its three operand bytes are left over from memory.
    private void WriteDeleted(byte cls)
    {
        _memory[_end] = (byte)(DeletedReference + cls);
        _end += 4;
    }

    private void WriteOperator(byte token, byte cls)
    {
        _runHasOperator = true;
        _runClass = cls;
        Frames(_current).Operands--;
        _memory[_end++] = token;
    }

    // A range of the two cell references just written becomes one area, as Excel's compiler makes A1:B2, in the
    // operator's class: when the second last operand starts eight bytes back and both start with a reference-class
    // cell token.
    private bool TryMerge(byte cls)
    {
        if (_previous == Unknown || _last == Unknown || _end - _previous != 8 || _memory[_previous] != Cell || _memory[_last] != Cell)
        {
            return false;
        }

        ushort firstRow = BinaryPrimitives.ReadUInt16BigEndian(_memory.AsSpan(_previous + 1));
        ushort lastRow = BinaryPrimitives.ReadUInt16BigEndian(_memory.AsSpan(_last + 1));
        byte firstColumn = _memory[_previous + 3], lastColumn = _memory[_last + 3];

        // The corners in order, each relative-column flag staying with its column.
        if ((firstRow & RowMask) > (lastRow & RowMask))
        {
            (firstRow, lastRow) = (lastRow, firstRow);
            SwapColumnFlags(ref firstRow, ref lastRow);
        }

        if (firstColumn > lastColumn)
        {
            (firstColumn, lastColumn) = (lastColumn, firstColumn);
            SwapColumnFlags(ref firstRow, ref lastRow);
        }

        int at = _previous;
        _memory[at] = (byte)(Area + cls);
        BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(at + 1), firstRow);
        BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(at + 3), lastRow);
        _memory[at + 5] = firstColumn;
        _memory[at + 6] = lastColumn;
        _end = at + 7;
        return true;
    }

    private static void SwapColumnFlags(ref ushort first, ref ushort last)
    {
        if (((first ^ last) & ColumnRelativeFlag) != 0)
        {
            first ^= ColumnRelativeFlag;
            last ^= ColumnRelativeFlag;
        }
    }

    // A call or a parenthesis opens a frame; a parenthesis frame keeps the function a frame there last had.
    private bool TryOpen()
    {
        int frame = _current + 1;
        if (frame >= MaxFrames || _calls > MaxCalls)
        {
            return false;
        }

        _current = _boundary = frame;
        Frames(frame).Operands = 0;
        Frames(frame).Pending = 0;
        return true;
    }

    // The end of a call: the function token, a fixed call when the function takes one number of arguments, else a
    // variable call with the operands counted, neither checked.
    private bool TryEndCall(byte cls)
    {
        if (_current <= 0 || Frames(_current).Function is not { } function)
        {
            return false;
        }

        int operands = Frames(_current).Operands;
        _current--;
        _boundary--;
        _calls--;
        if (function.HasFixedArguments)
        {
            _memory[_end++] = (byte)(FixedCall + cls);
        }
        else
        {
            _memory[_end++] = (byte)(VariableCall + cls);
            _memory[_end++] = (byte)operands;
        }

        _memory[_end++] = (byte)Frames(_current + 1).Number;
        _volatile |= function.IsVolatile;
        if (_boundary >= -1)
        {
            Frames(_boundary).Operands++;
        }

        return true;
    }

    // After a token: each closed parenthesis holding one operand and waiting for no unary operator gets its token and
    // counts as one operand in the frame below.
    private void CloseParentheses(int tokenStart)
    {
        int frame = _current;
        while (frame != _boundary && frame >= 0 && Frames(frame).Operands == 1 && Frames(frame).Pending == 0)
        {
            if (_end != tokenStart)
            {
                _previous = _last;
                _last = tokenStart;
                tokenStart = _end;
            }

            _memory[_end++] = Parentheses;
            frame--;
            Frames(frame).Operands++;
        }

        _current = frame;
        if (_end != tokenStart)
        {
            _previous = _last;
            _last = tokenStart;
        }
    }

    // Wraps the run of reference tokens in a memory token: no memory (to be worked out), or a memory function where
    // the run holds a name. The run moves along; a memory token's three middle bytes keep the run's first bytes.
    private int InsertMemoryToken()
    {
        int length = _memoryCode == MemoryFunction ? 2 : 5;
        int run = _end - _runStart;
        if (_runStart == Unknown || run < 0)
        {
            // A damaged formula can end a run that never started, or end it before it starts: the formula is refused
            // like one too long.
            _end = MaxExpression + 1;
            return 0;
        }

        _memory.AsSpan(_runStart, run).CopyTo(_memory.AsSpan(_runStart + length));
        _end += length;
        _memory[_runStart] = (byte)(_memoryCode + _runClass);
        _memory[_runStart + length - 1] = (byte)run;
        return length;
    }

    private void WriteNumber(double value)
    {
        if (IsInteger(value))
        {
            _memory[_end] = IntegerConstant;
            BinaryPrimitives.WriteUInt16BigEndian(_memory.AsSpan(_end + 1), (ushort)value);
            _end += 3;
        }
        else
        {
            _memory[_end] = NumberConstant;
            BinaryPrimitives.WriteDoubleBigEndian(_memory.AsSpan(_end + 1), value);
            _end += 9;
        }
    }

    private static byte Operator(Code code) => code switch
    {
        Code.Concatenate => 0x08,
        Code.LessThan => 0x09,
        Code.LessOrEqual => 0x0A,
        Code.EqualTo => 0x0B,
        Code.GreaterOrEqual => 0x0C,
        Code.GreaterThan => 0x0D,
        Code.NotEqual => 0x0E,
        Code.Add => 0x03,
        Code.Subtract => 0x04,
        Code.Multiply => 0x05,
        Code.Divide => 0x06,
        Code.Power => 0x07,
        Code.UnaryPlus => 0x12,
        Code.Negate => 0x13,
        _ => 0x14,
    };

    // The tokens with the volatile attribute in front, and each name token's index moved to the fix-ups.
    private ExcelFormula Finish()
    {
        int length = _end;
        if (_volatile && length > 0)
        {
            // The tokens move along three bytes and the attribute is written over the first two, so its data byte is the
            // formula's own third byte.
            _memory.AsSpan(0, length).CopyTo(_memory.AsSpan(3));
            _memory[0] = Attribute;
            _memory[1] = VolatileAttribute;
            length += 3;
        }

        Span<byte> expression = stackalloc byte[length];
        _memory.AsSpan(0, length).CopyTo(expression);
        Span<byte> fixups = stackalloc byte[length];
        int fixupLength = 0;
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            if (token.Code is Name or Name + ValueClass)
            {
                expression.Slice(token.Offset + 1, 2).CopyTo(fixups[fixupLength..]);
                expression.Slice(token.Offset + 1, NameOperandLength).Clear();
                fixupLength += 2;
            }
        }

        return ExcelFormula.FromCompiled(expression, fixups[..fixupLength]);
    }
}
