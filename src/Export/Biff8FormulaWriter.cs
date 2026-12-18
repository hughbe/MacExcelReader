using System.Buffers.Binary;
using System.Text;

using MacExcelReader.Internal;

namespace MacExcelReader.Export;

// Encodes a formula tree as BIFF8 tokens ([MS-XLS] 2.5.198): the token codes and classes Excel 1.x uses (spec §15,
// docs/Biff2.md §6) with BIFF8's wider operands, function numbers from BIFF's own table, and references to names and
// cells of other workbooks through the EXTERNSHEET table.
internal sealed class Biff8FormulaWriter(SheetModel model, Biff8Links links)
{
    // Token codes BIFF8 adds or changes.
    private const byte TokenExp = 0x01, TokenTable = 0x02, TokenParentheses = 0x15, TokenMissing = 0x16, TokenString = 0x17,
        TokenAttribute = 0x19, TokenError = 0x1C, TokenBoolean = 0x1D, TokenInteger = 0x1E, TokenNumber = 0x1F,
        TokenArray = 0x20, TokenFunction = 0x21, TokenFunctionVar = 0x22, TokenName = 0x23, TokenRef = 0x24, TokenArea = 0x25,
        TokenRefError = 0x2A, TokenAreaError = 0x2B, TokenNameX = 0x39, TokenRef3d = 0x3A, TokenArea3d = 0x3B,
        TokenRefError3d = 0x3C, TokenAreaError3d = 0x3D;

    // The reference operators: intersection, union and range.
    private const byte IntersectionOperator = 0x0F, UnionOperator = 0x10, RangeOperator = 0x11;

    // The types of an array constant's elements ([MS-XLS] 2.5.192).
    private const byte ArrayEmpty = 0x00, ArrayNumber = 0x01, ArrayText = 0x02, ArrayBoolean = 0x04, ArrayError = 0x10;

    private const byte AttributeVolatile = 0x01, AttributeIf = 0x02, AttributeChoose = 0x04, AttributeSkip = 0x08, AttributeSum = 0x10;
    // An operand token's class, in bits 6-5. The token constants above are the reference-class forms.
    private const byte ClassReference = 0x20, ClassValue = 0x40, ClassArray = 0x60, ClassMask = 0x60;
    private const ushort RowRelativeBit = 0x8000, ColumnRelativeBit = 0x4000;
    private const ushort CommandBit = 0x8000;
    private const byte PromptBit = 0x80;

    // BIFF8's grid.
    public const int Rows = 65_536;
    public const int Columns = 256;

    private const int MaxTokens = 1800;
    private const int MaxString = 255;

    private readonly List<byte> _tokens = [];
    private readonly List<byte> _extra = [];
    private bool _definition;

    public ReadOnlySpan<byte> Tokens => System.Runtime.InteropServices.CollectionsMarshal.AsSpan(_tokens);

    public ReadOnlySpan<byte> Extra => System.Runtime.InteropServices.CollectionsMarshal.AsSpan(_extra);

    /// <summary>Encodes a cell's formula; false if BIFF8 cannot express it.</summary>
    public bool TryWrite(FormulaNode node, bool volatileCall)
    {
        _definition = false;
        return TryWriteRoot(node, volatileCall);
    }

    /// <summary>Encodes a name's definition, its references to the sheet as 3-D ones.</summary>
    public bool TryWriteDefinition(FormulaNode node)
    {
        _definition = true;
        return TryWriteRoot(node, volatileCall: false);
    }

    /// <summary>Encodes the one token of each cell of an array formula (tExp) or table (tTbl).</summary>
    public void WriteShared(bool table, int row, int column)
    {
        _tokens.Clear();
        _extra.Clear();
        _tokens.Add(table ? TokenTable : TokenExp);
        Word(row);
        Word(column);
    }

    private bool TryWriteRoot(FormulaNode node, bool volatileCall)
    {
        _tokens.Clear();
        _extra.Clear();
        if (volatileCall)
        {
            Attribute(AttributeVolatile, 0);
        }

        return Write(node, ClassValue) && _tokens.Count <= MaxTokens;
    }

    private bool Write(FormulaNode node, byte defaultClass)
    {
        byte cls = node.Class != 0 ? node.Class : defaultClass;
        switch (node)
        {
            case NumberNode number:
                // A whole number that fits a word is an integer token, as Excel writes it.
                if (number.Value is >= 0 and <= ushort.MaxValue && number.Value == Math.Floor(number.Value) && !double.IsNegative(number.Value))
                {
                    _tokens.Add(TokenInteger);
                    Word((int)number.Value);
                }
                else
                {
                    _tokens.Add(TokenNumber);
                    Double(number.Value);
                }

                return true;
            case TextNode text:
                if (text.Value.Length > MaxString)
                {
                    return false;
                }

                _tokens.Add(TokenString);
                _tokens.Add((byte)text.Value.Length);
                ShortString(_tokens, text.Value);
                return true;
            case BooleanNode boolean:
                _tokens.Add(TokenBoolean);
                _tokens.Add(boolean.Value ? (byte)1 : (byte)0);
                return true;
            case ErrorNode error:
                _tokens.Add(TokenError);
                _tokens.Add((byte)error.Value);
                return true;
            case MissingNode:
                _tokens.Add(TokenMissing);
                return true;
            case ArrayNode array:
                return WriteArray(array, cls);
            case CellNode cell:
                if (_definition)
                {
                    _tokens.Add(Classed(TokenRef3d, cls));
                    Word(links.SelfSheet);
                }
                else
                {
                    _tokens.Add(Classed(TokenRef, cls));
                }

                return Cell(cell.Cell, cell.Offsets);
            case AreaNode area:
                if (_definition)
                {
                    _tokens.Add(Classed(TokenArea3d, cls));
                    Word(links.SelfSheet);
                }
                else
                {
                    _tokens.Add(Classed(TokenArea, cls));
                }

                return Area(area);
            case DeletedNode deleted:
                if (_definition)
                {
                    _tokens.Add(Classed(deleted.Area ? TokenAreaError3d : TokenRefError3d, cls));
                    Word(links.SelfSheet);
                }
                else
                {
                    _tokens.Add(Classed(deleted.Area ? TokenAreaError : TokenRefError, cls));
                }

                Zeros(deleted.Area ? 8 : 4);
                return true;
            case NameNode name:
                if (links.NameIndex(name.Index) is not { } index)
                {
                    return false;
                }

                _tokens.Add(Classed(TokenName, cls));
                Word(index);
                Word(0);
                return true;
            case ExternalNode external:
                return WriteExternal(external, cls);
            case UnaryNode unary:
                if (!Write(unary.Operand, ClassValue))
                {
                    return false;
                }

                _tokens.Add((byte)unary.Operator);
                return true;
            case BinaryNode binary:
            {
                // The reference operators take references; the others values.
                byte operandClass = binary.Operator is IntersectionOperator or UnionOperator or RangeOperator ? ClassReference : ClassValue;
                if (!Write(binary.Left, operandClass) || !Write(binary.Right, operandClass))
                {
                    return false;
                }

                _tokens.Add(binary.Operator);
                return true;
            }

            case CallNode call:
                return WriteCall(call, cls);
            default:
                return false;
        }
    }

    private bool WriteCall(CallNode call, byte cls)
    {
        if (call.Function == (int)FunctionNumber.If && call.Arguments.Length is 2 or 3)
        {
            return WriteIf(call, cls);
        }

        if (call.Function == (int)FunctionNumber.Choose && call.Arguments.Length >= 2)
        {
            return WriteChoose(call, cls);
        }

        Biff8Function function;
        if (call.Function == (int)FunctionNumber.UserDefined)
        {
            // A call to a function macro: BIFF's function 255, the macro its first argument.
            function = Biff8Function.UserDefined;
        }
        else if (Biff8Functions.Get(call.Function) is not { } known)
        {
            return false;
        }
        else
        {
            function = known;
        }

        int count = call.Arguments.Length;
        if (call.Dialog && !function.IsCommand)
        {
            return false;
        }

        foreach (var argument in call.Arguments)
        {
            if (!Write(argument, ArgumentClass(argument)))
            {
                return false;
            }
        }

        // A function of one argument count is tFunc; any other tFuncVar, with the count and, for a command's dialog
        // form, the prompt bit. Commands set bit 15 of the number.
        ushort number = (ushort)(function.Number | (function.IsCommand ? CommandBit : 0));
        if (function.Fixed && !call.Dialog)
        {
            _tokens.Add(Classed(TokenFunction, cls));
            Word(number);
        }
        else
        {
            _tokens.Add(Classed(TokenFunctionVar, cls));
            _tokens.Add((byte)(count | (call.Dialog ? PromptBit : 0)));
            Word(number);
        }

        return true;
    }

    // An argument keeps the class Excel 1.x gave its token; a node that has none (an operator's result) is a value.
    // An operand token with its class bits replaced by the given class.
    private static byte Classed(byte token, byte cls) => (byte)((token & ~ClassMask) | cls);

    private static byte ArgumentClass(FormulaNode node) => node.Class != 0 ? node.Class : ClassValue;

    // IF: the condition, a jump past the true branch when it is false, the true branch and a skip to the end, the
    // false branch and a skip to the end, then the call. Offsets count from the end of each attribute.
    private bool WriteIf(CallNode call, byte cls)
    {
        if (!Write(call.Arguments[0], ClassValue))
        {
            return false;
        }

        int ifAttribute = Attribute(AttributeIf, 0);
        if (!Write(call.Arguments[1], ArgumentClass(call.Arguments[1])))
        {
            return false;
        }

        int skip1 = Attribute(AttributeSkip, 0);
        SetWord(ifAttribute + 2, _tokens.Count - (ifAttribute + 4));
        int skip2 = -1;
        if (call.Arguments.Length == 3)
        {
            if (!Write(call.Arguments[2], ArgumentClass(call.Arguments[2])))
            {
                return false;
            }

            skip2 = Attribute(AttributeSkip, 0);
        }

        // Each skip reaches the function token, minus one.
        int callStart = _tokens.Count;
        _tokens.Add(Classed(TokenFunctionVar, cls));
        _tokens.Add((byte)call.Arguments.Length);
        Word(Biff8Functions.Get((int)FunctionNumber.If)!.Value.Number);
        SetWord(skip1 + 2, callStart - (skip1 + 4) + 3);
        if (skip2 >= 0)
        {
            SetWord(skip2 + 2, callStart - (skip2 + 4) + 3);
        }

        return true;
    }

    // CHOOSE: the index, a jump table with an offset to each choice and one past them all, counted from the start of
    // the table, each choice followed by a skip to the end, then the call.
    private bool WriteChoose(CallNode call, byte cls)
    {
        if (!Write(call.Arguments[0], ClassValue))
        {
            return false;
        }

        int choices = call.Arguments.Length - 1;
        int attribute = Attribute(AttributeChoose, choices);
        int table = _tokens.Count;
        Zeros(2 * (choices + 1));
        var skips = new int[choices];
        for (int i = 0; i < choices; i++)
        {
            SetWord(table + 2 * i, _tokens.Count - table);
            if (!Write(call.Arguments[i + 1], ArgumentClass(call.Arguments[i + 1])))
            {
                return false;
            }

            skips[i] = Attribute(AttributeSkip, 0);
        }

        SetWord(table + 2 * choices, _tokens.Count - table);
        int callStart = _tokens.Count;
        _tokens.Add(Classed(TokenFunctionVar, cls));
        _tokens.Add((byte)call.Arguments.Length);
        Word(Biff8Functions.Get((int)FunctionNumber.Choose)!.Value.Number);
        foreach (int skip in skips)
        {
            SetWord(skip + 2, callStart - (skip + 4) + 3);
        }

        _ = attribute;
        return true;
    }

    private bool WriteExternal(ExternalNode external, byte cls)
    {
        // An active-sheet reference (=!A1) means something only on a macro sheet; elsewhere it is written as a value,
        // as in the xlsx export.
        if (model.LinkAt(external.Document) is not { } link || link.IsActiveSheet && !model.IsMacroSheet)
        {
            return false;
        }

        if (link.IsSelf)
        {
            return Write(external.Target, cls);
        }

        int sheet = links.LinkSheet(link.Index);
        switch (external.Target)
        {
            case ExternalNameNode name:
                if (links.ExternalNameIndex(link.Index, name.Index) is not { } nameIndex)
                {
                    return false;
                }

                _tokens.Add(Classed(TokenNameX, cls));
                Word(sheet);
                Word(nameIndex);
                Word(0);
                return true;
            case CellNode cell:
                _tokens.Add(Classed(TokenRef3d, cls));
                Word(sheet);
                return Cell(cell.Cell, cell.Offsets);
            case AreaNode area:
                _tokens.Add(Classed(TokenArea3d, cls));
                Word(sheet);
                return Area(area);
            default:
                return false;
        }
    }

    // A cell: row word, then the column with the relative flags in bits 15 (row) and 14 (column). In a definition a
    // relative part is a signed offset, the row a word and the column a byte.
    private bool Cell(CellPart cell, bool offsets)
    {
        Word(RowValue(cell, offsets));
        Word(ColumnValue(cell, offsets));
        return true;
    }

    private bool Area(AreaNode area)
    {
        var (first, last) = (area.First, area.Last);
        int firstRow = RowValue(first, area.Offsets), lastRow = RowValue(last, area.Offsets);
        if (area.WholeColumns || area.WholeSheet)
        {
            // Excel 1.x's whole columns end at row 16,384; BIFF8's at 65,536.
            firstRow = 0;
            lastRow = Rows - 1;
        }

        Word(firstRow);
        Word(lastRow);
        Word(ColumnValue(first, area.Offsets));
        Word(ColumnValue(last, area.Offsets));
        return true;
    }

    private static int RowValue(CellPart cell, bool offsets) => offsets && cell.RowRelative ? cell.Row & 0xFFFF : cell.Row;

    private static int ColumnValue(CellPart cell, bool offsets)
    {
        int column = offsets && cell.ColumnRelative ? cell.Column & 0xFF : cell.Column;
        return column | (cell.RowRelative ? RowRelativeBit : 0) | (cell.ColumnRelative ? ColumnRelativeBit : 0);
    }

    // An array constant: the token and seven unused bytes, its values after the formula: column count less one, row
    // count less one, then each value with its type.
    private bool WriteArray(ArrayNode array, byte cls)
    {
        if (array.Columns > Columns)
        {
            return false;
        }

        _tokens.Add(Classed(TokenArray, cls == ClassReference ? ClassArray : cls));
        Zeros(7);
        _extra.Add((byte)(array.Columns - 1));
        _extra.Add((byte)(array.Rows - 1));
        _extra.Add((byte)((array.Rows - 1) >> 8));
        Span<byte> number = stackalloc byte[8];
        foreach (var value in array.Values)
        {
            switch (value.Kind)
            {
                case ExcelValueKind.Number:
                    _extra.Add(ArrayNumber);
                    BinaryPrimitives.WriteDoubleLittleEndian(number, value.Number);
                    _extra.AddRange(number);
                    break;
                case ExcelValueKind.Text:
                    if (value.Text.Length > MaxString)
                    {
                        return false;
                    }

                    _extra.Add(ArrayText);
                    _extra.Add((byte)value.Text.Length);
                    _extra.Add((byte)(value.Text.Length >> 8));
                    ShortString(_extra, value.Text);
                    break;
                case ExcelValueKind.Boolean:
                    _extra.Add(ArrayBoolean);
                    _extra.Add(value.Boolean ? (byte)1 : (byte)0);
                    _extra.AddRange(new byte[7]);
                    break;
                case ExcelValueKind.Error:
                    _extra.Add(ArrayError);
                    _extra.Add((byte)value.Error);
                    _extra.AddRange(new byte[7]);
                    break;
                default:
                    _extra.Add(ArrayEmpty);
                    _extra.AddRange(new byte[8]);
                    break;
            }
        }

        return true;
    }

    // A string's flags byte and characters: one byte each when every character fits Latin-1, else two.
    internal static void ShortString(List<byte> output, string text)
    {
        bool wide = !IsLatin1(text);
        output.Add(wide ? (byte)1 : (byte)0);
        foreach (char c in text)
        {
            output.Add((byte)c);
            if (wide)
            {
                output.Add((byte)(c >> 8));
            }
        }
    }

    internal static bool IsLatin1(string text)
    {
        foreach (char c in text)
        {
            if (c > byte.MaxValue)
            {
                return false;
            }
        }

        return true;
    }

    private int Attribute(byte flags, int data)
    {
        int at = _tokens.Count;
        _tokens.Add(TokenAttribute);
        _tokens.Add(flags);
        Word(data);
        return at;
    }

    private void Word(int value)
    {
        _tokens.Add((byte)value);
        _tokens.Add((byte)(value >> 8));
    }

    private void SetWord(int at, int value)
    {
        _tokens[at] = (byte)value;
        _tokens[at + 1] = (byte)(value >> 8);
    }

    private void Double(double value)
    {
        Span<byte> bytes = stackalloc byte[8];
        BinaryPrimitives.WriteDoubleLittleEndian(bytes, value);
        _tokens.AddRange(bytes);
    }

    private void Zeros(int count)
    {
        for (int i = 0; i < count; i++)
        {
            _tokens.Add(0);
        }
    }
}

// How the workbook's formulas reach names and other workbooks: the NAME records' numbers, and the EXTERNSHEET
// entries for the sheet itself and for each linked workbook, with the EXTERNNAME records of its names.
internal sealed class Biff8Links
{
    private readonly Dictionary<int, int> _names = [];
    private readonly Dictionary<int, int> _linkSheets = [];
    private readonly Dictionary<(int Link, int Name), int> _externalNames = [];

    public int SelfSheet { get; set; }

    public void SetName(int index, int record) => _names[index] = record;

    public int? NameIndex(int index) => _names.TryGetValue(index, out int record) ? record : null;

    public void SetLinkSheet(int link, int sheet) => _linkSheets[link] = sheet;

    public int LinkSheet(int link) => _linkSheets[link];

    public void SetExternalName(int link, int name, int record) => _externalNames[(link, name)] = record;

    public int? ExternalNameIndex(int link, int name) => _externalNames.TryGetValue((link, name), out int record) ? record : null;
}
