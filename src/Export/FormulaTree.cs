using System.Buffers.Binary;

using MacExcelReader.Internal;

namespace MacExcelReader.Export;

// A formula read into a tree, for the writers of other file formats, which encode the same expression with their own
// tokens or text. Reading Excel's reverse-Polish tokens (spec §15) into nodes drops what those formats work out
// for themselves: the IF and CHOOSE jumps, which change with every token's size, and the memory tokens, which only
// cache a subexpression's areas.
internal abstract class FormulaNode
{
    // The token class of an operand or call, bits 6–5 of its token: 0x20 reference, 0x40 value, 0x60 array (spec
    // §15). BIFF keeps the same classes in the same bits.
    public byte Class { get; set; }
}

internal sealed class NumberNode(double value) : FormulaNode
{
    public double Value { get; } = value;
}

internal sealed class TextNode(string value) : FormulaNode
{
    public string Value { get; } = value;
}

internal sealed class BooleanNode(bool value) : FormulaNode
{
    public bool Value { get; } = value;
}

internal sealed class ErrorNode(ExcelError value) : FormulaNode
{
    public ExcelError Value { get; } = value;
}

// An argument left out, as in IF(A1,,2).
internal sealed class MissingNode : FormulaNode
{
    public static MissingNode Instance { get; } = new();
}

internal sealed class ArrayNode(int rows, int columns, ExcelValue[] values) : FormulaNode
{
    public int Rows { get; } = rows;

    public int Columns { get; } = columns;

    // Row by row.
    public ExcelValue[] Values { get; } = values;
}

// One end of a reference. In a name definition a relative row or column is an offset from the cell that uses the
// name (spec §11); elsewhere every part is a position.
internal readonly record struct CellPart(int Row, int Column, bool RowRelative, bool ColumnRelative);

internal sealed class CellNode(CellPart cell, bool offsets) : FormulaNode
{
    public CellPart Cell { get; } = cell;

    public bool Offsets { get; } = offsets;
}

internal sealed class AreaNode(CellPart first, CellPart last, bool offsets) : FormulaNode
{
    public CellPart First { get; } = first;

    public CellPart Last { get; } = last;

    public bool Offsets { get; } = offsets;

    // An area over every column of Excel 1.x's grid stands for whole rows, and one over every row for whole columns,
    // as Excel shows them (1:3, A:B). Formats with larger grids write them so, to keep covering the whole sheet.
    // A definition's relative part is an offset, not a position, so it never spans the grid.
    public bool WholeRows => (!Offsets || !First.ColumnRelative && !Last.ColumnRelative)
        && First.Column == 0 && Last.Column == ExcelCellGrid.MaxColumns - 1;

    public bool WholeColumns => !WholeRows && SpansRows;

    // An area over every row and every column is the whole sheet. It is written as whole rows that run to the
    // larger grid's last row.
    public bool WholeSheet => WholeRows && SpansRows;

    private bool SpansRows => (!Offsets || !First.RowRelative && !Last.RowRelative)
        && First.Row == 0 && Last.Row == ExcelCellGrid.MaxRows - 1;
}

// A reference to cells that were deleted: #REF!.
internal sealed class DeletedNode(bool area) : FormulaNode
{
    public bool Area { get; } = area;
}

// A name of this document, by its 1-based place in the names.
internal sealed class NameNode(int index) : FormulaNode
{
    public int Index { get; } = index;
}

// A name of another document, by its 1-based place in that document's names (spec §10).
internal sealed class ExternalNameNode(int index) : FormulaNode
{
    public int Index { get; } = index;
}

// A reference into another document, by its 1-based place in the external documents (spec §8): a cell, an area or
// an external name.
internal sealed class ExternalNode(int document, FormulaNode target) : FormulaNode
{
    public int Document { get; } = document;

    public FormulaNode Target { get; } = target;
}

internal enum UnaryOperator : byte
{
    Plus = 0x12,
    Minus = 0x13,
    Percent = 0x14,
    Parentheses = 0x15,
}

internal sealed class UnaryNode(UnaryOperator op, FormulaNode operand) : FormulaNode
{
    public UnaryOperator Operator { get; } = op;

    public FormulaNode Operand { get; } = operand;
}

// The binary operators keep their token codes, 0x03 (+) to 0x11 (range), which BIFF shares (spec §15.1).
internal sealed class BinaryNode(byte op, FormulaNode left, FormulaNode right) : FormulaNode
{
    public byte Operator { get; } = op;

    public FormulaNode Left { get; } = left;

    public FormulaNode Right { get; } = right;
}

internal sealed class CallNode(int function, FormulaNode[] arguments, bool dialog) : FormulaNode
{
    // The function number Excel 1.x files use (Appendix A).
    public int Function { get; } = function;

    public FormulaNode[] Arguments { get; } = arguments;

    // A command's dialog-box form, RUN?().
    public bool Dialog { get; } = dialog;
}

// The one token of each cell of an array formula or table, pointing at the shared expression (spec §12.6).
internal sealed class SharedNode(bool table) : FormulaNode
{
    public bool Table { get; } = table;
}

internal static class FormulaTree
{
    // Operator codes (spec §15.1).
    private const byte FirstBinary = 0x03, LastBinary = 0x11;
    private const byte AttributeSum = 0x10;
    private const byte ArrayElementNumber = 1, ArrayElementText = 2, ArrayElementBoolean = 4, ArrayElementError = 16;
    private const byte DialogFlag = 0x80;
    private const int HighFunctions = 256;
    private const int MaxDepth = 256;
    private const byte ClassMask = 0x60;
    private const byte AttributeVolatile = 0x01;

    // Excel 1.x's token codes (spec §15.2), with their class bits folded (FormulaTokens.Normalize). Tokens from
    // FirstOperandToken on carry a class.
    private const byte ArrayFormulaToken = 0x01, TableToken = 0x02, MissingToken = 0x16, StringToken = 0x17, AttributeToken = 0x19,
        ExternalEndToken = 0x1B, ErrorToken = 0x1C, BooleanToken = 0x1D, IntegerToken = 0x1E, NumberToken = 0x1F,
        FirstOperandToken = 0x20, FunctionToken = 0x21, FunctionVarToken = 0x22, ReferenceToken = 0x24, AreaToken = 0x25,
        MemoryErrorToken = 0x27, MemoryNoMemoryToken = 0x28, MemoryFunctionToken = 0x29, DeletedReferenceToken = 0x2A,
        DeletedAreaToken = 0x2B, NameReferenceToken = 0x2C, NameAreaToken = 0x2D, DefinitionMemoryFunctionToken = 0x2E,
        DefinitionMemoryNoMemoryToken = 0x2F, MarkedNameToken = 0x30, MarkedReferenceToken = 0x31, MarkedAreaToken = 0x32,
        MarkedNameReferenceToken = 0x37, FunctionHighToken = 0x39, FunctionVarHighToken = 0x3A;

    /// <summary>Reads a cell formula, its indices and arrays in its fix-ups (spec §12.5).</summary>
    public static FormulaNode? Read(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> fixups, out bool volatileCall)
    {
        var source = new FormulaDecompiler.FixupSource(fixups);
        return Read(expression, ref source, out volatileCall);
    }

    /// <summary>Reads a name's definition, its indices inside its tokens and its arrays after the names (spec §11).</summary>
    public static FormulaNode? ReadDefinition(ExcelDefinedName name)
    {
        var source = new FormulaDecompiler.FixupSource([], name.ArrayConstantBlocks, inPlace: true);
        return Read(name.Definition.Span, ref source, out _);
    }

    // Returns null for an expression that does not leave exactly one operand, which no writer can encode.
    private static FormulaNode? Read(ReadOnlySpan<byte> expression, ref FormulaDecompiler.FixupSource fixups, out bool volatileCall)
    {
        volatileCall = false;
        var stack = new List<FormulaNode>();
        int external = 0;
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            int p = token.Offset + 1;
            switch (token.Code)
            {
                case ArrayFormulaToken:
                case TableToken:
                    stack.Add(new SharedNode(table: token.Code == TableToken));
                    break;
                case >= FirstBinary and <= LastBinary:
                {
                    if (stack.Count < 2)
                    {
                        return null;
                    }

                    var right = Pop(stack);
                    var left = Pop(stack);
                    stack.Add(new BinaryNode(token.Code, left, right));
                    break;
                }

                case (byte)UnaryOperator.Plus:
                case (byte)UnaryOperator.Minus:
                case (byte)UnaryOperator.Percent:
                case (byte)UnaryOperator.Parentheses:
                    if (stack.Count < 1)
                    {
                        return null;
                    }

                    stack.Add(new UnaryNode((UnaryOperator)token.Code, Pop(stack)));
                    break;
                case MissingToken:
                    stack.Add(MissingNode.Instance);
                    break;
                case StringToken:
                    stack.Add(new TextNode(MacRoman.GetString(expression.Slice(p + 1, expression[p]))));
                    break;
                case AttributeToken:
                {
                    byte flags = expression[p];
                    if ((flags & AttributeVolatile) != 0)
                    {
                        volatileCall = true;
                    }

                    // A SUM of one argument is the attribute alone (spec §15.2); the jumps need no node.
                    if ((flags & AttributeSum) != 0)
                    {
                        if (stack.Count < 1)
                        {
                            return null;
                        }

                        stack.Add(new CallNode((int)FunctionNumber.Sum, [Pop(stack)], dialog: false));
                    }

                    break;
                }

                case FormulaTokens.ExternalSheet:
                    external = fixups.NextWord(expression, token);
                    break;
                case ExternalEndToken:
                    external = 0;
                    break;
                case ErrorToken:
                    // Later formats hold only the errors Excel defines.
                    if (!Enum.IsDefined((ExcelError)expression[p]))
                    {
                        return null;
                    }

                    stack.Add(new ErrorNode((ExcelError)expression[p]));
                    break;
                case BooleanToken:
                    stack.Add(new BooleanNode(expression[p] != 0));
                    break;
                case IntegerToken:
                    stack.Add(new NumberNode(BinaryPrimitives.ReadUInt16BigEndian(expression.Slice(p))));
                    break;
                case NumberToken:
                    stack.Add(new NumberNode(BinaryPrimitives.ReadDoubleBigEndian(expression.Slice(p))));
                    break;
                case FormulaTokens.Array:
                    if (!fixups.TryNextArray(out var block) || ReadArray(block) is not { } array)
                    {
                        return null;
                    }

                    stack.Add(array);
                    break;
                case FunctionToken:
                case FunctionHighToken:
                {
                    int number = expression[p] + (token.Code == FunctionHighToken ? HighFunctions : 0);
                    if (ExcelFunctions.Get(number) is not { } function || !Call(stack, number, function.MinArguments, dialog: false))
                    {
                        return null;
                    }

                    break;
                }

                case FunctionVarToken:
                case FunctionVarHighToken:
                {
                    int number = expression[p + 1] + (token.Code == FunctionVarHighToken ? HighFunctions : 0);
                    int count = expression[p] & ~DialogFlag;

                    // A call outside the function's own argument range, such as SUM() from an imported Multiplan or
                    // WKS file, is one later Excel rejects.
                    if ((ExcelFunctions.Get(number, ExcelVersion.Excel150) ?? ExcelFunctions.Get(number)) is { } known
                        && (count < known.MinArguments || count > known.MaxArguments)
                        || !Call(stack, number, count, dialog: (expression[p] & DialogFlag) != 0))
                    {
                        return null;
                    }

                    break;
                }

                case FormulaTokens.Name:
                case MarkedNameToken:
                {
                    int index = fixups.NextWord(expression, token);
                    stack.Add(external != 0 ? new ExternalNode(external, new ExternalNameNode(index)) : new NameNode(index));
                    break;
                }

                case ReferenceToken:
                case MarkedReferenceToken:
                case MarkedNameReferenceToken:
                case NameReferenceToken:
                {
                    bool offsets = token.Code == NameReferenceToken;
                    var cell = new CellNode(Part(BinaryPrimitives.ReadUInt16BigEndian(expression.Slice(p)), expression[p + 2], offsets), offsets);
                    stack.Add(external != 0 ? new ExternalNode(external, cell) : cell);
                    break;
                }

                case AreaToken:
                case MarkedAreaToken:
                case NameAreaToken:
                {
                    bool offsets = token.Code == NameAreaToken;
                    var area = new AreaNode(
                        Part(BinaryPrimitives.ReadUInt16BigEndian(expression.Slice(p)), expression[p + 4], offsets),
                        Part(BinaryPrimitives.ReadUInt16BigEndian(expression.Slice(p + 2)), expression[p + 5], offsets),
                        offsets);
                    stack.Add(external != 0 ? new ExternalNode(external, area) : area);
                    break;
                }

                case DeletedReferenceToken:
                case DeletedAreaToken:
                    stack.Add(new DeletedNode(area: token.Code == DeletedAreaToken));
                    break;
                case FormulaTokens.MemoryArea:
                    fixups.SkipMemoryArea();
                    break;
                default:
                    // The other memory tokens carry nothing of their own; the subexpression after them is the formula.
                    break;
            }

            if (token.RawCode >= FirstOperandToken && token.Code is not FormulaTokens.MemoryArea and not MemoryErrorToken and not MemoryNoMemoryToken and not MemoryFunctionToken and not DefinitionMemoryFunctionToken and not DefinitionMemoryNoMemoryToken
                && stack.Count > 0 && stack[^1].Class == 0)
            {
                stack[^1].Class = (byte)(token.RawCode & ClassMask);
            }

            if (stack.Count > MaxDepth)
            {
                return null;
            }
        }

        return stack.Count == 1 ? stack[0] : null;
    }

    private static FormulaNode Pop(List<FormulaNode> stack)
    {
        var node = stack[^1];
        stack.RemoveAt(stack.Count - 1);
        return node;
    }

    private static bool Call(List<FormulaNode> stack, int number, int count, bool dialog)
    {
        if (stack.Count < count)
        {
            return false;
        }

        var arguments = stack.GetRange(stack.Count - count, count).ToArray();
        stack.RemoveRange(stack.Count - count, count);
        stack.Add(new CallNode(number, arguments, dialog));
        return true;
    }

    // A reference's row word and column byte (spec §15.2). In a definition a relative row is a 14-bit signed offset
    // and a relative column an 8-bit one (spec §11).
    private static CellPart Part(ushort rowWord, byte column, bool offsets)
    {
        bool rowRelative = RowWord.IsRowRelative(rowWord), columnRelative = RowWord.IsColumnRelative(rowWord);
        int row = RowWord.Row(rowWord);
        int col = column;
        if (offsets)
        {
            if (rowRelative)
            {
                row = (row << 18) >> 18;
            }

            if (columnRelative)
            {
                col = (sbyte)column;
            }
        }

        return new CellPart(row, col, rowRelative, columnRelative);
    }

    // An array constant's block: column count (0 meaning 256), row count, then typed elements (spec §12.5).
    internal static ArrayNode? ReadArray(ReadOnlySpan<byte> block)
    {
        int columns = block[0] == 0 ? 256 : block[0];
        int rows = BinaryPrimitives.ReadUInt16BigEndian(block.Slice(1));
        var values = new ExcelValue[rows * columns];
        int p = 3;
        for (int i = 0; i < values.Length; i++)
        {
            byte type = block[p++];
            switch (type)
            {
                case ArrayElementText:
                    values[i] = ExcelValue.FromText(MacRoman.GetString(block.Slice(p + 1, block[p])));
                    p += 1 + block[p];
                    continue;
                case ArrayElementNumber:
                    values[i] = ExcelValue.FromNumber(BinaryPrimitives.ReadDoubleBigEndian(block.Slice(p)));
                    break;
                case ArrayElementBoolean:
                    values[i] = ExcelValue.FromBoolean(block[p + 1] != 0);
                    break;
                case ArrayElementError when Enum.IsDefined((ExcelError)block[p + 1]):
                    values[i] = ExcelValue.FromError((ExcelError)block[p + 1]);
                    break;
                default:
                    return null;
            }

            p += 8;
        }

        return new ArrayNode(rows, columns, values);
    }
}
