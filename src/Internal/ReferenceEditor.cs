using System.Buffers.Binary;

namespace MacExcelReader.Internal;

/// <summary>
/// Rewrites the references in formula tokens when cells are copied, moved, inserted or deleted, as Excel's editing
/// commands do (docs/Calculation.md): a cell reference (<c>24</c>) or area (<c>25</c>) is changed in place, and one
/// that no longer refers to any cell becomes a deleted reference (<c>2A</c>, <c>2B</c>) of the same class.
/// </summary>
internal static class ReferenceEditor
{
    private const int MaxRow = 16383, MaxColumn = 255;

    /// <summary>
    /// A formula copied by rows and columns (FILL, COPY and PASTE): its relative references move with it; one moved
    /// off the sheet is #REF!. Null for a cell of an array formula or table, which <see cref="SharedFormulas"/> copies.
    /// </summary>
    public static ExcelFormula? Copy(ExcelFormula formula, int rows, int columns)
    {
        if (formula.IsArrayFormula || formula.IsTable)
        {
            return null;
        }

        var (expression, fixups) = CopyExpression(formula.Expression, formula.Fixups, rows, columns);
        var copy = new ExcelFormula(expression, fixups);
        copy.SetResult(formula.Result);
        return copy;
    }

    /// <summary>
    /// An expression and its fix-ups copied by rows and columns: relative references move, one moved off the sheet
    /// is #REF!, and each memory area's areas are worked out again (<see cref="RebuildMemoryAreas"/>).
    /// </summary>
    public static (byte[] Expression, byte[] Fixups) CopyExpression(ReadOnlySpan<byte> source, ReadOnlySpan<byte> fixups, int rows, int columns)
    {
        var expression = source.ToArray();
        foreach (var token in FormulaTokens.Enumerate(source))
        {
            int p = token.Offset + 1;
            if (token.Code == 0x24)
            {
                if (!MoveEnd(expression, p, expression[p + 2], rows, columns, out byte column))
                {
                    MakeDeleted(expression, token);
                    expression.AsSpan(p, 3).Clear();
                    continue;
                }

                expression[p + 2] = column;
            }
            else if (token.Code == 0x25)
            {
                if (!MoveEnd(expression, p, expression[p + 4], rows, columns, out byte first)
                    || !MoveEnd(expression, p + 2, expression[p + 5], rows, columns, out byte last))
                {
                    MakeDeleted(expression, token);
                    expression.AsSpan(p, 6).Clear();
                    continue;
                }

                expression[p + 4] = first;
                expression[p + 5] = last;
            }
        }

        return (expression, RebuildMemoryAreas(expression, fixups));
    }

    // Moves one end of a reference: each relative part by the offset.
    private static bool MoveEnd(byte[] expression, int at, byte column, int rows, int columns, out byte newColumn)
    {
        ushort word = BinaryPrimitives.ReadUInt16BigEndian(expression.AsSpan(at));
        int row = RowWord.Row(word) + (RowWord.IsRowRelative(word) ? rows : 0);
        int col = column + (RowWord.IsColumnRelative(word) ? columns : 0);
        newColumn = (byte)col;
        if (row is < 0 or > MaxRow || col is < 0 or > MaxColumn)
        {
            return false;
        }

        BinaryPrimitives.WriteUInt16BigEndian(expression.AsSpan(at), (ushort)((word & RowWord.Flags) | row));
        return true;
    }

    /// <summary>
    /// A formula's references after cells move: each cell or area is given to <paramref name="map"/>, which returns
    /// where it now is, or null when its cells are gone (#REF!). Null when nothing changed.
    /// </summary>
    public static byte[]? Adjust(ReadOnlySpan<byte> expression, Func<CellArea, CellArea?> map)
    {
        byte[]? output = null;
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            int p = token.Offset + 1;
            CellArea area;
            bool single = token.Code is 0x24 or 0x2C;
            if (token.Code is 0x2C or 0x2D && HasRelativePart(expression, p, token.Code == 0x2D))
            {
                // A name's reference with a relative part holds an offset, which does not move.
                continue;
            }

            if (single)
            {
                int row = RowWord.Row(BinaryPrimitives.ReadUInt16BigEndian(expression[p..]));
                area = CellArea.Of(row, expression[p + 2]);
            }
            else if (token.Code is 0x25 or 0x2D)
            {
                area = new CellArea(RowWord.Row(BinaryPrimitives.ReadUInt16BigEndian(expression[p..])), RowWord.Row(BinaryPrimitives.ReadUInt16BigEndian(expression[(p + 2)..])), expression[p + 4], expression[p + 5]);
            }
            else
            {
                continue;
            }

            var moved = map(area);
            if (moved == area)
            {
                continue;
            }

            output ??= expression.ToArray();
            if (moved is not { } to)
            {
                MakeDeleted(output, token);
                continue;
            }

            if (single)
            {
                WriteRow(output, p, to.FirstRow);
                output[p + 2] = (byte)to.FirstColumn;
            }
            else
            {
                WriteRow(output, p, to.FirstRow);
                WriteRow(output, p + 2, to.LastRow);
                output[p + 4] = (byte)to.FirstColumn;
                output[p + 5] = (byte)to.LastColumn;
            }
        }

        return output;
    }

    private static bool HasRelativePart(ReadOnlySpan<byte> expression, int at, bool area)
    {
        ushort first = BinaryPrimitives.ReadUInt16BigEndian(expression[at..]);
        ushort last = area ? BinaryPrimitives.ReadUInt16BigEndian(expression[(at + 2)..]) : first;
        return ((first | last) & RowWord.Flags) != 0;
    }

    /// <summary>
    /// The fix-ups with each memory area's areas worked out again from the references of its subexpression, as Excel
    /// does when an edit moves them (`Array Editing` I15: <c>SUM(A3:A5 A4:A6)</c> with A3:A5 cut to H7 is
    /// <c>SUM(H7:H9 A6:H8)</c>, its areas H7:H8). A subexpression the editor cannot work out keeps its areas.
    /// </summary>
    public static byte[] RebuildMemoryAreas(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> fixups)
    {
        if (!HasMemoryAreas(expression))
        {
            return fixups.ToArray();
        }

        var output = new List<byte>(fixups.Length);
        int position = 0;
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            int start = position;
            switch (token.Code)
            {
                case FormulaTokens.Name or FormulaTokens.ExternalSheet:
                    FormulaTokens.Skip(fixups, ref position, 2);
                    break;
                case FormulaTokens.Array:
                    FormulaTokens.SkipArrayBlock(fixups, ref position);
                    break;
                case FormulaTokens.MemoryArea:
                    FormulaTokens.Skip(fixups, ref position, FormulaTokens.ReadWord(fixups, ref position) * AreaSize);
                    int length = expression[token.Offset + MemoryLengthOffset];
                    if (AreasOf(expression.Slice(token.Offset + token.Length, length)) is { } areas)
                    {
                        output.Add((byte)(areas.Count >> 8));
                        output.Add((byte)areas.Count);
                        foreach (var area in areas)
                        {
                            output.Add((byte)(area.FirstRow >> 8));
                            output.Add((byte)area.FirstRow);
                            output.Add((byte)(area.LastRow >> 8));
                            output.Add((byte)area.LastRow);
                            output.Add((byte)area.FirstColumn);
                            output.Add((byte)area.LastColumn);
                        }

                        continue;
                    }

                    break;
                default:
                    continue;
            }

            output.AddRange(fixups[start..position]);
        }

        output.AddRange(fixups[position..]);
        return [.. output];
    }

    // A memory area's fix-ups: a word counting its areas, then each area's first and last row words and first and last
    // columns. Its token's operand byte giving the subexpression's length.
    private const int AreaSize = 6, MemoryLengthOffset = 4;

    // The operators a memory area's subexpression joins references with (spec §15.4).
    private const byte IntersectionOperator = 0x0F, UnionOperator = 0x10, RangeOperator = 0x11, Parentheses = 0x15;

    // The areas a memory area's subexpression stands for, as the compiler works them out: an intersection is every
    // overlap of an area of the left with one of the right, a union both sides' areas (none when either has none), and
    // a range the box around them. Null for anything else.
    private static List<CellArea>? AreasOf(ReadOnlySpan<byte> subexpression)
    {
        var stack = new Stack<List<CellArea>>();
        foreach (var token in FormulaTokens.Enumerate(subexpression))
        {
            int p = token.Offset + 1;
            switch (token.Code)
            {
                case 0x24:
                    stack.Push([CellArea.Of(RowWord.Row(BinaryPrimitives.ReadUInt16BigEndian(subexpression[p..])), subexpression[p + 2])]);
                    break;
                case 0x25:
                {
                    int firstRow = RowWord.Row(BinaryPrimitives.ReadUInt16BigEndian(subexpression[p..]));
                    int lastRow = RowWord.Row(BinaryPrimitives.ReadUInt16BigEndian(subexpression[(p + 2)..]));
                    int firstColumn = subexpression[p + 4], lastColumn = subexpression[p + 5];
                    stack.Push([new CellArea(Math.Min(firstRow, lastRow), Math.Max(firstRow, lastRow), Math.Min(firstColumn, lastColumn), Math.Max(firstColumn, lastColumn))]);
                    break;
                }

                case 0x2A or 0x2B:
                    stack.Push([]);
                    break;
                case Parentheses:
                    break;
                case IntersectionOperator or UnionOperator or RangeOperator when stack.Count >= 2:
                {
                    var right = stack.Pop();
                    var left = stack.Pop();
                    stack.Push(Combine(token.Code, left, right));
                    break;
                }

                default:
                    return null;
            }
        }

        return stack.Count == 1 ? stack.Pop() : null;
    }

    private static List<CellArea> Combine(byte operation, List<CellArea> left, List<CellArea> right)
    {
        if (operation != IntersectionOperator)
        {
            if (left.Count == 0 || right.Count == 0)
            {
                return [];
            }

            if (operation == UnionOperator)
            {
                return [.. left, .. right];
            }

            int firstRow = int.MaxValue, lastRow = 0, firstColumn = int.MaxValue, lastColumn = 0;
            foreach (var area in (List<CellArea>)[.. left, .. right])
            {
                firstRow = Math.Min(firstRow, area.FirstRow);
                lastRow = Math.Max(lastRow, area.LastRow);
                firstColumn = Math.Min(firstColumn, area.FirstColumn);
                lastColumn = Math.Max(lastColumn, area.LastColumn);
            }

            return [new CellArea(firstRow, lastRow, firstColumn, lastColumn)];
        }

        var overlaps = new List<CellArea>();
        foreach (var x in left)
        {
            foreach (var y in right)
            {
                int firstRow = Math.Max(x.FirstRow, y.FirstRow), lastRow = Math.Min(x.LastRow, y.LastRow);
                int firstColumn = Math.Max(x.FirstColumn, y.FirstColumn), lastColumn = Math.Min(x.LastColumn, y.LastColumn);
                if (firstRow <= lastRow && firstColumn <= lastColumn)
                {
                    overlaps.Add(new CellArea(firstRow, lastRow, firstColumn, lastColumn));
                }
            }
        }

        return overlaps;
    }

    public static bool HasMemoryAreas(ReadOnlySpan<byte> expression)
    {
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            if (token.Code == FormulaTokens.MemoryArea)
            {
                return true;
            }
        }

        return false;
    }

    private static void WriteRow(byte[] expression, int at, int row)
    {
        ushort word = BinaryPrimitives.ReadUInt16BigEndian(expression.AsSpan(at));
        BinaryPrimitives.WriteUInt16BigEndian(expression.AsSpan(at), (ushort)((word & RowWord.Flags) | row));
    }

    // A deleted reference of the same class: 2A for a cell, 2B for an area, keeping the operands it had, as Excel does
    // (`Array Editing`: SUM(C3:C5) with C3:C5 deleted is 2B C0 02 C0 04 02 02).
    private static void MakeDeleted(byte[] expression, FormulaToken token)
    {
        int classOffset = token.RawCode - token.Code;
        expression[token.Offset] = (byte)((token.Code is 0x24 or 0x2C ? 0x2A : 0x2B) + classOffset);
    }

    /// <summary>
    /// Where an area is after rows or columns of cells are inserted (<paramref name="count"/> above 0) or deleted (below
    /// 0) at <paramref name="at"/>, in the band of the other axis from <paramref name="bandFirst"/> to
    /// <paramref name="bandLast"/> (the whole sheet for whole rows or columns). An area reaching outside the band is
    /// left as it is; one whose cells are all deleted is null.
    /// </summary>
    public static CellArea? Shift(CellArea area, bool rows, int at, int count, int bandFirst, int bandLast)
    {
        int first = rows ? area.FirstRow : area.FirstColumn, last = rows ? area.LastRow : area.LastColumn;
        int otherFirst = rows ? area.FirstColumn : area.FirstRow, otherLast = rows ? area.LastColumn : area.LastRow;
        if (otherFirst < bandFirst || otherLast > bandLast)
        {
            return area;
        }

        if (count > 0)
        {
            first += first >= at ? count : 0;
            last += last >= at ? count : 0;
        }
        else
        {
            int end = at - count - 1;
            if (first >= at && last <= end)
            {
                return null;
            }

            first = first < at ? first : first > end ? first + count : at;
            last = last < at ? last : last > end ? last + count : at - 1;
        }

        int max = rows ? MaxRow : MaxColumn;
        first = Math.Min(first, max);
        last = Math.Min(last, max);
        return rows ? area with { FirstRow = first, LastRow = last } : area with { FirstColumn = first, LastColumn = last };
    }
}
