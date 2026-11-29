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
    /// off the sheet is #REF!. Null for one the editor cannot copy (array formulas, tables, intersections it caches).
    /// </summary>
    public static ExcelFormula? Copy(ExcelFormula formula, int rows, int columns)
    {
        if (formula.IsArrayFormula || formula.IsTable || HasMemoryAreas(formula.Expression))
        {
            return null;
        }

        var expression = formula.Expression.ToArray();
        foreach (var token in FormulaTokens.Enumerate(formula.Expression))
        {
            int p = token.Offset + 1;
            if (token.Code == 0x24)
            {
                if (!MoveEnd(expression, p, expression[p + 2], rows, columns, out byte column))
                {
                    MakeDeleted(expression, token, 3);
                    continue;
                }

                expression[p + 2] = column;
            }
            else if (token.Code == 0x25)
            {
                if (!MoveEnd(expression, p, expression[p + 4], rows, columns, out byte first)
                    || !MoveEnd(expression, p + 2, expression[p + 5], rows, columns, out byte last))
                {
                    MakeDeleted(expression, token, 6);
                    continue;
                }

                expression[p + 4] = first;
                expression[p + 5] = last;
            }
        }

        var copy = new ExcelFormula(expression, formula.Fixups);
        copy.SetResult(formula.Result);
        return copy;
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
                MakeDeleted(output, token, single ? 3 : 6);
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

    public static bool HasMemoryAreas(ReadOnlySpan<byte> expression)
    {
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            if (token.Code is 0x26 or 0x27)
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

    // A deleted reference of the same class: 2A for a cell, 2B for an area, its operands cleared.
    private static void MakeDeleted(byte[] expression, FormulaToken token, int operands)
    {
        int classOffset = token.RawCode - token.Code;
        expression[token.Offset] = (byte)((token.Code is 0x24 or 0x2C ? 0x2A : 0x2B) + classOffset);
        expression.AsSpan(token.Offset + 1, operands).Clear();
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
