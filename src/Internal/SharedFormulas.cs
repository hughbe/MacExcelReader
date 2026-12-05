using System.Buffers.Binary;

namespace MacExcelReader.Internal;

/// <summary>
/// The array formulas and tables of a sheet (spec §12.6) as Excel's editing commands treat them (docs/Calculation.md,
/// "Array formulas and tables"): the checks that refuse an edit changing part of one, and the records that follow
/// when one moves or is copied.
/// </summary>
internal static class SharedFormulas
{
    /// <summary>An array formula's or table's anchor and the cells it covers.</summary>
    public readonly record struct Block(ExcelCellAddress Anchor, ExcelRange Range, bool Table);

    /// <summary>How an edit treats the cells a rectangle holds (03.13 in 1.00).</summary>
    public enum Check
    {
        /// <summary>The cells change: an array or table may lie wholly inside the rectangle or wholly outside it.</summary>
        Change,

        /// <summary>
        /// The cells move: besides, a table moves only with the row above it, which holds its formulas, and the
        /// column left of it, which holds its values, so a table may not start at the rectangle's top row or left
        /// column, nor just below or right of it.
        /// </summary>
        Move,
    }

    // An array anchor's trailer: the marker word and a 0 byte, then the range (first and last row words, first and last
    // columns), three bytes left over from memory and the shared expression's length; then the expression and its
    // fix-ups. A table anchor's: the marker word and 0 byte, then its 18-byte record, whose inputs are a column byte and a
    // word holding the row above bit 2 and the deleted flag in bit 0. Any other cell's: its anchor's row word and column.
    private const int RangeOffset = 3, LengthOffset = 12, ExpressionOffset = 13;
    private const int FirstInputOffset = RangeOffset + 9, SecondInputOffset = RangeOffset + 15, InputFlagsOffset = RangeOffset + 14;
    private const int InputRowShift = 2;
    private const ushort InputDeleted = 0x0001;
    private const byte HasSecondInput = 0x80;
    private const byte ArrayToken = 0x01;

    /// <summary>The sheet's array formulas and tables.</summary>
    public static List<Block> Blocks(ExcelDocument document)
    {
        var blocks = new List<Block>();
        foreach (var entry in document.Cells.NonEmptyCells)
        {
            if (entry.GetCell().Formula is { IsSharedAnchor: true, SharedRange: { } range } formula)
            {
                blocks.Add(new Block(new ExcelCellAddress(entry.Row, entry.Column), range, formula.IsTable));
            }
        }

        return blocks;
    }

    /// <summary>
    /// Whether an edit of <paramref name="rect"/> would change part of an array formula or table, which Excel refuses
    /// with "Illegal array operation" or "Illegal table operation" (03.13 in 1.00): one reaching across an edge of the
    /// rectangle, and for cells that move a table cut off from its formulas or values (<see cref="Check.Move"/>).
    /// Blocks wholly inside <paramref name="lifted"/>, the cells a cut moves, do not count where they land.
    /// </summary>
    public static bool Crosses(ExcelDocument document, ExcelRange rect, Check check, ExcelRange? lifted = null)
    {
        foreach (var block in Blocks(document))
        {
            var range = block.Range;
            if (lifted is { } cut && Contains(cut, range))
            {
                continue;
            }

            bool rows = range.FirstRow <= rect.LastRow && range.LastRow >= rect.FirstRow;
            bool columns = range.FirstColumn <= rect.LastColumn && range.LastColumn >= rect.FirstColumn;
            if (rows && columns && !Contains(rect, range))
            {
                return true;
            }

            if (check == Check.Move && block.Table
                && (columns && (range.FirstRow == rect.FirstRow || range.FirstRow == rect.LastRow + 1)
                    || rows && (range.FirstColumn == rect.FirstColumn || range.FirstColumn == rect.LastColumn + 1)))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Whether an edit of <paramref name="range"/> line by line splits an array formula or table (2c.08 in 1.00): it
    /// holds a table cell, or an array not inside a single row of it when the lines are rows, or a single column when
    /// they are columns. SORT refuses it with #VALUE! (`Array Editing` I20, I21), DATA.SERIES, whose lines are always
    /// taken as rows, with TRUE (R12, R23, R27).
    /// </summary>
    public static bool SplitsLines(ExcelDocument document, ExcelRange range, bool rows)
    {
        foreach (var block in Blocks(document))
        {
            var shared = block.Range;
            if (shared.FirstRow > range.LastRow || shared.LastRow < range.FirstRow || shared.FirstColumn > range.LastColumn || shared.LastColumn < range.FirstColumn)
            {
                continue;
            }

            bool whole = rows
                ? shared.FirstRow == shared.LastRow && shared.FirstColumn >= range.FirstColumn && shared.LastColumn <= range.LastColumn
                : shared.FirstColumn == shared.LastColumn && shared.FirstRow >= range.FirstRow && shared.LastRow <= range.LastRow;
            if (block.Table || !whole)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// A cell of an array formula or table after its cells moved, every reference given to <paramref name="map"/>:
    /// a member's anchor, an anchor's range, an array's shared expression (its memory areas worked out again), and a
    /// table's inputs, a deleted one keeping its place and showing #REF!. Null when nothing changed.
    /// </summary>
    public static ExcelFormula? Remap(ExcelFormula formula, Func<CellArea, CellArea?> map)
    {
        var fixups = formula.Fixups;
        byte[] output;
        if (!formula.IsSharedAnchor)
        {
            var anchor = CellArea.Of(RowWord.Row(BinaryPrimitives.ReadUInt16BigEndian(fixups)), fixups[2]);
            if (map(anchor) is not { } moved || moved == anchor)
            {
                return null;
            }

            output = fixups.ToArray();
            BinaryPrimitives.WriteUInt16BigEndian(output, (ushort)moved.FirstRow);
            output[2] = (byte)moved.FirstColumn;
        }
        else
        {
            output = fixups.ToArray();
            var range = new CellArea(ReadWord(fixups, RangeOffset), ReadWord(fixups, RangeOffset + 2), fixups[RangeOffset + 4], fixups[RangeOffset + 5]);
            if (map(range) is { } movedRange)
            {
                WriteRange(output, movedRange);
            }

            if (formula.IsTable)
            {
                MapInput(output, FirstInputOffset, map);
                if ((fixups[InputFlagsOffset] & HasSecondInput) != 0)
                {
                    MapInput(output, SecondInputOffset, map);
                }
            }
            else
            {
                int length = fixups[LengthOffset];
                var expression = fixups.Slice(ExpressionOffset, length);
                var sharedFixups = fixups[(ExpressionOffset + length)..];
                var adjusted = ReferenceEditor.Adjust(expression, map) ?? expression.ToArray();
                var rebuilt = ReferenceEditor.RebuildMemoryAreas(adjusted, sharedFixups);
                output = [.. output.AsSpan(0, ExpressionOffset), .. adjusted, .. rebuilt];
            }

            if (output.AsSpan().SequenceEqual(fixups))
            {
                return null;
            }
        }

        var remapped = new ExcelFormula(formula.Expression, output);
        remapped.SetResult(formula.Result);
        return remapped;
    }

    // A table input after its cell moved, or marked deleted where it was.
    private static void MapInput(byte[] fixups, int offset, Func<CellArea, CellArea?> map)
    {
        ushort word = BinaryPrimitives.ReadUInt16BigEndian(fixups.AsSpan(offset + 1));
        if ((word & InputDeleted) != 0)
        {
            return;
        }

        var input = CellArea.Of(word >> InputRowShift, fixups[offset]);
        if (map(input) is not { } moved)
        {
            BinaryPrimitives.WriteUInt16BigEndian(fixups.AsSpan(offset + 1), (ushort)(word | InputDeleted));
        }
        else
        {
            fixups[offset] = (byte)moved.FirstColumn;
            BinaryPrimitives.WriteUInt16BigEndian(fixups.AsSpan(offset + 1), (ushort)((moved.FirstRow << InputRowShift) | (word & ((1 << InputRowShift) - 1))));
        }
    }

    /// <summary>
    /// Pastes part of an array formula copied from <paramref name="anchor"/>: a new array over
    /// <paramref name="range"/>, its relative references moved by as far as its anchor is from the copied one
    /// (`Array Editing` A08, A09: C4 of the array at C3 pasted at H7 is an array of H7 alone, A3:A5 become F7:F9).
    /// </summary>
    public static void PasteArray(ExcelDocument document, ExcelFormula anchor, ExcelCellAddress from, ExcelRange range)
    {
        var fixups = anchor.Fixups;
        int length = fixups[LengthOffset];
        var (expression, sharedFixups) = ReferenceEditor.CopyExpression(
            fixups.Slice(ExpressionOffset, length), fixups[(ExpressionOffset + length)..], range.FirstRow - from.Row, range.FirstColumn - from.Column);
        byte[] trailer = [.. fixups[..ExpressionOffset], .. expression, .. sharedFixups];
        trailer[LengthOffset] = (byte)expression.Length;
        WriteRange(trailer, new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn));
        for (int row = range.FirstRow; row <= range.LastRow; row++)
        {
            for (int column = range.FirstColumn; column <= range.LastColumn; column++)
            {
                byte[] cellTrailer = row == range.FirstRow && column == range.FirstColumn
                    ? trailer
                    : [(byte)(range.FirstRow >> 8), (byte)range.FirstRow, (byte)range.FirstColumn];
                // A cell pasted onto the same cell of the same array keeps its value (`Array Editing` P17).
                var cell = document.Cells[row, column];
                if (cell.Formula is { IsArrayFormula: true } old && old.Fixups.SequenceEqual(cellTrailer))
                {
                    continue;
                }

                var formula = new ExcelFormula([ArrayToken, 0, 0, 0], cellTrailer);
                formula.SetResult(0);
                cell.SetFormula(formula);
            }
        }
    }

    private static bool Contains(ExcelRange outer, ExcelRange inner)
        => inner.FirstRow >= outer.FirstRow && inner.LastRow <= outer.LastRow && inner.FirstColumn >= outer.FirstColumn && inner.LastColumn <= outer.LastColumn;

    private static int ReadWord(ReadOnlySpan<byte> data, int offset) => BinaryPrimitives.ReadUInt16BigEndian(data[offset..]);

    private static void WriteRange(byte[] trailer, CellArea range)
    {
        BinaryPrimitives.WriteUInt16BigEndian(trailer.AsSpan(RangeOffset), (ushort)range.FirstRow);
        BinaryPrimitives.WriteUInt16BigEndian(trailer.AsSpan(RangeOffset + 2), (ushort)range.LastRow);
        trailer[RangeOffset + 4] = (byte)range.FirstColumn;
        trailer[RangeOffset + 5] = (byte)range.LastColumn;
    }
}
