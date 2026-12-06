using System.Buffers;
using System.Runtime.InteropServices;

namespace MacExcelReader;

/// <summary>
/// The lookup vectors of a document's cells that LOOKUP, VLOOKUP, HLOOKUP and MATCH's type 1 search, kept so a search
/// takes a binary search rather than a pass over every cell. Excel passes over the cells in order, skipping those of
/// another type and stopping at the first value greater than the one looked up, and takes the last before it; that
/// one is just before the first place where the greatest value so far exceeds the one looked up, which a binary search
/// over those greatest values finds whether or not the vector is sorted. Only vectors of constants are kept (a
/// formula's value can change while the document is recalculated), and all of them are dropped when any cell's content
/// changes.
/// </summary>
internal sealed class SortedVectors(ExcelCellGrid grid)
{
    /// <summary>Vectors shorter than this are searched in place.</summary>
    public const int MinLength = 16;

    private readonly Dictionary<Key, Vector?> _vectors = [];
    private int _version = -1;

    /// <summary>
    /// Finds the place of the last value not greater than <paramref name="value"/> among the cells of its type, -1 if
    /// every one is greater; false if the vector holds a formula, or text the plain comparison does not order.
    /// </summary>
    public bool TryFind(int row, int column, int length, bool down, ExcelValue value, out int found)
    {
        found = -1;
        if (value.Kind is not (ExcelValueKind.Number or ExcelValueKind.Text or ExcelValueKind.Boolean)
            || (value.Kind == ExcelValueKind.Text && !System.Text.Ascii.IsValid(value.Text)))
        {
            return false;
        }

        if (_version != grid.ContentVersion)
        {
            _vectors.Clear();
            _version = grid.ContentVersion;
        }

        ref var vector = ref CollectionsMarshal.GetValueRefOrAddDefault(_vectors, new Key(row, column, length, down, value.Kind), out bool exists);
        if (!exists)
        {
            vector = Vector.Read(grid, row, column, length, down, value.Kind);
        }

        if (vector is null)
        {
            return false;
        }

        // The first place where the greatest value so far exceeds the one looked up.
        var greatest = vector.Greatest;
        int low = 0, high = greatest.Length;
        while (low < high)
        {
            int middle = (low + high) >>> 1;
            if (FormulaEvaluator.CompareValues(greatest[middle], value) > 0)
            {
                high = middle;
            }
            else
            {
                low = middle + 1;
            }
        }

        found = low == 0 ? -1 : vector.Places[low - 1];
        return true;
    }

    private readonly record struct Key(int Row, int Column, int Length, bool Down, ExcelValueKind Kind);

    // The places of the vector's values of one type, and the greatest of them up to each.
    private sealed class Vector(int[] places, ExcelValue[] greatest)
    {
        public int[] Places => places;

        public ExcelValue[] Greatest => greatest;

        public static Vector? Read(ExcelCellGrid grid, int row, int column, int length, bool down, ExcelValueKind kind)
        {
            int[] places = ArrayPool<int>.Shared.Rent(length);
            ExcelValue[] greatest = ArrayPool<ExcelValue>.Shared.Rent(length);
            try
            {
                int count = 0;
                for (int i = 0; i < length; i++)
                {
                    var cell = down ? grid.Find(row + i, column) : grid.Find(row, column + i);
                    if (cell is null)
                    {
                        continue;
                    }

                    if (cell.Type is ExcelCellType.Formula or ExcelCellType.NumericFormula)
                    {
                        return null;
                    }

                    var value = cell.Value;
                    if (value.Kind != kind)
                    {
                        continue;
                    }

                    if (kind == ExcelValueKind.Text && !System.Text.Ascii.IsValid(value.Text))
                    {
                        return null;
                    }

                    places[count] = i;
                    greatest[count] = count > 0 && FormulaEvaluator.CompareValues(greatest[count - 1], value) >= 0 ? greatest[count - 1] : value;
                    count++;
                }

                return new Vector(places[..count], greatest[..count]);
            }
            finally
            {
                ArrayPool<int>.Shared.Return(places);
                ArrayPool<ExcelValue>.Shared.Return(greatest, clearArray: true);
            }
        }
    }
}
