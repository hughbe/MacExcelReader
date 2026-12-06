using System.Numerics;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// What a document's formulas depend on, kept up to date as cells change: the cells and areas each formula refers to, as
/// Excel's dependencies count them (<see cref="ExcelDocument.VisitReferences{TVisitor}(ref TVisitor)"/> and
/// <see cref="ExcelDocument.VisitSharedReferences{TVisitor}(ref TVisitor)"/>), indexed by row so that a change finds the
/// formulas it touches without looking at every reference; the array formulas and tables; and the formulas read
/// waiting to be recalculated. Built once for a document, then caught up from the cells whose formulas changed
/// (<see cref="ExcelCellGrid.FormulaLog"/>), and built again when a name's definition changes, which can change any
/// formula's references.
/// </summary>
internal sealed class DependencyIndex
{
    // Past this many formula changes waiting, building the index again is cheaper than catching up.
    internal const int MaxLoggedChanges = 4096;

    // The fewest rows the tree of references covers, so that a macro filling rows seldom makes it grow; it grows to
    // cover any row a change asks about.
    private const int MinCapacity = 1024;

    private readonly ExcelDocument _document;
    private readonly ulong _names;

    // Each formula's references, by cell.
    private readonly Dictionary<int, Dependency[]> _references = [];

    // The references by the rows they cover, a segment tree over the rows: node 1 covers rows 0 to _capacity - 1 and
    // node i's children 2i and 2i + 1 its halves, and a reference sits in the fewest nodes whose rows make up its own,
    // so the references covering a row are those in the nodes on its leaf's path to the root. Each node's references
    // are in the order a visit of the whole document finds them (Dependency.Order), the order a change recalculates
    // their formulas in.
    private int _capacity;
    private Node?[] _nodes = [];
    private readonly Node[] _path = new Node[BitOperations.Log2(ExcelCellGrid.MaxRows) + 1];

    // Which touching (BeginTouching) is under way, so a node knows when all its formulas were taken in this one.
    private int _generation;

    // The anchors of the array formulas and tables and the range of each of their cells, and the formulas read waiting;
    // the anchors and the waiting formulas by cell, in ascending order.
    private readonly List<int> _anchors = [];
    private readonly Dictionary<int, ExcelRange> _blockCells = [];
    private readonly List<int> _readWaiting = [];
    private SharedFormulas.Block[]? _blocks;

    private readonly List<Dependency> _collected = [];
    private readonly HashSet<int> _following = [];
    private readonly HashSet<int> _changed = [];

    private DependencyIndex(ExcelDocument document, ulong names)
    {
        _document = document;
        _names = names;
    }

    /// <summary>The array formulas and tables, row by row.</summary>
    public ReadOnlySpan<SharedFormulas.Block> Blocks => _blocks ??= MakeBlocks();

    /// <summary>The formulas read waiting to be recalculated (their link word neither 00 00 nor FF FE, spec §12.3), row by row.</summary>
    public IReadOnlyList<int> ReadWaiting => _readWaiting;

    /// <summary>Whether a formula was read waiting to be recalculated.</summary>
    public bool IsReadWaiting(int key) => _readWaiting.BinarySearch(key) >= 0;

    /// <summary>Gets the range of the array formula or table a cell is part of.</summary>
    public bool TryGetBlock(int key, out ExcelRange range) => _blockCells.TryGetValue(key, out range);

    /// <summary>Gets the document's index, caught up with its cells' changes.</summary>
    public static DependencyIndex Of(ExcelDocument document)
    {
        var grid = document.Cells;
        ulong names = document.NamesFingerprint();
        if (grid.Dependencies is { } index && index._names == names && grid.FormulaLog is { } log)
        {
            if (log.Count > 0)
            {
                index.CatchUp(log);
                log.Clear();
            }

            return index;
        }

        index = new DependencyIndex(document, names);
        index.Build();
        grid.Dependencies = index;
        grid.FormulaLog = [];
        return index;
    }

    /// <summary>Starts working out what a change touches, the formulas taken so far starting empty.</summary>
    public void BeginTouching() => _generation++;

    /// <summary>
    /// Takes the formulas a change to a cell touches, if any reference covers the cell, in the order of their
    /// references: a formula referring to a cell in its row, unless the reference lies wholly in the formula's own
    /// column and misses the cell (docs/Calculation.md, "What a change recalculates"). Each formula not taken already
    /// is added to <paramref name="taken"/> and <paramref name="queue"/>; <paramref name="taken"/> only grows from
    /// <see cref="BeginTouching"/> on.
    /// </summary>
    public void Touch(int row, int column, HashSet<int> taken, Queue<int> queue)
    {
        if ((uint)row >= ExcelCellGrid.MaxRows || (uint)column >= ExcelCellGrid.MaxColumns)
        {
            return;
        }

        if (row >= _capacity)
        {
            Grow(row);
        }

        // The nodes covering the row; a node whose formulas were all taken has nothing more to give, but still says
        // whether a reference covers the cell.
        bool referenced = false;
        int count = 0;
        for (int i = row + _capacity; i > 0; i >>= 1)
        {
            if (_nodes[i] is not { Count: > 0 } node)
            {
                continue;
            }

            referenced |= node.CoversColumn(column);
            if (node.Exhausted != _generation)
            {
                _path[count++] = node;
            }
        }

        if (!referenced || count == 0)
        {
            return;
        }

        // The nodes' lists merged, so the formulas come in the order of their references.
        Span<int> next = stackalloc int[count];
        Span<int> settled = stackalloc int[count];
        next.Clear();
        settled.Clear();
        while (true)
        {
            int best = -1;
            long order = long.MaxValue;
            for (int k = 0; k < count; k++)
            {
                var items = _path[k].Items;
                if (next[k] < items.Length && items[next[k]].Order < order)
                {
                    best = k;
                    order = items[next[k]].Order;
                }
            }

            if (best < 0)
            {
                break;
            }

            ref readonly var item = ref _path[best].Items[next[best]++];
            bool inColumns = column >= item.FirstColumn && column <= item.LastColumn;
            if (item.FirstColumn != item.FormulaColumn || item.LastColumn != item.FormulaColumn || inColumns)
            {
                if (taken.Add(item.FormulaKey))
                {
                    queue.Enqueue(item.FormulaKey);
                }

                settled[best]++;
            }
            else if (taken.Contains(item.FormulaKey))
            {
                settled[best]++;
            }
        }

        for (int k = 0; k < count; k++)
        {
            if (settled[k] == _path[k].Count)
            {
                _path[k].Exhausted = _generation;
            }
        }

        _path.AsSpan(0, count).Clear();
    }

    private void Build()
    {
        foreach (var entry in _document.Cells.NonEmptyCells)
        {
            if (entry.Type is ExcelCellType.Formula or ExcelCellType.NumericFormula)
            {
                Read(CellKey.Of(entry.Row, entry.Column));
            }
        }

        PlaceAll((int)BitOperations.RoundUpToPowerOf2((uint)Math.Max(_document.Cells.RowCount, MinCapacity)));
    }

    // Makes the tree cover a row, placing every reference again.
    private void Grow(int row) => PlaceAll((int)BitOperations.RoundUpToPowerOf2((uint)row + 1));

    // Places every reference in a tree over the given number of rows, in order, so each list is built by appending.
    private void PlaceAll(int capacity)
    {
        _capacity = capacity;
        _nodes = new Node?[2 * capacity];
        var all = new List<Dependency>();
        foreach (var references in _references.Values)
        {
            all.AddRange(references);
        }

        all.Sort(OrderComparer.Instance);
        foreach (var item in all)
        {
            Place(item, append: true);
        }
    }

    // Catches up with the cells whose formulas changed: each one's old entries out, its current formula's in.
    private void CatchUp(List<int> log)
    {
        var changed = _changed;
        changed.Clear();
        foreach (int key in CollectionsMarshal.AsSpan(log))
        {
            changed.Add(key);
        }

        foreach (int key in changed)
        {
            Forget(key);
        }

        foreach (int key in changed)
        {
            Read(key);
            if (_references.TryGetValue(key, out var references))
            {
                foreach (var item in references)
                {
                    Place(item, append: false);
                }
            }
        }
    }

    // Reads a cell's references, block and waiting state into the tables by cell (not the row lists).
    private void Read(int key)
    {
        int row = CellKey.Row(key), column = CellKey.Column(key);
        if (_document.Cells.Find(row, column)?.Formula is not { } formula)
        {
            return;
        }

        var collector = new Collector { Items = _collected, Key = key };
        _collected.Clear();
        _document.VisitReferences(row, column, _following, ref collector);
        collector.Pass = 1;
        _document.VisitSharedReferences(row, column, _following, ref collector);
        if (_collected.Count > 0)
        {
            _references[key] = [.. _collected];
        }

        if (formula is { IsSharedAnchor: true, SharedRange: { } range })
        {
            InsertSorted(_anchors, key);
            for (int r = range.FirstRow; r <= range.LastRow; r++)
            {
                for (int c = range.FirstColumn; c <= range.LastColumn; c++)
                {
                    _blockCells[CellKey.Of(r, c)] = range;
                }
            }

            _blocks = null;
        }

        if (formula.Reserved[..2] is not ([0, 0] or [0xFF, 0xFE]))
        {
            InsertSorted(_readWaiting, key);
        }
    }

    private void Forget(int key)
    {
        if (_references.Remove(key, out var references))
        {
            foreach (var item in references)
            {
                Place(item, append: false, remove: true);
            }
        }

        if (Remove(_anchors, key))
        {
            if (_blockCells.TryGetValue(key, out var range))
            {
                for (int r = range.FirstRow; r <= range.LastRow; r++)
                {
                    for (int c = range.FirstColumn; c <= range.LastColumn; c++)
                    {
                        _blockCells.Remove(CellKey.Of(r, c));
                    }
                }
            }

            _blocks = null;
        }

        Remove(_readWaiting, key);
    }

    // Puts a reference in (or takes it out of) the nodes whose rows make up the rows it covers on the sheet, in order:
    // at the end while building.
    private void Place(in Dependency item, bool append, bool remove = false)
    {
        int first = Math.Max(item.FirstRow, 0), last = Math.Min(item.LastRow, _capacity - 1);
        for (int low = first + _capacity, high = last + _capacity + 1; low < high; low >>= 1, high >>= 1)
        {
            if ((low & 1) != 0)
            {
                PlaceIn(low++, item, append, remove);
            }

            if ((high & 1) != 0)
            {
                PlaceIn(--high, item, append, remove);
            }
        }
    }

    private void PlaceIn(int index, in Dependency item, bool append, bool remove)
    {
        if (remove)
        {
            _nodes[index]?.Remove(item);
            return;
        }

        (_nodes[index] ??= new Node()).Add(item, append);
    }

    private SharedFormulas.Block[] MakeBlocks()
    {
        var blocks = new SharedFormulas.Block[_anchors.Count];
        for (int i = 0; i < blocks.Length; i++)
        {
            int key = _anchors[i];
            var formula = _document.Cells.Find(CellKey.Row(key), CellKey.Column(key))!.Formula!;
            blocks[i] = new SharedFormulas.Block(CellKey.Address(key), formula.SharedRange!.Value, formula.IsTable);
        }

        return blocks;
    }

    private static void InsertSorted(List<int> list, int key)
    {
        int at = list.BinarySearch(key);
        if (at < 0)
        {
            list.Insert(~at, key);
        }
    }

    private static bool Remove(List<int> list, int key)
    {
        int at = list.BinarySearch(key);
        if (at < 0)
        {
            return false;
        }

        list.RemoveAt(at);
        return true;
    }

    /// <summary>
    /// A formula's reference to a cell or area, with its place in a visit of the whole document: every formula's own
    /// references, row by row, then every array formula's and table's, each formula's in the order it visits them.
    /// </summary>
    private readonly record struct Dependency(long Order, int FormulaKey, int FormulaColumn, int FirstRow, int FirstColumn, int LastRow, int LastColumn);

    // A node of the tree: the references covering all its rows, in order, and the columns they cover. Most nodes hold
    // one reference (a formula's cell or row), so the list starts with room for one.
    private sealed class Node
    {
        private Dependency[] _items = [];

        // The touching in which every formula here was taken.
        public int Exhausted;

        private ColumnSet _columns;
        private bool _columnsStale;

        public int Count { get; private set; }

        public ReadOnlySpan<Dependency> Items => _items.AsSpan(0, Count);

        public bool CoversColumn(int column)
        {
            if (_columnsStale)
            {
                _columns = default;
                foreach (ref readonly var item in Items)
                {
                    _columns.Add(item.FirstColumn, item.LastColumn);
                }

                _columnsStale = false;
            }

            return _columns.Contains(column);
        }

        public void Add(in Dependency item, bool append)
        {
            Exhausted = 0;
            _columns.Add(item.FirstColumn, item.LastColumn);
            if (Count == _items.Length)
            {
                Array.Resize(ref _items, Math.Max(1, 2 * Count));
            }

            int at = Count;
            if (!append)
            {
                at = Find(item.Order);
                at = at < 0 ? ~at : at;
            }
            _items.AsSpan(at, Count - at).CopyTo(_items.AsSpan(at + 1));
            _items[at] = item;
            Count++;
        }

        public void Remove(in Dependency item)
        {
            int at = Find(item.Order);
            if (at >= 0)
            {
                _items.AsSpan(at + 1, Count - at - 1).CopyTo(_items.AsSpan(at));
                Count--;
                _columnsStale = true;
            }
        }

        // The item with the order given, or the complement of where it would go.
        private int Find(long order)
        {
            int low = 0, high = Count - 1;
            while (low <= high)
            {
                int middle = (low + high) >>> 1;
                long found = _items[middle].Order;
                if (found == order)
                {
                    return middle;
                }

                (low, high) = found < order ? (middle + 1, high) : (low, middle - 1);
            }

            return ~low;
        }
    }

    // A set of the sheet's columns, one bit each.
    [InlineArray(ExcelCellGrid.MaxColumns / 64)]
    private struct ColumnSet
    {
        private ulong _word;

        public readonly bool Contains(int column) => (this[column >> 6] & (1UL << column)) != 0;

        // Adds the columns from first to last that are on the sheet.
        public void Add(int first, int last)
        {
            first = Math.Max(first, 0);
            last = Math.Min(last, ExcelCellGrid.MaxColumns - 1);
            for (int word = first >> 6; word <= last >> 6 && first <= last; word++)
            {
                int low = word == first >> 6 ? first & 63 : 0, high = word == last >> 6 ? last & 63 : 63;
                this[word] |= (ulong.MaxValue >> (63 - high)) & (ulong.MaxValue << low);
            }
        }
    }

    private sealed class OrderComparer : IComparer<Dependency>
    {
        public static readonly OrderComparer Instance = new();

        public int Compare(Dependency x, Dependency y) => x.Order.CompareTo(y.Order);
    }

    // Collects one formula's references, numbering them in visit order: the formula's own first (pass 0), then its
    // array formula's or table's (pass 1).
    private struct Collector : IReferenceVisitor
    {
        public List<Dependency> Items;
        public int Key;
        public int Pass;

        public readonly void Visit(int formulaRow, int formulaColumn, int firstRow, int firstColumn, int lastRow, int lastColumn, bool area)
            => Items.Add(new Dependency(((long)Pass << 40) | ((long)Key << 16) | (uint)Items.Count, Key, formulaColumn, firstRow, firstColumn, lastRow, lastColumn));

        public readonly void VisitName(int formulaRow, int formulaColumn, int index)
        {
        }
    }
}
