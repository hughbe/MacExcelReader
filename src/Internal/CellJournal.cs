using System.Runtime.InteropServices;

namespace MacExcelReader.Internal;

/// <summary>
/// What a grid's cells held before their first change since the journal was last cleared, so that a recalculation can
/// tell which cells a command changed without comparing every cell: each changed cell's content before the change, as
/// a fingerprint of a constant's value or of a formula's expression and fix-ups (not its result, which a recalculation
/// changes). A cell set to what it held is not a change.
/// </summary>
internal sealed class CellJournal(object owner)
{
    // By cell, row << 8 | column, in the order the cells first changed.
    private readonly Dictionary<int, ulong> _before = [];

    /// <summary>Gets who keeps the journal: a grid has one journal, which a new owner replaces.</summary>
    public object Owner { get; } = owner;

    /// <summary>Notes a cell's content before it changes, unless it changed before since the journal was cleared.</summary>
    public void Note(int key, ExcelCell cell)
    {
        ref ulong before = ref CollectionsMarshal.GetValueRefOrAddDefault(_before, key, out bool noted);
        if (!noted)
        {
            before = cell.ContentFingerprint();
        }
    }

    /// <summary>
    /// Adds the cells whose content differs from what they held, in the order a scan of the grid finds them: first the
    /// cells holding something, row by row, then the cells emptied.
    /// </summary>
    public void AddChanged(ExcelCellGrid grid, List<ExcelCellAddress> changed)
    {
        Span<int> keys = _before.Count <= 256 ? stackalloc int[_before.Count] : new int[_before.Count];
        int filled = 0, emptied = keys.Length;
        foreach (var (key, before) in _before)
        {
            ulong now = Fingerprint(grid, key);
            if (now != before)
            {
                keys[now == ExcelCell.EmptyFingerprint ? --emptied : filled++] = key;
            }
        }

        keys[..filled].Sort();
        keys[emptied..].Sort();
        foreach (int key in keys[..filled])
        {
            changed.Add(new ExcelCellAddress(key >> 8, key & 0xFF));
        }

        foreach (int key in keys[emptied..])
        {
            changed.Add(new ExcelCellAddress(key >> 8, key & 0xFF));
        }
    }

    /// <summary>Whether any cell's content differs from what it held.</summary>
    public bool HasChanges(ExcelCellGrid grid)
    {
        foreach (var (key, before) in _before)
        {
            if (Fingerprint(grid, key) != before)
            {
                return true;
            }
        }

        return false;
    }

    public void Clear() => _before.Clear();

    private static ulong Fingerprint(ExcelCellGrid grid, int key)
        => grid.Find(key >> 8, key & 0xFF)?.ContentFingerprint() ?? ExcelCell.EmptyFingerprint;
}
