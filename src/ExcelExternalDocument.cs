using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// An entry of the external-document table (spec §8): a document this sheet refers to.
/// </summary>
public sealed class ExcelExternalDocument
{
    /// <summary>
    /// Creates an entry.
    /// </summary>
    public ExcelExternalDocument(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        Name = name;
        Reserved = new byte[6];
    }

    /// <summary>
    /// Gets or sets the document name. An empty name means "this document".
    /// </summary>
    public string Name
    {
        get => _name;
        set => _name = PascalText.Check(value, nameof(value));
    }

    private string _name = string.Empty;

    /// <summary>
    /// Gets the six bytes that precede the name: the start of Excel's in-memory entry, which Excel never uses and keeps
    /// at 0 (spec §8). They are kept so a file round-trips byte for byte.
    /// </summary>
    public ReadOnlyMemory<byte> Reserved { get; internal set; }

    /// <summary>
    /// Gets the names this sheet uses from the document (spec §10). A name token inside an external
    /// reference to this document holds the 1-based index of its entry here. Excel finds a name by the list's order, so
    /// saving puts a list that has changed in name order and renumbers the tokens that use it.
    /// </summary>
    public List<string> Names { get; } = [];

    // The names as read from the file, which a list still holding them is saved with, in whatever order they are.
    private string[]? _namesAsRead;

    internal void MarkNamesRead() => _namesAsRead = Names.Count > 1 ? [.. Names] : null;

    // Puts the names in name order unless they are the ones read from the file. Gives [old 1-based index] = new index, or
    // null if none moved.
    internal ushort[]? SortNames()
    {
        if (Names.Count < 2 || _namesAsRead is not null && Names.SequenceEqual(_namesAsRead))
        {
            return null;
        }

        var keys = Names.ConvertAll(name => NameKey.Of(name));
        var order = Enumerable.Range(0, Names.Count).ToArray();
        Array.Sort(order, (a, b) => string.CompareOrdinal(keys[a], keys[b]) is not 0 and var compared ? compared : a.CompareTo(b));
        bool moved = false;
        var map = new ushort[Names.Count + 1];
        var sorted = new string[Names.Count];
        for (int i = 0; i < order.Length; i++)
        {
            moved |= order[i] != i;
            sorted[i] = Names[order[i]];
            map[order[i] + 1] = (ushort)(i + 1);
        }

        if (!moved)
        {
            return null;
        }

        Names.Clear();
        Names.AddRange(sorted);
        return map;
    }

    /// <inheritdoc/>
    public override string ToString() => Name;
}
