namespace MacExcelReader.Internal;

/// <summary>
/// The new 1-based indices of names that were reordered: the document's own (spec §11), and those used from each external
/// document (spec §10). An index outside a map stays as it is.
/// </summary>
/// <param name="own">[old index] = new index for the document's names; empty when they keep theirs.</param>
/// <param name="external">For each external document, the same for the names used from it, or null when they keep theirs.</param>
internal readonly ref struct NameMap(ReadOnlySpan<ushort> own, ReadOnlySpan<ushort[]?> external = default)
{
    private readonly ReadOnlySpan<ushort> _own = own;
    private readonly ReadOnlySpan<ushort[]?> _external = external;

    /// <summary>Gets a name's new index.</summary>
    /// <param name="index">Its old index.</param>
    /// <param name="document">The 1-based index of the external document it is used from, or 0 for the document's own.</param>
    public ushort Get(ushort index, int document)
    {
        var map = document == 0 ? _own : document <= _external.Length ? _external[document - 1] : default;
        return index >= 1 && index < map.Length ? map[index] : index;
    }
}
