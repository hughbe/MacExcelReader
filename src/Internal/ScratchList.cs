namespace MacExcelReader.Internal;

/// <summary>
/// A list lent for a call and given back after, kept from call to call on each thread. A call made while another holds
/// the list (a function reading a cell whose formula calls a function) gets a list of its own.
/// </summary>
internal static class ScratchList<T>
{
    // A list grown past this is let go rather than kept.
    private const int MaxKeptCapacity = 4096;

    [ThreadStatic]
    private static List<T>? t_free;

    /// <summary>Lends an empty list, given back when the lease is disposed.</summary>
    public static Lease Rent(out List<T> list)
    {
        list = t_free ?? [];
        t_free = null;
        list.Clear();
        return new Lease(list);
    }

    public readonly ref struct Lease(List<T> list)
    {
        public void Dispose()
        {
            if (list.Capacity <= MaxKeptCapacity)
            {
                list.Clear();
                t_free = list;
            }
        }
    }
}
