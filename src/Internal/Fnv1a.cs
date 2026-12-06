namespace MacExcelReader.Internal;

/// <summary>A 64-bit FNV-1a hash, built up from bytes and words: stable from run to run, unlike <see cref="HashCode"/>.</summary>
internal struct Fnv1a()
{
    private const ulong Prime = 1099511628211;

    public ulong Value { get; private set; } = 14695981039346656037;

    public void Add(byte value) => Value = (Value ^ value) * Prime;

    public void Add(ReadOnlySpan<byte> bytes)
    {
        ulong hash = Value;
        foreach (byte b in bytes)
        {
            hash = (hash ^ b) * Prime;
        }

        Value = hash;
    }

    public void Add(ulong value)
    {
        Span<byte> bytes = stackalloc byte[sizeof(ulong)];
        System.Buffers.Binary.BinaryPrimitives.WriteUInt64LittleEndian(bytes, value);
        Add(bytes);
    }
}
