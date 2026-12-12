using System.Buffers.Binary;
using System.Text;

/// <summary>
/// Reads a resource out of a Macintosh resource fork and writes one back (Inside Macintosh I, The Resource Manager): the
/// fork's header gives the offsets of its data and its map; the map's type list gives each type's reference list, and
/// each reference its resource's ID and the offset of its data, a length and the bytes, from the start of the data.
/// </summary>
static class ResourceFork
{
    /// <summary>Gets the data of resource <paramref name="type"/> <paramref name="id"/>, or null if the fork has none.</summary>
    public static byte[]? Get(byte[] fork, string type, short id)
    {
        if (Find(fork, type, id) is not { } reference)
        {
            return null;
        }

        int offset = DataOffset(fork) + Offset(fork, reference);
        return fork.AsSpan(offset + 4, (int)BinaryPrimitives.ReadUInt32BigEndian(fork.AsSpan(offset))).ToArray();
    }

    /// <summary>
    /// Returns the fork with resource <paramref name="type"/> <paramref name="id"/>'s data replaced: the data after it
    /// moves by the change in length, and the references to that data with it.
    /// </summary>
    public static byte[] Replace(byte[] fork, string type, short id, byte[] data)
    {
        int reference = Find(fork, type, id) ?? throw new InvalidOperationException($"No resource {type} {id}.");
        int dataOffset = DataOffset(fork), mapOffset = (int)BinaryPrimitives.ReadUInt32BigEndian(fork.AsSpan(4));
        int dataLength = (int)BinaryPrimitives.ReadUInt32BigEndian(fork.AsSpan(8)), mapLength = (int)BinaryPrimitives.ReadUInt32BigEndian(fork.AsSpan(12));
        int at = Offset(fork, reference);
        int oldLength = 4 + (int)BinaryPrimitives.ReadUInt32BigEndian(fork.AsSpan(dataOffset + at));
        int change = 4 + data.Length - oldLength;
        if (mapOffset < dataOffset + dataLength)
        {
            throw new InvalidOperationException("The fork's map comes before the end of its data.");
        }

        // The data before the resource, the new resource, the data after it, then the map, wherever it was.
        var result = new List<byte>(fork.Length + change);
        result.AddRange(fork.AsSpan(0, dataOffset + at));
        var length = new byte[4];
        BinaryPrimitives.WriteUInt32BigEndian(length, (uint)data.Length);
        result.AddRange(length);
        result.AddRange(data);
        result.AddRange(fork.AsSpan(dataOffset + at + oldLength, dataLength - at - oldLength));
        int newMapOffset = mapOffset > dataOffset ? mapOffset + change : mapOffset;
        result.AddRange(fork.AsSpan(dataOffset + dataLength, mapOffset - dataOffset - dataLength));
        result.AddRange(fork.AsSpan(mapOffset, mapLength));
        result.AddRange(fork.AsSpan(mapOffset + mapLength));
        byte[] bytes = [.. result];

        // The header and the map's copy of it; then every reference to data after the resource.
        foreach (int header in (int[])[0, newMapOffset])
        {
            BinaryPrimitives.WriteUInt32BigEndian(bytes.AsSpan(header + 4), (uint)newMapOffset);
            BinaryPrimitives.WriteUInt32BigEndian(bytes.AsSpan(header + 8), (uint)(dataLength + change));
        }

        foreach (int other in References(bytes, newMapOffset))
        {
            int offset = Offset(bytes, other);
            if (offset > at)
            {
                var attributes = bytes.AsSpan(other + 4, 4);
                uint packed = BinaryPrimitives.ReadUInt32BigEndian(attributes);
                BinaryPrimitives.WriteUInt32BigEndian(attributes, (packed & 0xFF000000) | (uint)(offset + change));
            }
        }

        return bytes;
    }

    private static int DataOffset(byte[] fork) => (int)BinaryPrimitives.ReadUInt32BigEndian(fork);

    // A reference's data offset, from the start of the data: the low 3 bytes of its attributes and offset.
    private static int Offset(byte[] fork, int reference) => (int)(BinaryPrimitives.ReadUInt32BigEndian(fork.AsSpan(reference + 4)) & 0xFFFFFF);

    // The position in the fork of the reference to resource type, id.
    private static int? Find(byte[] fork, string type, short id)
    {
        if (fork.Length < 16)
        {
            return null;
        }

        int mapOffset = (int)BinaryPrimitives.ReadUInt32BigEndian(fork.AsSpan(4));
        foreach (var (itemType, reference) in TypedReferences(fork, mapOffset))
        {
            if (itemType == type && BinaryPrimitives.ReadInt16BigEndian(fork.AsSpan(reference)) == id)
            {
                return reference;
            }
        }

        return null;
    }

    private static IEnumerable<int> References(byte[] fork, int mapOffset) => TypedReferences(fork, mapOffset).Select(r => r.Reference);

    // Every reference in the map, with its type, as positions in the fork.
    private static IEnumerable<(string Type, int Reference)> TypedReferences(byte[] fork, int mapOffset)
    {
        int typeList = mapOffset + BinaryPrimitives.ReadUInt16BigEndian(fork.AsSpan(mapOffset + 24));
        int types = BinaryPrimitives.ReadUInt16BigEndian(fork.AsSpan(typeList)) + 1;
        for (int i = 0; i < types; i++)
        {
            int item = typeList + 2 + 8 * i;
            string type = Encoding.Latin1.GetString(fork, item, 4);
            int count = BinaryPrimitives.ReadUInt16BigEndian(fork.AsSpan(item + 4)) + 1;
            int references = typeList + BinaryPrimitives.ReadUInt16BigEndian(fork.AsSpan(item + 6));
            for (int j = 0; j < count; j++)
            {
                yield return (type, references + 12 * j);
            }
        }
    }
}
