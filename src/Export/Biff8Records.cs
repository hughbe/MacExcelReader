using System.Buffers.Binary;

namespace MacExcelReader.Export;

// Little-endian fields of BIFF records ([MS-XLS] 2.1.4).
internal static class Biff8Bytes
{
    // A string with a word of length: the length, a flags byte, then the characters.
    public static void LongString(List<byte> output, string text)
    {
        output.AddRange(Le16((ushort)text.Length));
        Biff8FormulaWriter.ShortString(output, text);
    }

    public static byte[] Le16(ushort value) => [(byte)value, (byte)(value >> 8)];

    public static byte[] Le16(int value) => Le16((ushort)value);

    public static byte[] Le32(uint value) => [(byte)value, (byte)(value >> 8), (byte)(value >> 16), (byte)(value >> 24)];

    public static byte[] Le32(int value) => Le32((uint)value);

    public static byte[] Le64(double value)
    {
        var bytes = new byte[8];
        BinaryPrimitives.WriteDoubleLittleEndian(bytes, value);
        return bytes;
    }
}

// The stream being built: records of a 2-byte number, a 2-byte length and the data, longer data continued in
// CONTINUE records ([MS-XLS] 2.1.4).
internal sealed class Biff8RecordBuffer
{
    // The longest record's data, and the record that continues it.
    public const int MaxRecord = 8224;
    private const ushort Continue = 0x003C;

    private byte[] _buffer = new byte[4096];

    public int Length { get; private set; }

    public void Record(ushort number, ReadOnlySpan<byte> data)
    {
        int at = 0;
        do
        {
            int length = Math.Min(MaxRecord, data.Length - at);
            Ensure(4 + length);
            BinaryPrimitives.WriteUInt16LittleEndian(_buffer.AsSpan(Length), at == 0 ? number : Continue);
            BinaryPrimitives.WriteUInt16LittleEndian(_buffer.AsSpan(Length + 2), (ushort)length);
            data.Slice(at, length).CopyTo(_buffer.AsSpan(Length + 4));
            Length += 4 + length;
            at += length;
        }
        while (at < data.Length);
    }

    public Span<byte> Span(int start, int length) => _buffer.AsSpan(start, length);

    public void CopyTo(Span<byte> destination) => _buffer.AsSpan(0, Length).CopyTo(destination);

    private void Ensure(int more)
    {
        if (Length + more > _buffer.Length)
        {
            Array.Resize(ref _buffer, Math.Max(_buffer.Length * 2, Length + more));
        }
    }
}
