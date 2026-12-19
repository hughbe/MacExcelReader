namespace MacExcelReader;

/// <summary>
/// Converts the Mac OS Roman text of Excel documents with <see cref="ExcelDocument.TextVariant"/>.
/// </summary>
internal static class MacText
{
    private const MacRomanVariant Variant = ExcelDocument.TextVariant;

    // Short texts decoded before, by a hash of their bytes: formulas use the same few constants over and over. Entries
    // are replaced whole, so threads racing on one at worst decode a text again.
    private const int MaxCachedLength = 32;
    private static readonly string?[] s_recent = new string?[1024];

    /// <summary>Decodes Mac OS Roman bytes.</summary>
    public static string GetString(ReadOnlySpan<byte> bytes) => MacRoman.GetString(bytes, Variant);

    /// <summary>Decodes Mac OS Roman bytes into <paramref name="chars"/>, one character for each byte.</summary>
    public static int GetChars(ReadOnlySpan<byte> bytes, Span<char> chars) => MacRoman.GetChars(bytes, chars, Variant);

    /// <summary>Decodes one Mac OS Roman byte.</summary>
    public static char GetChar(byte value) => MacRoman.GetChar(value, Variant);

    /// <summary>Encodes a string as Mac OS Roman. Characters with no Mac OS Roman equivalent become '?'.</summary>
    public static byte[] GetBytes(string value) => MacRoman.GetBytes(value, Variant);

    /// <summary>Encodes characters as Mac OS Roman into <paramref name="bytes"/>, one byte for each character.</summary>
    public static int GetBytes(ReadOnlySpan<char> chars, Span<byte> bytes) => MacRoman.GetBytes(chars, bytes, Variant);

    /// <summary>Encodes one character as Mac OS Roman, or '?' when it has no equivalent.</summary>
    public static byte GetByte(char c) => MacRoman.TryGetByte(c, out byte b, Variant) ? b : MacRoman.ReplacementByte;

    /// <summary>
    /// Decodes Mac OS Roman bytes, sharing the string for short plain-ASCII text decoded recently, so decoding the same
    /// constant again allocates nothing.
    /// </summary>
    public static string GetSharedString(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length > MaxCachedLength || !System.Text.Ascii.IsValid(bytes))
        {
            return GetString(bytes);
        }

        var hash = new HashCode();
        hash.AddBytes(bytes);
        ref var slot = ref s_recent[hash.ToHashCode() & (s_recent.Length - 1)];
        if (slot is { } recent && System.Text.Ascii.Equals(bytes, recent))
        {
            return recent;
        }

        return slot = GetString(bytes);
    }
}
