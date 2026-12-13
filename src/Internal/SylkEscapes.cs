namespace MacExcelReader.Internal;

// The ESC N escapes of SYLK text, which Excel's writer and reader share (PCOD 0 at 0x2CA5 and 0x2CB6 in 1.00;
// docs/Sylk.md): a letter alone for a character from the first table, or an accent and the letter it sits on.
internal static class SylkEscapes
{
    private static ReadOnlySpan<byte> PlainLetters =>
        [(byte)'`', 0xBD, (byte)'a', 0xAE, (byte)'c', 0xBB, (byte)'i', 0xAF, (byte)'j', 0xCE, (byte)'k', 0xBC, (byte)'q', 0xBE, (byte)'x', 0xA0, (byte)'y', 0xBF, (byte)'z', 0xCF, (byte)'{', 0xA7];

    // Excel's ESC N forms: a letter alone for a character from its first table, or an accent (A grave, B acute,
    // C circumflex, D tilde, H umlaut, J ring, K cedilla) and the letter it sits on.
    public static bool TryGetLetters(byte character, out byte accent, out byte letter)
    {
        var plain = PlainLetters;
        for (int i = 0; i < plain.Length; i += 2)
        {
            if (plain[i + 1] == character)
            {
                accent = 0;
                letter = plain[i];
                return true;
            }
        }

        foreach (var (code, pairs) in s_accents)
        {
            for (int i = 0; i < pairs.Length; i += 2)
            {
                if (pairs[i + 1] == character)
                {
                    accent = code;
                    letter = pairs[i];
                    return true;
                }
            }
        }

        accent = letter = 0;
        return false;
    }

    // Excel 1.00's accent table (PCOD 0 offset 0x2CA5): for each accent letter, pairs of the base letter and the Mac
    // OS Roman character.
    private static readonly (byte Code, byte[] Pairs)[] s_accents =
    [
        ((byte)'A', [(byte)'A', 0xCB, (byte)'a', 0x88, (byte)'e', 0x8F, (byte)'i', 0x93, (byte)'o', 0x98, (byte)'u', 0x9D]),
        ((byte)'B', [(byte)' ', 0xAB, (byte)'E', 0x83, (byte)'a', 0x87, (byte)'e', 0x8E, (byte)'i', 0x92, (byte)'o', 0x97, (byte)'u', 0x9C]),
        ((byte)'C', [(byte)'a', 0x89, (byte)'e', 0x90, (byte)'i', 0x94, (byte)'o', 0x99, (byte)'u', 0x9E]),
        ((byte)'D', [(byte)'A', 0xCC, (byte)'N', 0x84, (byte)'O', 0xCD, (byte)'a', 0x8B, (byte)'n', 0x96, (byte)'o', 0x9B]),
        ((byte)'H', [(byte)' ', 0xAC, (byte)'A', 0x80, (byte)'O', 0x85, (byte)'U', 0x86, (byte)'a', 0x8A, (byte)'e', 0x91, (byte)'i', 0x95, (byte)'o', 0x9A, (byte)'u', 0x9F, (byte)'y', 0xD8]),
        ((byte)'J', [(byte)' ', 0xA1, (byte)'A', 0x81, (byte)'a', 0x8C]),
        ((byte)'K', [(byte)'C', 0x82, (byte)'c', 0x8D]),
    ];

    // The character an ESC N escape stands for: an accent letter (A grave … K cedilla) and its base, or 0 and a
    // letter of the plain table. False when Excel has no such escape.
    public static bool TryGetCharacter(byte accent, byte letter, out byte character)
    {
        if (accent == 0)
        {
            var plain = PlainLetters;
            for (int i = 0; i < plain.Length; i += 2)
            {
                if (plain[i] == letter)
                {
                    character = plain[i + 1];
                    return true;
                }
            }
        }
        else
        {
            foreach (var (code, pairs) in s_accents)
            {
                if (code != accent)
                {
                    continue;
                }

                for (int i = 0; i < pairs.Length; i += 2)
                {
                    if (pairs[i] == letter)
                    {
                        character = pairs[i + 1];
                        return true;
                    }
                }
            }
        }

        character = 0;
        return false;
    }

    // Whether a letter after ESC N is an accent (@ to O), which takes a base letter after it.
    public static bool IsAccent(byte letter) => letter is >= (byte)'@' and <= (byte)'O';
}
