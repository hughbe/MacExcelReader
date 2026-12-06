namespace MacExcelReader.Internal;

/// <summary>
/// How Excel 1.00 compares defined names (spec §11): letter by letter, ignoring case and accents, with Æ and æ as AE,
/// Œ and œ as OE, and Ø and ø as O. Names with the same key are the same name, and Excel keeps its names in the order
/// of their keys. Other characters (digits, '.', '_') compare by their codes.
/// </summary>
internal static class NameKey
{
    /// <summary>Gets the key Excel orders and matches a name by.</summary>
    public static string Of(ReadOnlySpan<char> name)
    {
        Span<char> buffer = name.Length <= 128 ? stackalloc char[name.Length * 2] : new char[name.Length * 2];
        return new string(buffer[..Fold(name, buffer)]);
    }

    /// <summary>Writes a name's key to <paramref name="key"/>, twice the name's length, and gives its length.</summary>
    public static int Fold(ReadOnlySpan<char> name, Span<char> key)
    {
        int length = 0;
        foreach (char c in name)
        {
            switch (c)
            {
                case 'Æ' or 'æ':
                    key[length++] = 'A';
                    key[length++] = 'E';
                    break;
                case 'Œ' or 'œ':
                    key[length++] = 'O';
                    key[length++] = 'E';
                    break;
                case 'Ø' or 'ø':
                    key[length++] = 'O';
                    break;
                default:
                    key[length++] = char.ToUpperInvariant(BaseLetter(c));
                    break;
            }
        }

        return length;
    }

    /// <summary>Compares two names' keys, ordinally.</summary>
    public static int Compare(ReadOnlySpan<char> a, ReadOnlySpan<char> b)
    {
        Span<char> left = a.Length <= 128 ? stackalloc char[a.Length * 2] : new char[a.Length * 2];
        Span<char> right = b.Length <= 128 ? stackalloc char[b.Length * 2] : new char[b.Length * 2];
        return left[..Fold(a, left)].SequenceCompareTo(right[..Fold(b, right)]);
    }

    /// <summary>Gets whether two names are the same name to Excel.</summary>
    public static bool Equal(ReadOnlySpan<char> a, ReadOnlySpan<char> b)
    {
        if (a.Equals(b, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        // Plain ASCII keys are the names in capitals, which the comparison above has matched.
        return !(System.Text.Ascii.IsValid(a) && System.Text.Ascii.IsValid(b)) && Compare(a, b) == 0;
    }

    /// <summary>
    /// Whether a character past ASCII can be in a name (spec §11, tests/Data/name-characters-1.00.txt): a Mac OS Roman
    /// letter below <c>0xD9</c> that is an accented ASCII letter, or Æ, Œ or Ø in either case. ß, the symbols, Ÿ and the
    /// capitals from <c>0xE5</c> cannot.
    /// </summary>
    public static bool IsAccentedLetter(char c)
    {
        Span<byte> code = stackalloc byte[1];
        if (c < 0x80 || MacRoman.GetBytes([c], code) != 1 || code[0] >= FirstRefusedLetter)
        {
            return false;
        }

        return c is 'Æ' or 'æ' or 'Œ' or 'œ' or 'Ø' or 'ø' || BaseLetter(c) != c;
    }

    // Ÿ, the first Mac OS Roman letter past the ones names can hold.
    private const byte FirstRefusedLetter = 0xD9;

    // A letter with its accent removed; anything else as it is. Mac OS Roman's letters are worked out once.
    private static char BaseLetter(char c)
    {
        if (c < 0x80)
        {
            return c;
        }

        return c < s_latin.Length ? s_latin[c] : Decompose(c);
    }

    private static readonly char[] s_latin = MakeLatin();

    private static char[] MakeLatin()
    {
        var table = new char[0x250];
        for (int c = 0; c < table.Length; c++)
        {
            table[c] = c < 0x80 ? (char)c : Decompose((char)c);
        }

        return table;
    }

    private static char Decompose(char c)
    {
        var decomposed = c.ToString().Normalize(System.Text.NormalizationForm.FormD);
        return decomposed.Length > 0 && decomposed[0] < 0x80 && char.IsLetter(decomposed[0]) ? decomposed[0] : c;
    }
}
