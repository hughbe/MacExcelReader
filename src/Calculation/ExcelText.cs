using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>How Excel's formulas compare text: without regard to case (docs/Calculation.md).</summary>
internal static class ExcelText
{
    public static int Compare(string left, string right)
    {
        if (System.Text.Ascii.IsValid(left) && System.Text.Ascii.IsValid(right))
        {
            int length = Math.Min(left.Length, right.Length);
            for (int i = 0; i < length; i++)
            {
                int difference = char.ToUpperInvariant(left[i]) - char.ToUpperInvariant(right[i]);
                if (difference != 0)
                {
                    return difference;
                }
            }

            return left.Length - right.Length;
        }

        // Accented letters compare as their letters, as names do (spec §11).
        return string.CompareOrdinal(NameKey.Of(left), NameKey.Of(right));
    }

    public static bool Equal(string left, string right) => Compare(left, right) == 0;

    // Where one text starts within another, without regard to case or accents (SEARCH finds "é" in "cafe", `Text
    // Accents`): both are folded as names are, Æ and Œ to two letters, and the match mapped back to its character.
    public static int IndexOf(string text, string value, int start)
    {
        if (System.Text.Ascii.IsValid(text) && System.Text.Ascii.IsValid(value))
        {
            return text.IndexOf(value, start, StringComparison.OrdinalIgnoreCase);
        }

        var folded = new System.Text.StringBuilder(text.Length + 4);
        var origins = new List<int>(text.Length + 4);
        int foldedStart = -1;
        for (int i = 0; i < text.Length; i++)
        {
            if (i == start)
            {
                foldedStart = folded.Length;
            }

            string key = NameKey.Of(text.AsSpan(i, 1));
            folded.Append(key);
            for (int k = 0; k < key.Length; k++)
            {
                origins.Add(i);
            }
        }

        if (foldedStart < 0)
        {
            foldedStart = folded.Length;
        }

        int found = folded.ToString().IndexOf(NameKey.Of(value), foldedStart, StringComparison.Ordinal);
        return found < 0 ? -1 : found < origins.Count ? origins[found] : text.Length;
    }
}
