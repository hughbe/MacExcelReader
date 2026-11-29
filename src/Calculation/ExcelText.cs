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

    // Where one text starts within another, without regard to case (SEARCH, MATCH).
    public static int IndexOf(string text, string value, int start)
        => text.IndexOf(value, start, StringComparison.OrdinalIgnoreCase);
}
