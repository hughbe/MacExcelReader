namespace MacExcelReader.Internal;

/// <summary>
/// The text of Excel's logical values.
/// </summary>
internal static class BooleanText
{
    public const string True = "TRUE";
    public const string False = "FALSE";

    public static string Of(bool value) => value ? True : False;

    /// <summary>
    /// A logical value as the release writes it in text: the French Excel 1.01 takes its names from its own STR# 257,
    /// VRAI and FAUX (spec §15; `Calc Random 1.01 S7`).
    /// </summary>
    public static string Of(bool value, ExcelVersion version)
        => version == ExcelVersion.Excel101 ? (value ? "VRAI" : "FAUX") : Of(value);

    /// <summary>Parses <c>TRUE</c> or <c>FALSE</c>, ignoring case.</summary>
    public static bool TryParse(string text, out bool value) => TryParse(text.AsSpan(), out value);

    /// <summary>Parses <c>TRUE</c> or <c>FALSE</c>, ignoring case.</summary>
    public static bool TryParse(ReadOnlySpan<char> text, out bool value)
    {
        value = text.Equals(True, StringComparison.OrdinalIgnoreCase);
        return value || text.Equals(False, StringComparison.OrdinalIgnoreCase);
    }
}
