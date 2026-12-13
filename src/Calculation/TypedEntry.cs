namespace MacExcelReader;

// How Excel reads text typed into a cell, which FORMULA, INPUT and the importers share (11.13 in 1.00).
internal static class TypedEntry
{
    // Text typed into a cell or a dialog: TRUE or FALSE, an error value (`Sort`: FORMULA("#N/A")), a number, a date or
    // a time with the built-in format of the form it was typed in (`Typed Formats`), or else the text.
    // The words are the language's: the French 1.01 enters VRAI and #VALEUR! and keeps TRUE as text (`French Entry`).
    public static ExcelValue Value(string text, ExcelVersion version, ExcelLanguage language, int year, out int format)
        => TryConstant(text, version, language, year, out var value, out format) ? value : text;

    // The same for text still in a buffer: the text is only made into a string when it stays text.
    public static ExcelValue Value(ReadOnlySpan<char> text, ExcelVersion version, ExcelLanguage language, int year, out int format)
        => TryConstant(text, version, language, year, out var value, out format) ? value : text.ToString();

    private static bool TryConstant(ReadOnlySpan<char> text, ExcelVersion version, ExcelLanguage language, int year, out ExcelValue value, out int format)
    {
        format = 0;
        if (language.TryParseBoolean(text, out bool logical))
        {
            value = logical;
            return true;
        }

        if (language.TryParseError(text, out var error))
        {
            value = ExcelValue.FromError(error);
            return true;
        }

        if (ExcelNumberText.TryParse(text, version, language.International, year, out double number, out format))
        {
            value = number;
            return true;
        }

        value = default;
        return false;
    }
}
