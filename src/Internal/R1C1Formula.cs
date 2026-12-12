using System.Globalization;

namespace MacExcelReader.Internal;

/// <summary>
/// Formula text in R1C1 style, as Excel 1.00's FORMULA and DEFINE.NAME read it whatever the reference style
/// (docs/Calculation.md): <c>R2C3</c> is absolute, <c>R[-1]C</c> relative to the cell the formula goes in, and a part
/// left out is the cell's own. Converted to A1 text for the formula parser; A1-style references in it are refused, as
/// Excel refuses them.
/// </summary>
internal static class R1C1Formula
{
    private const int MaxRow = 16383, MaxColumn = 255;

    /// <summary>
    /// Compiles R1C1 formula text for a cell of a document, or returns null when Excel would refuse it.
    /// </summary>
    /// <param name="text">The formula text, with or without its '='.</param>
    /// <param name="cell">The cell the formula is entered in, which its relative references count from.</param>
    /// <param name="document">The document the formula is entered on.</param>
    /// <param name="addExternalDocuments">
    /// Whether another document the text names is added to the document's external-document list, as entering a
    /// formula adds it; nothing is added when the text is refused.
    /// </param>
    public static ExcelFormula? TryParse(string text, ExcelCellAddress cell, ExcelDocument document, bool addExternalDocuments = false)
    {
        if (!TryToA1(text, cell, out string a1, out int references))
        {
            return null;
        }

        int[]? names = addExternalDocuments ? ExcelFormulaParser.ExternalNameCounts(document) : null;
        ExcelFormula formula;
        List<string>? newNames;
        try
        {
            formula = ExcelFormulaParser.Parse(a1, document, ExcelVersion.Excel100, addExternalDocuments, out newNames);
        }
        catch (ExcelFormulaSyntaxException)
        {
            return null;
        }

        // Every reference in the formula must have come from R1C1 text: one written A1 style is a syntax error there.
        int found = 0;
        foreach (var token in FormulaTokens.Enumerate(formula.Expression))
        {
            if (token.Code is 0x24 or 0x25)
            {
                found++;
            }
        }

        if (found != references)
        {
            if (names is not null)
            {
                ExcelFormulaParser.RestoreExternalNames(document, names);
            }

            return null;
        }

        if (newNames is not null)
        {
            ExcelFormulaParser.AddNewNames(document, newNames);
        }

        return formula;
    }

    /// <summary>
    /// Rewrites R1C1 references (cells, areas, whole rows and columns) as A1 references, outside quoted text.
    /// </summary>
    public static bool TryToA1(string text, ExcelCellAddress cell, out string a1, out int references, bool bareLines = false)
    {
        var output = new TextBuffer(stackalloc char[256]);
        try
        {
            references = 0;
            a1 = string.Empty;
            int i = 0;
            while (i < text.Length)
            {
                char c = text[i];
                if (c == '"')
                {
                    int end = i + 1;
                    while (end < text.Length && !(text[end] == '"' && (end + 1 >= text.Length || text[end + 1] != '"')))
                    {
                        end += text[end] == '"' ? 2 : 1;
                    }

                    output.Append(text.AsSpan(i, Math.Min(end + 1, text.Length) - i));
                    i = end + 1;
                    continue;
                }

                if (c is 'R' or 'r' or 'C' or 'c' && (i == 0 || !IsNameCharacter(text[i - 1]))
                    && TryReference(text, ref i, cell, ref output, out bool onSheet, bareLines))
                {
                    if (!onSheet)
                    {
                        return false;
                    }

                    references++;
                    continue;
                }

                output.Append(c);
                i++;
            }

            a1 = output.ToString();
            return true;
        }
        finally
        {
            output.Dispose();
        }
    }

    // One reference at i: a cell or rows or columns, then optionally ':' and another of the same kind, written A1
    // style unless it is out of the sheet.
    private static bool TryReference(string text, ref int i, ExcelCellAddress cell, ref TextBuffer output, out bool onSheet, bool bareLines)
    {
        onSheet = false;
        int at = i;
        if (!TryPart(text, ref at, cell, bareLines, out var first))
        {
            return false;
        }

        var last = first;
        int end = at;
        bool area = false;
        if (at < text.Length && text[at] == ':')
        {
            int next = at + 1;
            if (TryPart(text, ref next, cell, bareLines, out var second) && second.Kind == first.Kind)
            {
                last = second;
                end = next;
                area = true;
            }
        }

        i = end;
        if (!first.Valid || !last.Valid)
        {
            return true;
        }

        onSheet = true;
        first.Append(ref output);
        if (area || first.Kind != PartKind.Cell)
        {
            output.Append(':');
            last.Append(ref output);
        }

        return true;
    }

    private enum PartKind
    {
        Cell,
        Row,
        Column,
    }

    private readonly record struct Part(PartKind Kind, int Row, bool RowAbsolute, int Column, bool ColumnAbsolute)
    {
        public bool Valid => Row is >= 0 and <= MaxRow && Column is >= 0 and <= MaxColumn;

        // The part A1 style: a cell's column and row, a row's number or a column's letters.
        public void Append(ref TextBuffer output)
        {
            if (Kind != PartKind.Row)
            {
                if (ColumnAbsolute)
                {
                    output.Append('$');
                }

                if (Column >= 26)
                {
                    output.Append((char)('A' + (Column / 26) - 1));
                }

                output.Append((char)('A' + (Column % 26)));
            }

            if (Kind != PartKind.Column)
            {
                if (RowAbsolute)
                {
                    output.Append('$');
                }

                output.AppendFormatted(Row + 1, default);
            }
        }
    }

    // R and C, each with a row or column number (absolute), [offset] (relative) or nothing (the cell's own), not
    // followed by a name character. R alone with a number or offset is whole rows, C alone whole columns; with bare lines,
    // R or C with nothing is the cell's own row or column, as TEXTREF reads it (`Macro Fuzz`: TEXTREF("C") in 1.5).
    private static bool TryPart(string text, ref int i, ExcelCellAddress cell, bool bareLines, out Part part)
    {
        part = default;
        int at = i;
        bool hasRow = Axis(text, ref at, 'R', cell.Row, out int row, out bool rowAbsolute, out bool rowGiven);
        bool hasColumn = Axis(text, ref at, 'C', cell.Column, out int column, out bool columnAbsolute, out bool columnGiven);
        if ((!hasRow && !hasColumn) || (at < text.Length && (IsNameCharacter(text[at]) || text[at] == '(')))
        {
            return false;
        }

        if (hasRow && hasColumn)
        {
            part = new Part(PartKind.Cell, row, rowAbsolute, column, columnAbsolute);
        }
        else if (hasRow && (rowGiven || bareLines))
        {
            part = new Part(PartKind.Row, row, rowAbsolute, 0, false);
        }
        else if (hasColumn && (columnGiven || bareLines))
        {
            part = new Part(PartKind.Column, 0, false, column, columnAbsolute);
        }
        else
        {
            return false;
        }

        i = at;
        return true;
    }

    private static bool Axis(string text, ref int i, char letter, int from, out int value, out bool absolute, out bool given)
    {
        value = from;
        absolute = false;
        given = false;
        if (i >= text.Length || char.ToUpperInvariant(text[i]) != letter)
        {
            return false;
        }

        int at = i + 1;
        if (at < text.Length && text[at] == '[')
        {
            int close = text.IndexOf(']', at);
            if (close < 0 || !int.TryParse(text.AsSpan(at + 1, close - at - 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int offset))
            {
                return false;
            }

            value = from + offset;
            given = true;
            i = close + 1;
            return true;
        }

        int start = at;
        while (at < text.Length && char.IsAsciiDigit(text[at]))
        {
            at++;
        }

        if (at > start)
        {
            value = int.Parse(text.AsSpan(start, at - start), CultureInfo.InvariantCulture) - 1;
            absolute = true;
            given = true;
        }

        i = at;
        return true;
    }

    private static bool IsNameCharacter(char c) => char.IsAsciiLetterOrDigit(c) || c is '_' or '.' or '\\';
}
