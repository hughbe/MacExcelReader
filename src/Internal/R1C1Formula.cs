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
    /// <param name="version">The release whose compiler reads the formula: its functions and their argument counts.</param>
    /// <param name="language">The language the text is in, its R1C1 letters among its words; null for the release's own.</param>
    public static ExcelFormula? TryParse(string text, ExcelCellAddress cell, ExcelDocument document, bool addExternalDocuments = false,
        ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        language ??= ExcelLanguage.For(version);
        if (!TryToA1(text, cell, out string a1, out int references, quoteNames: true, language: language))
        {
            return null;
        }

        int[]? names = addExternalDocuments ? ExcelFormulaParser.ExternalNameCounts(document) : null;
        ExcelFormula formula;
        List<string>? newNames;
        try
        {
            formula = ExcelFormulaParser.Parse(a1, document, version, addExternalDocuments, out newNames, quotedNames: true, language);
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
    /// <param name="text">The formula's text in R1C1 style.</param>
    /// <param name="cell">The cell relative references are counted from.</param>
    /// <param name="a1">The text in A1 style.</param>
    /// <param name="references">How many references were rewritten.</param>
    /// <param name="bareLines">Whether a bare R or C, a whole row or column relative to the cell, counts as a reference.</param>
    /// <param name="quoteNames">
    /// Whether a name after '!' is written quoted, for <see cref="ExcelFormulaParser"/> to read as a name whatever it
    /// looks like (<see cref="TryParse"/>).
    /// </param>
    /// <param name="language">The language whose row and column letters the text uses; English when null.</param>
    public static bool TryToA1(string text, ExcelCellAddress cell, out string a1, out int references, bool bareLines = false, bool quoteNames = false,
        ExcelLanguage? language = null)
    {
        language ??= ExcelLanguage.English;
        char rowLetter = char.ToUpperInvariant(language.RowLetter), columnLetter = char.ToUpperInvariant(language.ColumnLetter);
        var output = new TextBuffer(stackalloc char[256]);
        try
        {
            references = 0;
            a1 = string.Empty;
            int i = 0;
            while (i < text.Length)
            {
                char c = text[i];
                if (c is '"' or '\'')
                {
                    // Quoted text, or the quoted name of a document, which can hold what reads as a reference: 'C3 notes'!R1C1.
                    int end = i + 1;
                    while (end < text.Length && !(text[end] == c && (end + 1 >= text.Length || text[end + 1] != c)))
                    {
                        end += text[end] == c ? 2 : 1;
                    }

                    output.Append(text.AsSpan(i, Math.Min(end + 1, text.Length) - i));
                    i = end + 1;
                    continue;
                }

                if ((char.ToUpperInvariant(c) == rowLetter || char.ToUpperInvariant(c) == columnLetter) && (i == 0 || !IsNameCharacter(text[i - 1]))
                    && TryReference(text, ref i, cell, ref output, out bool onSheet, out int areas, bareLines, rowLetter, columnLetter))
                {
                    if (!onSheet)
                    {
                        return false;
                    }

                    references += areas;
                    continue;
                }

                // After a sheet name (or a bare '!'), anything else is a name in that document, even text such as A1 or
                // IV16384 that reads as an A1 reference: `Other!a1` keeps its case and `Other!A16385` compiles
                // (`S Sheet Ref`, `S Bang Macro`). It is written quoted, which the parser reads as a name there.
                if (quoteNames && i > 0 && text[i - 1] == '!' && (char.IsAsciiLetter(c) || c == '_'))
                {
                    int end = i;
                    while (end < text.Length && IsNameCharacter(text[end]))
                    {
                        end++;
                    }

                    if (end == text.Length || text[end] != '(')
                    {
                        output.Append('\'');
                        output.Append(text.AsSpan(i, end - i));
                        output.Append('\'');
                        i = end;
                        continue;
                    }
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
    // style unless it is out of the sheet. Rows or columns with both ends absolute are one area (R1:R16384 is $1:$16384);
    // with either end relative each end is a row or column of its own and the colon the range operator, so
    // R[-20]:R[+16363] in row 21 is 1:1:16384:16384 (`S Row Ranges`; docs/ExcelBugs.md). Gives how many areas it wrote.
    private static bool TryReference(string text, ref int i, ExcelCellAddress cell, ref TextBuffer output, out bool onSheet, out int areas, bool bareLines,
        char rowLetter, char columnLetter)
    {
        onSheet = false;
        areas = 1;
        int at = i;
        if (!TryPart(text, ref at, cell, bareLines, rowLetter, columnLetter, out var first))
        {
            return false;
        }

        var last = first;
        int end = at;
        bool area = false;
        if (at < text.Length && text[at] == ':')
        {
            int next = at + 1;
            if (TryPart(text, ref next, cell, bareLines, rowLetter, columnLetter, out var second) && second.Kind == first.Kind)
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
        if (area && first.Kind != PartKind.Cell && !(first.IsAbsoluteLine && last.IsAbsoluteLine))
        {
            output.Append(':');
            first.Append(ref output);
            output.Append(':');
            last.Append(ref output);
            output.Append(':');
            areas = 2;
        }
        else if (area || first.Kind != PartKind.Cell)
        {
            output.Append(':');
        }

        if (area || first.Kind != PartKind.Cell)
        {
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

        // Whether whole rows or columns are given absolutely.
        public bool IsAbsoluteLine => Kind == PartKind.Row ? RowAbsolute : ColumnAbsolute;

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
    private static bool TryPart(string text, ref int i, ExcelCellAddress cell, bool bareLines, char rowLetter, char columnLetter, out Part part)
    {
        part = default;
        int at = i;
        bool hasRow = Axis(text, ref at, rowLetter, cell.Row, out int row, out bool rowAbsolute, out bool rowGiven);
        bool hasColumn = Axis(text, ref at, columnLetter, cell.Column, out int column, out bool columnAbsolute, out bool columnGiven);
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
