using System.Globalization;

namespace MacExcelReader;

/// <summary>
/// The <c>Print_Area</c> and <c>Print_Titles</c> names (spec §6, §11; docs/Calculation.md, "Print commands"): the
/// ranges they refer to, which ranges can be print titles, and the fields of the sheet state Excel works out from
/// them.
/// </summary>
internal static class PrintNames
{
    /// <summary>The names, as a new sheet's built-in names give them in English.</summary>
    public const string PrintArea = "Print_Area", PrintTitles = "Print_Titles";

    // Where a new sheet's built-in names put them, after Criteria and Database: Excel reads these slots, whatever
    // they are called in its language (51.39 in 1.00), and DELETE.NAME empties a name without removing it.
    private const int PrintAreaSlot = 2, PrintTitlesSlot = 3;

    // The most ranges print titles can have: whole rows and whole columns.
    private const int MaxTitleRanges = 2;

    /// <summary>The print area's ranges, or null when the name refers to no cells.</summary>
    public static List<ExcelRange>? PrintAreaRanges(ExcelDocument document) => Ranges(document, PrintAreaSlot);

    /// <summary>The print titles' ranges, or null when the name refers to no cells.</summary>
    public static List<ExcelRange>? PrintTitleRanges(ExcelDocument document) => Ranges(document, PrintTitlesSlot);

    /// <summary>Whether a range runs across every column.</summary>
    public static bool IsWholeRows(ExcelRange range) => range.FirstColumn == 0 && range.LastColumn == ExcelCellGrid.MaxColumns - 1;

    /// <summary>Whether a range runs down every row.</summary>
    public static bool IsWholeColumns(ExcelRange range) => range.FirstRow == 0 && range.LastRow == ExcelCellGrid.MaxRows - 1;

    /// <summary>
    /// Whether ranges can be print titles (51.37 in 1.00): at most two, each whole rows or whole columns, and two not
    /// both rows or both columns. The whole sheet is both.
    /// </summary>
    public static bool AreTitles(IReadOnlyList<ExcelRange> ranges)
    {
        if (ranges.Count > MaxTitleRanges)
        {
            return false;
        }

        foreach (var range in ranges)
        {
            if (!IsWholeRows(range) && !IsWholeColumns(range))
            {
                return false;
            }
        }

        return ranges.Count < MaxTitleRanges
            || !(IsWholeRows(ranges[0]) && IsWholeRows(ranges[1])) && !(IsWholeColumns(ranges[0]) && IsWholeColumns(ranges[1]));
    }

    /// <summary>
    /// Works out the state's print fields from the names again (51.38 in 1.00), as Excel does after a name, a column
    /// width, the print area or titles, or an edit that moves references changes: whether there is a print area and
    /// its range when it is one, and the print titles' columns' width, in pixels or, with a TTY printer chosen, in the
    /// characters it prints them in, and rows. Titles that cannot be titles count as none.
    /// </summary>
    public static void Update(ExcelDocument document, ExcelPrinterType printer)
    {
        var state = document.State;
        var area = PrintAreaRanges(document);
        state.HasPrintArea = area is not null;
        state.PrintAreaIsOneRange = area is [_];
        if (area is [var range])
        {
            state.PrintAreaRange = range;
        }

        int width = 0, rows = 0;
        if (PrintTitleRanges(document) is { } titles && AreTitles(titles))
        {
            foreach (var title in titles)
            {
                if (IsWholeRows(title))
                {
                    rows = title.LastRow - title.FirstRow + 1;
                }

                if (IsWholeColumns(title))
                {
                    width = 0;
                    for (int column = title.FirstColumn; column <= title.LastColumn; column++)
                    {
                        width += printer == ExcelPrinterType.Tty ? TtyCharacters(state.GetColumnWidth(column), state.DigitWidth) : state.GetColumnWidth(column);
                    }
                }
            }
        }

        state.PrintTitleColumnsWidth = (ushort)width;
        state.PrintTitleRowCount = (ushort)rows;
    }

    // The characters a TTY printer gives a column of so many pixels (51.27 in 1.00): the pixels less the column's
    // padding, in the standard font's digits rounded to the nearest, and one more; none for a hidden column.
    internal static int TtyCharacters(int pixels, int digitWidth)
        => pixels == 0 || digitWidth == 0 ? 0 : (pixels + digitWidth / 2 - ExcelSheetState.ColumnPadding) / digitWidth + 1;

    /// <summary>
    /// The ranges a reference's text names, such as <c>$C$10:$F$20</c> or <c>$1:$2,$A:$A</c>: whole rows run across
    /// every column and whole columns down every row. Null for text that is not a reference.
    /// </summary>
    public static List<ExcelRange>? Ranges(string definition)
    {
        var ranges = new List<ExcelRange>();
        foreach (var part in definition.TrimStart('=').Split(','))
        {
            var ends = part.Split(':');
            if (ends.Length > 2 || Point(ends[0]) is not { } first || Point(ends[^1]) is not { } last
                || first.Row.HasValue != last.Row.HasValue || first.Column.HasValue != last.Column.HasValue
                || (ends.Length == 1 && (first.Row is null || first.Column is null)))
            {
                return null;
            }

            int firstRow = first.Row ?? 0, lastRow = last.Row ?? ExcelCellGrid.MaxRows - 1;
            int firstColumn = first.Column ?? 0, lastColumn = last.Column ?? ExcelCellGrid.MaxColumns - 1;
            ranges.Add(new ExcelRange(Math.Min(firstRow, lastRow), Math.Min(firstColumn, lastColumn), Math.Max(firstRow, lastRow), Math.Max(firstColumn, lastColumn)));
        }

        return ranges;

        // "$C$10", "$1" or "$A": a cell, a row or a column, from 0.
        static (int? Row, int? Column)? Point(string text)
        {
            text = text.Replace("$", "", StringComparison.Ordinal).Trim();
            int i = 0, column = 0;
            while (i < text.Length && char.IsAsciiLetter(text[i]))
            {
                column = column * 26 + char.ToUpperInvariant(text[i]) - 'A' + 1;
                i++;
            }

            bool hasRow = int.TryParse(text.AsSpan(i), NumberStyles.None, CultureInfo.InvariantCulture, out int row);
            if ((i == 0 && !hasRow) || (i < text.Length && !hasRow) || column > ExcelCellGrid.MaxColumns || (hasRow && row is < 1 or > ExcelCellGrid.MaxRows))
            {
                return null;
            }

            return (hasRow ? row - 1 : null, i > 0 ? column - 1 : null);
        }
    }

    private static List<ExcelRange>? Ranges(ExcelDocument document, int slot)
        => slot < document.Names.Count && document.Names[slot] is { Definition.IsEmpty: false } name ? Ranges(name.GetDefinitionText(document)) : null;
}
