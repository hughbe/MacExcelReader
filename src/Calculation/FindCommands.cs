using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// A FORMULA.FIND search: the text, whether it looks at values (else formulas), whether the text may be part of a
/// cell's (else all of it), whether it goes down columns (else along rows), and whether it goes back.
/// </summary>
internal readonly record struct FormulaSearch(string Text, bool Values, bool Part, bool ByColumns, bool Backward);

// FORMULA.FIND and TABLE (docs/Calculation.md, `Edge Commands`, `Tables`).
internal sealed partial class CommandSession
{
    // The longest text FORMULA.FIND looks for with the stars that make it part of a cell's.
    private const int MaxFindText = 254;

    /// <summary>
    /// FORMULA.FIND(text, 1 formulas or 2 values, 1 whole or 2 part, 1 by rows or 2 by columns, 1 next or 2 previous):
    /// arguments left out take the last search's (1e.16 in 1.00). See <see cref="Find"/>.
    /// </summary>
    private Operand FormulaFind(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (textArgument, inArgument, atArgument, byArgument, directionArgument) = arguments;
        if (active is null)
        {
            return Operand.Missing;
        }

        var search = Runner.LastSearch;
        if (textArgument.IsGiven())
        {
            if (!FormulaEvaluator.TryText(e.ToValue(textArgument), out string text, out _))
            {
                return Operand.Missing;
            }

            search = search with { Text = text };
        }

        if (!TryOption(e, inArgument, search.Values, out bool values) || !TryOption(e, atArgument, search.Part, out bool part)
            || !TryOption(e, byArgument, search.ByColumns, out bool byColumns) || !TryOption(e, directionArgument, search.Backward, out bool backward))
        {
            return Operand.Missing;
        }

        Runner.LastSearch = search with { Values = values, Part = part, ByColumns = byColumns, Backward = backward };
        return Find(active, Runner.LastSearch);
    }

    // An argument of 1 or 2 as false or true, or the last search's when left out.
    private static bool TryOption(FormulaEvaluator e, in Operand argument, bool last, out bool second)
    {
        second = last;
        if (!argument.IsGiven())
        {
            return true;
        }

        if (!TryCode(e, argument, 1, 2, out int code))
        {
            return false;
        }

        second = code == 2;
        return true;
    }

    /// <summary>
    /// Finds the next cell (or the previous) whose text matches, from the active cell, along rows or down columns,
    /// wrapping round and coming to the active cell last: in the selection when it is more than one cell, moving only
    /// the active cell, otherwise in the sheet's grid, selecting the cell. The text matches as Excel's criteria do, all
    /// of a cell's text with ? and * as wildcards and case ignored, or with part any cell containing it; empty text
    /// finds an empty cell. Looking at formulas, a cell's text is its formula (A1 style) or its constant as typed
    /// (123.5 formatted 0.00 is <c>123.5</c>), leaving out hidden formulas on a protected document; looking at values,
    /// it is the value as displayed (<c>123.50</c>), leaving out hidden columns. TRUE when found, FALSE, changing
    /// nothing, when not (`Edge Commands`). A selection of several ranges is searched range by range (`Open Commands`).
    /// </summary>
    private Operand Find(ExcelCalculator active, FormulaSearch search)
    {
        var document = active.Document;
        var selection = Runner.Selection;
        bool inSelection = selection.Count > 1 || selection[0].First != selection[0].Last;
        IReadOnlyList<ExcelRange> areas = inSelection
            ? selection
            : [new ExcelRange(0, 0, Math.Max(0, document.Cells.RowCount - 1), Math.Max(0, document.Cells.ColumnCount - 1))];
        string pattern = search.Text.Length > MaxFindText ? search.Text[..MaxFindText] : search.Text;
        bool empty = pattern.Length == 0;
        if (!empty && search.Part)
        {
            pattern = "*" + pattern + "*";
        }

        // Every cell of the areas in turn, each area along its rows (or down its columns), and where the active cell is.
        var cells = new List<ExcelCellAddress>();
        int start = -1;
        foreach (var area in areas)
        {
            int height = area.LastRow - area.FirstRow + 1, width = area.LastColumn - area.FirstColumn + 1;
            for (int n = 0; n < height * width; n++)
            {
                var address = search.ByColumns
                    ? new ExcelCellAddress(area.FirstRow + n % height, area.FirstColumn + n / height)
                    : new ExcelCellAddress(area.FirstRow + n / width, area.FirstColumn + n % width);
                if (start < 0 && address == Runner.ActiveCell)
                {
                    start = cells.Count;
                }

                cells.Add(address);
            }
        }

        int count = cells.Count;
        if (start < 0)
        {
            start = search.Backward ? 0 : count - 1;
        }

        int step = search.Backward ? -1 : 1;
        for (int n = 1; n <= count; n++)
        {
            var (row, column) = cells[((start + n * step) % count + count) % count];
            if (FindText(document, row, column, search.Values) is not { } text
                || (empty ? text.Length != 0 : text.Length == 0 || !WorksheetFunctions.WildcardMatch(text, pattern, prefix: false)))
            {
                continue;
            }

            Runner.ActiveCell = new ExcelCellAddress(row, column);
            if (!inSelection)
            {
                Runner.Selection = [new ExcelRange(row, column, row, column)];
            }

            return Operand.Of(true);
        }

        return Operand.Of(false);
    }

    // A cell's text as FORMULA.FIND reads it, or null for a cell it leaves out.
    private static string? FindText(ExcelDocument document, int row, int column, bool values)
    {
        var cell = document.Cells.Find(row, column);
        if (values)
        {
            if (document.State.GetColumnWidth(column) == 0)
            {
                return null;
            }

            return cell is { HasValue: true } ? ExcelValueFormatter.FormatCell(cell, document) : string.Empty;
        }

        if (cell is null || !cell.HasValue)
        {
            return string.Empty;
        }

        if (cell.IsHidden && document.State.IsProtected)
        {
            return null;
        }

        return cell.Formula is { } formula ? formula.ToText(document) : WorksheetFunctions.ConstantText(cell.Value);
    }

    /// <summary>
    /// TABLE(row input, column input): makes a table (<see cref="ExcelDocument.SetTable"/>) of the selection's cells below
    /// its first row and right of its first column, the inputs single cells on the active document (`Tables`). TABLE
    /// with one argument, which takes a second input from memory (Excel bugs), and a protected document are not carried
    /// out.
    /// </summary>
    private Operand Table(ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (rowArgument, columnArgument) = arguments;
        if (active is null || active.Document.State.IsProtected || arguments.Length != 2 || Runner.Selection.Count != 1)
        {
            return Operand.Missing;
        }

        var selection = Runner.Selection[0];
        if (selection.LastRow == selection.FirstRow || selection.LastColumn == selection.FirstColumn
            || !TryInput(rowArgument, active, out var rowInput) || !TryInput(columnArgument, active, out var columnInput)
            || rowInput is null && columnInput is null)
        {
            return Operand.Missing;
        }

        active.Document.SetTable(new ExcelRange(selection.FirstRow + 1, selection.FirstColumn + 1, selection.LastRow, selection.LastColumn), rowInput, columnInput);
        Recalculate(active);
        return Operand.Of(true);
    }

    // A table input: a single cell on the active document, or none when left out.
    private static bool TryInput(in Operand argument, ExcelCalculator active, out ExcelCellAddress? input)
    {
        input = null;
        if (!argument.IsGiven())
        {
            return true;
        }

        if (argument.Kind != OperandKind.Reference || argument.AreaCount != 1 || argument.GetArea(0) is not { IsCell: true } area || area.Source != active)
        {
            return false;
        }

        input = new ExcelCellAddress(area.FirstRow, area.FirstColumn);
        return true;
    }

    /// <summary>
    /// FORMULA.GOTO(reference): selects the reference, the first cell of its last area active, and scrolls the window
    /// only as far as it must to show that area whole: up or left to put it at the top or left edge, down or right to put
    /// it on the last whole row or column, the pattern phase following the scroll (spec §13, <see cref="Scroll"/>). A
    /// reference on another document makes that document active first. Text is a name or an R1C1 reference, relative
    /// to the active cell (<c>"Rng"</c>, <c>"R100C26"</c>, <c>"R[5]C[3]"</c>); other text, A1 references included, is an
    /// error. With none it does nothing (1e.11 in 1.00, `Last Commands`, `Goto Commands`, `Goto Frozen`: Z100 shows rows
    /// 82–100 and columns U–Z, then B2 rows 2–20 and columns B–G). Text naming another document, and an area larger than
    /// the pane, are not carried out.
    /// </summary>
    private Operand FormulaGoto(ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (referenceArgument, _) = arguments;
        if (active is null)
        {
            return Operand.Missing;
        }

        if (!referenceArgument.IsGiven())
        {
            return Operand.Of(true);
        }

        var target = active;
        var areas = new List<CellArea>();
        if (referenceArgument.Kind == OperandKind.Reference)
        {
            target = referenceArgument.GetArea(0).Source ?? active;
            for (int i = 0; i < referenceArgument.AreaCount; i++)
            {
                if ((referenceArgument.GetArea(i).Source ?? active) != target)
                {
                    return Operand.Missing;
                }

                areas.Add(referenceArgument.GetArea(i));
            }
        }
        else if (referenceArgument.Kind == OperandKind.Value && referenceArgument.Value.Kind == ExcelValueKind.Text)
        {
            string text = referenceArgument.Value.Text!;
            if (text.Contains('!'))
            {
                return Operand.Missing;
            }

            if (TryR1C1Area(text, active, out var area) || TryNamedArea(active, text, out area))
            {
                areas.Add(area);
            }
            else
            {
                return Operand.Of(ExcelError.Value);
            }
        }
        else
        {
            return Operand.Missing;
        }

        if (target.Document.Windows is not [var window, ..])
        {
            return Operand.Missing;
        }

        var last = areas[^1];
        if (!Scroll(window, target.Document.State, last, Runner.ScreenRect(window)))
        {
            return Operand.Missing;
        }

        var selection = new ExcelRange[areas.Count];
        for (int i = 0; i < selection.Length; i++)
        {
            selection[i] = new ExcelRange(areas[i].FirstRow, areas[i].FirstColumn, areas[i].LastRow, areas[i].LastColumn);
        }

        if (target.Document != Runner.ActiveDocument)
        {
            // The other document's window comes to the front.
            StoreSelection();
            Runner.RememberFront();
            int index = Runner.Windows.FindIndex(title => Runner.DocumentTitled(title) == target.Document);
            if (index > 0)
            {
                string title = Runner.Windows[index];
                Runner.Windows.RemoveAt(index);
                Runner.Windows.Insert(0, title);
            }

            Runner.ActiveDocument = target.Document;
        }

        Runner.Selection = selection;
        Runner.ActiveCell = new ExcelCellAddress(last.FirstRow, last.FirstColumn);
        Runner.Changed.Add(target.Document);
        return Operand.Of(true);
    }

    // An R1C1 reference to one area, its relative parts from the active cell.
    private bool TryR1C1Area(string text, ExcelCalculator active, out CellArea area)
    {
        area = default;
        if (!R1C1Formula.TryToA1("=" + text, Runner.ActiveCell, out string a1, out int references) || references != 1
            || !ExcelRange.TryParse(a1.TrimStart('=').Replace("$", "", StringComparison.Ordinal), out var range))
        {
            return false;
        }

        area = new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn) { Source = active };
        return true;
    }

    // Scrolls the window's active pane only as far as it must to show an area whole (WindowPane says which pane and how
    // the window's record follows); false for an area larger than the pane, or a pane Excel's experiments have not
    // scrolled. A target in frozen rows or columns does not move the pane that way (`Goto Commands`, `Last Commands`,
    // `Goto Frozen`).
    internal static bool Scroll(ExcelWindow window, ExcelSheetState state, CellArea area, WindowRect? screen)
    {
        if (!WindowPane.TryGet(window, state, out var pane, screen))
        {
            return false;
        }

        int x0 = pane.CellsLeft, edge = pane.RightEdge, firstRow = pane.FirstRow, firstColumn = pane.FirstColumn;
        if (area.Rows > pane.WholeRows || x0 + pane.Widths(area.FirstColumn, area.LastColumn) - 1 > edge
            || area.FirstRow < firstRow && area.LastRow >= firstRow || area.FirstColumn < firstColumn && area.LastColumn >= firstColumn)
        {
            return false;
        }

        int top = pane.Top, left = pane.Left;
        if (area.FirstRow >= firstRow)
        {
            if (area.FirstRow < top)
            {
                top = area.FirstRow;
            }
            else if (area.LastRow > top + pane.WholeRows - 1)
            {
                top = area.LastRow - pane.WholeRows + 1;
            }
        }

        if (area.FirstColumn >= firstColumn)
        {
            if (area.FirstColumn < left)
            {
                left = area.FirstColumn;
            }
            else if (x0 + pane.Widths(left, area.LastColumn) - 1 > edge)
            {
                left = area.LastColumn;
                while (left > firstColumn && x0 + pane.Widths(left - 1, area.LastColumn) - 1 <= edge)
                {
                    left--;
                }
            }
        }

        pane.Show(top, left);
        return true;
    }
}
