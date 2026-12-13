using System.Globalization;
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
    /// arguments left out take the last search's (1e.16 in 1.00). See <see cref="Find(ExcelCalculator, FormulaSearch)"/>.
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
            if (!e.TryText(e.ToValue(textArgument), out string text, out _))
            {
                return Operand.Missing;
            }

            search = search with { Text = text };
        }

        if (!TryOption(e, inArgument, search.Values, out bool values) || !TryOption(e, atArgument, search.Part, out bool part)
            || !TryOption(e, byArgument, search.ByColumns, out bool byColumns) || !TryOption(e, directionArgument, search.Backward, out bool backward))
        {
            // A code out of range gives #VALUE! (1e.16 in 1.00; `Command Arguments`).
            return Operand.Of(ExcelError.Value);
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
    /// (123.5 formatted 0.00 is <c>123.5</c>, and in Excel 1.5 a number in a date or time format its date and time,
    /// <c>1/2/1984</c>), leaving out hidden formulas on a protected document; looking at values,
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
            if (FindText(document, row, column, search.Values, active.Version, active.Language) is not { } text
                || (empty ? text.Length != 0 : text.Length == 0 || !WorksheetFunctions.WildcardMatch(text, pattern, prefix: false)))
            {
                continue;
            }

            Runner.ActiveCell = new ExcelCellAddress(row, column);
            if (!inSelection)
            {
                Runner.SetSelection(new ExcelRange(row, column, row, column));
            }

            return Operand.Of(true);
        }

        return Operand.Of(false);
    }

    // A cell's text as FORMULA.FIND reads it, or null for a cell it leaves out.
    private static string? FindText(ExcelDocument document, int row, int column, bool values, ExcelVersion version, ExcelLanguage language)
    {
        var cell = document.Cells.Find(row, column);
        if (values)
        {
            if (document.State.GetColumnWidth(column) == 0)
            {
                return null;
            }

            return cell is { HasValue: true } ? ExcelValueFormatter.FormatCell(cell, document, column, version, language) : string.Empty;
        }

        if (cell is null || !cell.HasValue)
        {
            return string.Empty;
        }

        if (cell.IsHidden && document.State.IsProtected)
        {
            return null;
        }

        // A number is its text as typed, which from Excel 1.03 is a date-formatted number's date (`Formula Find Dates`).
        return cell.Formula is { } formula ? formula.ToText(document, language)
            : cell.Value.Kind == ExcelValueKind.Number ? ExcelValueFormatter.FormatEntry(cell.Value.Number, cell.NumberFormat, document, version, language)
            : WorksheetFunctions.ConstantText(cell.Value, language);
    }

    /// <summary>
    /// TABLE(row input, column input): makes a table (<see cref="ExcelDocument.SetTable"/>) of the selection's cells below
    /// its first row and right of its first column, the inputs single cells on the active document (`Tables`). TABLE
    /// with one argument, which takes a second input from memory (Excel bugs), is not carried out; a protected document
    /// gives #VALUE! (4b.05 in 1.00).
    /// </summary>
    private Operand Table(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (rowArgument, columnArgument) = arguments;
        // A protected document gives #VALUE! (4b.05 in 1.00).
        if (active?.Document.State.IsProtected == true)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (active is null)
        {
            return Operand.Missing;
        }

        // The inputs are read first, text naming no cells giving #REF! (`Command Arguments`: TABLE(99), TABLE("a")).
        var rowAreas = new List<CellArea>();
        var columnAreas = new List<CellArea>();
        // Inputs on another document give #REF! too (`Other Documents`).
        if (rowArgument.IsGiven() && !TryReferenceAreas(rowArgument, active, rowAreas)
            || columnArgument.IsGiven() && !TryReferenceAreas(columnArgument, active, columnAreas)
            || rowAreas.Exists(area => !IsOn(e, area, active)) || columnAreas.Exists(area => !IsOn(e, area, active)))
        {
            return Operand.Of(ExcelError.Reference);
        }

        // With no inputs TABLE does nothing (4b.05 in 1.00; `Macro Sweep`: TABLE() is TRUE). An input of more than one
        // cell, or one in a range of the selection other than its first cell, gives #REF!; a range's first cell is taken
        // (`Macro Fuzz`: TABLE(!D1,!D1) with D1:E2 selected).
        if (arguments.Length == 0)
        {
            return Operand.Of(true);
        }

        if (!TryInput(rowAreas, active, out var rowInput) || !TryInput(columnAreas, active, out var columnInput)
            || InTable(rowInput) || InTable(columnInput))
        {
            return Operand.Of(ExcelError.Reference);
        }

        if (arguments.Length != 2)
        {
            return Operand.Missing;
        }

        if (rowInput is null && columnInput is null)
        {
            return Operand.Missing;
        }

        // Each range of the selection becomes a table in turn; one of a single row or column gives #VALUE!, the tables
        // before it kept (`Edge Arguments`: H40:I41 made before H45:I45 refused it).
        foreach (var selection in Runner.Selection)
        {
            if (selection.LastRow == selection.FirstRow || selection.LastColumn == selection.FirstColumn)
            {
                Recalculate(active);
                return Operand.Of(ExcelError.Value);
            }

            // The table's cells across part of an array formula or table give #VALUE! (`4b.06` in 1.00; `Array Editing`
            // R15); over a whole table they replace it (R21).
            var cells = new ExcelRange(selection.FirstRow + 1, selection.FirstColumn + 1, selection.LastRow, selection.LastColumn);
            if (ChangesPartOfShared(active.Document, [cells]))
            {
                Recalculate(active);
                return Operand.Of(ExcelError.Value);
            }

            active.Document.SetTable(cells, rowInput, columnInput);
            Runner.Entered(active.Document, cells);
        }

        Recalculate(active);
        return Operand.Of(true);
    }

    // Whether a table input lies in a range of the selection, not at its first cell (4b.03 in 1.00).
    private bool InTable(ExcelCellAddress? input)
    {
        if (input is not { } cell)
        {
            return false;
        }

        foreach (var range in Runner.Selection)
        {
            if (cell.Row >= range.FirstRow && cell.Row <= range.LastRow && cell.Column >= range.FirstColumn && cell.Column <= range.LastColumn
                && (cell.Row != range.FirstRow || cell.Column != range.FirstColumn))
            {
                return true;
            }
        }

        return false;
    }

    // A table input: a single cell on the active document, or none when left out.
    private static bool TryInput(List<CellArea> areas, ExcelCalculator active, out ExcelCellAddress? input)
    {
        input = null;
        if (areas.Count == 0)
        {
            return true;
        }

        if (areas is not [{ IsCell: true } area] || area.Source != active)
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
    /// reference on another document makes that document active first. Text is a name or an R1C1 reference, or several
    /// joined by commas, relative to the front document's active cell (<c>"Rng"</c>, <c>"R100C26"</c>,
    /// <c>"R[5]C[3]"</c>, <c>"R2C2,R40C5"</c>), on the open document a quoted title before a <c>!</c> names
    /// (<c>"'Test:Sheet'!Rng"</c>); other text, A1 references, unquoted titles and documents not open included, is
    /// #REF! and changes nothing (`Goto Text`). An area larger than the pane shows from its top left. With none it does nothing (1e.11 in 1.00, `Last Commands`, `Goto Commands`, `Goto Frozen`: Z100 shows rows
    /// 82–100 and columns U–Z, then B2 rows 2–20 and columns B–G).
    /// </summary>
    private Operand FormulaGoto(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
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
        else if (referenceArgument.Kind == OperandKind.Value && e.TryText(referenceArgument.Value, out string text, out _))
        {
            // A number or logical value is taken as its text, which names no reference (`Command Arguments`:
            // FORMULA.GOTO(99) gives #REF!).
            if (!TryTextAreas(text, active, areas))
            {
                return Operand.Of(ExcelError.Reference);
            }

            target = areas[0].Source!;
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

        Runner.SetSelection(selection);
        Runner.ActiveCell = new ExcelCellAddress(last.FirstRow, last.FirstColumn);
        Runner.Changed.Add(target.Document);
        return Operand.Of(true);
    }

    // FORMULA.GOTO's text: an R1C1 reference or a name, perhaps after an open document's title and "!", the title quoted
    // when it is not a plain name ('Test:OT saved'!R100C26); relative parts count from the active document's active
    // cell (`Goto Text Other`: 'Test:GSd'!R[2]C[1] from C3 went to D5 whatever GSd's own active cell).
    private bool TryTextAreas(string text, ExcelCalculator active, List<CellArea> areas, ExcelCellAddress? from = null)
    {
        var target = active;
        int bang = text.LastIndexOf('!');
        if (bang >= 0)
        {
            var title = text.AsSpan(0, bang);
            if (title.Length > 2 && title[0] == '\'' && title[^1] == '\'')
            {
                title = title[1..^1].ToString().Replace("''", "'", StringComparison.Ordinal);
            }
            else if (title.IsEmpty || title.ContainsAny(":' "))
            {
                return false;
            }

            if (Runner.DocumentTitled(title.ToString()) is not { } document)
            {
                return false;
            }

            target = Runner.CalculatorFor(document);
            text = text[(bang + 1)..];
        }

        // A name goes to each of its ranges (`Macro Fuzz`: a name DEFINE.NAME made of D1 and F3 selected both).
        if (FindName(target.Document, text) is { Definition.IsEmpty: false } name)
        {
            foreach (var part in name.GetDefinitionText(target.Document).TrimStart('=').Replace("$", "", StringComparison.Ordinal).Split(','))
            {
                if (!ExcelRange.TryParse(part, out var range))
                {
                    areas.Clear();
                    return TryR1C1Areas(text, target, areas, from ?? Runner.ActiveCell);
                }

                areas.Add(new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn) { Source = target });
            }

            return true;
        }

        return TryR1C1Areas(text, target, areas, from ?? Runner.ActiveCell);
    }

    /// <summary>
    /// Text as a reference, read as FORMULA.GOTO reads it (a name, or R1C1 text from the active cell) on the active
    /// document: its first area. False with no active document or for text that names no cells.
    /// </summary>
    internal bool TryTextReference(string text, out CellArea area)
    {
        area = default;
        var areas = new List<CellArea>();
        if (Active is not { } active || !TryTextAreas(text, active, areas))
        {
            return false;
        }

        area = areas[0];
        return true;
    }

    // Whether an area is on the active document: one with no source is on the sheet the formula is on, the macro sheet.
    private static bool IsOn(FormulaEvaluator e, in CellArea area, ExcelCalculator active) => (area.Source ?? e.Calculator) == active;

    // A reference argument as the commands read one (61.10 in 1.00): a reference's areas, or text (a number or logical
    // value taken as its text) as FORMULA.GOTO reads it, relative parts from the cell given or the active cell. False,
    // which the commands give as #REF!, for text that names no cells.
    private bool TryReferenceAreas(in Operand argument, ExcelCalculator active, List<CellArea> areas, ExcelCellAddress? from = null)
    {
        if (argument.Kind == OperandKind.Reference)
        {
            for (int i = 0; i < argument.AreaCount; i++)
            {
                areas.Add(argument.GetArea(i));
            }

            return true;
        }

        return argument.Kind == OperandKind.Value && FormulaEvaluator.TryText(argument.Value, active.Language, out string text, out _) && TryTextAreas(text, active, areas, from);
    }

    // An R1C1 reference, or several joined by commas (`Goto Text Other`: "R2C2,R40C5" selected both), its relative parts
    // from the active cell.
    private static bool TryR1C1Areas(string text, ExcelCalculator target, List<CellArea> areas, ExcelCellAddress from)
    {
        if (!R1C1Formula.TryToA1("=" + text, from, out string a1, out int references, language: target.Language) || references < 1)
        {
            return false;
        }

        foreach (var part in a1.TrimStart('=').Replace("$", "", StringComparison.Ordinal).Split(','))
        {
            if (!ExcelRange.TryParse(part, out var range) && !TryWholeRowsOrColumns(part, out range))
            {
                areas.Clear();
                return false;
            }

            areas.Add(new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn) { Source = target });
        }

        return areas.Count == references;
    }

    // Whole rows ("1:3", from R1:R3) or whole columns ("A:C", from C1:C3) (`TTY Setup`: "R1,C1" selected row 1 and
    // column A).
    private static bool TryWholeRowsOrColumns(string text, out ExcelRange range)
    {
        range = default;
        int colon = text.IndexOf(':');
        if (colon <= 0)
        {
            return false;
        }

        string first = text[..colon], last = text[(colon + 1)..];
        if (int.TryParse(first, NumberStyles.None, CultureInfo.InvariantCulture, out int top) && int.TryParse(last, NumberStyles.None, CultureInfo.InvariantCulture, out int bottom))
        {
            if (top < 1 || top > bottom || bottom > ExcelCellGrid.MaxRows)
            {
                return false;
            }

            range = new ExcelRange(top - 1, 0, bottom - 1, ExcelCellGrid.MaxColumns - 1);
            return true;
        }

        if (ExcelCellAddress.TryParse(first + "1", out var left) && ExcelCellAddress.TryParse(last + "1", out var right) && left.Column <= right.Column)
        {
            range = new ExcelRange(0, left.Column, ExcelCellGrid.MaxRows - 1, right.Column);
            return true;
        }

        return false;
    }

    // Scrolls the window's active pane only as far as it must to show an area (WindowPane says which pane and how the
    // window's record follows): its last row and column come to the nearer edge if out of view, then its first row and
    // column the same way, so an area larger than the pane shows from its top left (1e.0b in 1.00, `Goto Text Other`:
    // Z100:AD200 from A1 shows rows 100–118 and columns Y–AD). False for a pane Excel's experiments have not scrolled.
    // A target in frozen rows or columns does not move the pane that way (`Goto Commands`, `Last Commands`, `Goto
    // Frozen`).
    internal static bool Scroll(ExcelWindow window, ExcelSheetState state, CellArea area, WindowRect? screen)
    {
        if (!WindowPane.TryGet(window, state, out var pane, screen))
        {
            return false;
        }

        int firstRow = pane.FirstRow, firstColumn = pane.FirstColumn;
        if (area.FirstRow < firstRow && area.LastRow >= firstRow || area.FirstColumn < firstColumn && area.LastColumn >= firstColumn)
        {
            return false;
        }

        int top = pane.Top, left = pane.Left;
        if (area.FirstRow >= firstRow)
        {
            top = pane.RowToEdge(pane.RowToEdge(top, area.LastRow), area.FirstRow);
        }

        if (area.FirstColumn >= firstColumn)
        {
            left = pane.ColumnToEdge(pane.ColumnToEdge(left, area.LastColumn), area.FirstColumn);
        }

        pane.Show(top, left);
        return true;
    }
}
