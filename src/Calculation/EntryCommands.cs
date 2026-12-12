using System.Text;
using System.Runtime.InteropServices;
using MacExcelReader.Internal;

namespace MacExcelReader;

// SELECT and FORMULA (docs/Calculation.md, "Command macros").
internal sealed partial class CommandSession
{
    private readonly List<CellArea> _selectAreas = [], _selectActiveAreas = [];

    // SELECT(cells, active cell): the selection and active cell of the active document, which the cells must be on,
    // the active cell scrolled into view. The cells may be given as text, an R1C1 reference relative to the active cell
    // or a name, as FORMULA.GOTO takes it; a number or logical value is taken as its text. Text naming no cells gives
    // #REF! (1a.0c in 1.00; `Command Arguments`: SELECT(99) and SELECT("a")).
    private Operand Select(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (cells, activeCellArgument) = arguments;
        if (active is null || arguments.Length == 0)
        {
            return Operand.Missing;
        }

        // The areas, kept from call to call: a macro selects cell after cell.
        var areas = _selectAreas;
        var activeAreas = _selectActiveAreas;
        areas.Clear();
        activeAreas.Clear();
        if (!cells.IsGiven() && activeCellArgument.IsGiven())
        {
            // Cells left out keep the selection, the active cell moving within it (`Macro Sweep`: SELECT(,!D1)).
            foreach (var range in Runner.Selection)
            {
                areas.Add(new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn) { Source = active });
            }
        }
        else if (!TryReferenceAreas(cells, active, areas))
        {
            return Operand.Of(ExcelError.Reference);
        }

        // The active cell's text counts from the selection's first cell (`Reference Arguments`: "R[1]C[1]" with
        // "R1C1:R2C2" is B2).
        if (areas.Count > 0 && activeCellArgument.IsGiven()
            && !TryReferenceAreas(activeCellArgument, active, activeAreas, new ExcelCellAddress(areas[0].FirstRow, areas[0].FirstColumn)))
        {
            return Operand.Of(ExcelError.Reference);
        }

        // Cells on another document give #REF! (`Other Documents`: SELECT($A$1) of the macro sheet).
        foreach (var area in CollectionsMarshal.AsSpan(areas))
        {
            if (!IsOn(e, area, active))
            {
                return Operand.Of(ExcelError.Reference);
            }
        }

        // The active cell is taken by its place alone, so one on another document, the macro sheet's own among them, is
        // the active document's cell there (`Macro Sweep`: SELECT(!D1:E2,D1) is TRUE).
        if (areas.Count == 0)
        {
            return Operand.Missing;
        }

        const int MaxStackAreas = 16;
        Span<ExcelRange> selection = areas.Count <= MaxStackAreas ? stackalloc ExcelRange[MaxStackAreas] : new ExcelRange[areas.Count];
        selection = selection[..areas.Count];
        for (int i = 0; i < selection.Length; i++)
        {
            var area = areas[i];
            selection[i] = new ExcelRange(area.FirstRow, area.FirstColumn, area.LastRow, area.LastColumn);
        }

        var first = areas[0];
        var cell = new ExcelCellAddress(first.FirstRow, first.FirstColumn);
        if (activeAreas.Count > 0)
        {
            cell = new ExcelCellAddress(activeAreas[0].FirstRow, activeAreas[0].FirstColumn);

            // An active cell outside the selection gives #VALUE! (`Macro Errors 2`: SELECT(!Z1,!A1)).
            if (!Contains(selection, cell))
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        Runner.SetSelection(selection);
        Runner.ActiveCell = cell;

        // Excel scrolls the active cell into view (`Window Commands`).
        Reveal(cell);
        return Operand.Of(true);
    }

    /// <summary>
    /// FORMULA(text): enters a formula (R1C1 text, #VALUE! when Excel cannot compile it) or a value in the active cell,
    /// text read as a typed entry is: a number, a date (shown m/d/yy), TRUE or FALSE, or else text.
    /// </summary>
    private Operand Formula(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (valueArgument, _) = arguments;

        if (active is null || arguments.Length == 0)
        {
            return Operand.Missing;
        }

        // A value left out enters nothing, before the cells are read (`Formula Missing`, `Macro Probes`: FORMULA(,-3)
        // is TRUE in 1.5).
        if (!valueArgument.IsGiven())
        {
            return Operand.Of(true);
        }

        if (!TryEntryCells(e, arguments, active, out var target, out var ranges, out var refused))
        {
            return refused;
        }

        var document = target.Document;
        var cell = ranges is null ? Runner.ActiveCell : new ExcelCellAddress(ranges[0].FirstRow, ranges[0].FirstColumn);
        if (ChangesPartOfShared(document, [new ExcelRange(cell, cell)]))
        {
            return Operand.Of(ExcelError.Value);
        }

        var value = EntryValue(e, valueArgument);
        if (value.Kind == ExcelValueKind.Text && value.Text!.StartsWith('='))
        {
            // Text Excel cannot compile gives #VALUE! and leaves the cell as it was (`Uncompilable Text`).
            if (R1C1Formula.TryParse(value.Text, cell, document, addExternalDocuments: true) is not { } formula)
            {
                return Operand.Of(ExcelError.Value);
            }

            document.Cells[cell].SetFormula(formula);
            Runner.GrowReferencedSheets(document, formula);
            Runner.Entered(document, cell);
            Recalculate(target);
            return Operand.Of(true);
        }

        // Empty text empties the cell, its formats kept, as typing nothing does (`Name Removal`: FORMULA("") on =Used*3).
        if (value.Kind == ExcelValueKind.Text && value.Text!.Length == 0)
        {
            document.Cells.Find(cell.Row, cell.Column)?.Clear();
        }
        else
        {
            Enter(document.Cells[cell], value, e.Version, e.LocalNow.Year);
        }

        Runner.Entered(document, cell);
        Recalculate(target);
        return Operand.Of(true);
    }

    // What FORMULA, FORMULA.FILL and FORMULA.ARRAY enter: an array as the formula of its constant, so FORMULA.ARRAY makes
    // an array formula of it (`Macro Fuzz`: FORMULA({1,2;3,4}) enters ={1,2;3,4}); anything else as its value.
    private static ExcelValue EntryValue(FormulaEvaluator e, in Operand argument)
    {
        if (argument.Array is not { } array)
        {
            return e.ToValue(argument);
        }

        var text = new StringBuilder("={");
        for (int row = 0; row < array.GetLength(0); row++)
        {
            for (int column = 0; column < array.GetLength(1); column++)
            {
                if (row > 0 || column > 0)
                {
                    text.Append(column == 0 ? ';' : ',');
                }

                text.Append(WorksheetFunctions.ConstantText(array[row, column], quoted: true));
            }
        }

        return text.Append('}').ToString();
    }

    // Where FORMULA, FORMULA.FILL and FORMULA.ARRAY enter: from Excel 1.5 the cells their second argument gives, on
    // whichever sheet they are, else the active document's selection (null ranges). Text naming no cells, a number, or
    // the argument left empty, gives #REF! (`Macro Sweep`: FORMULA(5,0) and FORMULA(5,) in 1.5).
    private bool TryEntryCells(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator active, out ExcelCalculator target, out ExcelRange[]? ranges, out Operand refused)
    {
        target = active;
        ranges = null;
        refused = default;
        if (e.Version < ExcelVersion.Excel150 || arguments.Length < 2)
        {
            return true;
        }

        // Text is read as R1C1 text from the active cell (`Macro Fuzz`: FORMULA(44,"R[2]C[2]")).
        var areas = new List<CellArea>();
        if (!arguments[1].IsGiven() || !TryReferenceAreas(arguments[1], active, areas))
        {
            refused = Operand.Of(ExcelError.Reference);
            return false;
        }

        target = areas[0].Source ?? e.Calculator;
        ranges = new ExcelRange[areas.Count];
        for (int i = 0; i < ranges.Length; i++)
        {
            var area = areas[i];
            ranges[i] = new ExcelRange(area.FirstRow, area.FirstColumn, area.LastRow, area.LastColumn);
        }

        return true;
    }

    // A value as FORMULA enters it: text read as typed, a date or time shown in the format of the form it was typed in.
    private static void Enter(ExcelCell cell, ExcelValue value, ExcelVersion version, int year)
    {
        int format = 0;
        cell.SetValue(value.Kind == ExcelValueKind.Text ? TypedValue(value.Text!, version, year, out format) : value);
        if (format != 0)
        {
            cell.NumberFormat = format;
        }
    }

    // Text typed into a cell or a dialog: TRUE or FALSE, an error value (`Sort`: FORMULA("#N/A")), a number, a date or
    // a time with the built-in format of the form it was typed in (`Typed Formats`), or else the text.
    private static ExcelValue TypedValue(string text, ExcelVersion version, int year, out int format)
    {
        format = 0;
        if (BooleanText.TryParse(text, version, out bool logical))
        {
            return logical;
        }

        if (ExcelErrorExtensions.TryParse(text, out var error))
        {
            return ExcelValue.FromError(error);
        }

        return ExcelNumberText.TryParse(text, version, year, out double number, out format) ? number : text;
    }
}
