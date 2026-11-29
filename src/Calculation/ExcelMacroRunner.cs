using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// Runs command macros on documents held in memory, as Excel 1.x runs them (docs/Calculation.md): a macro sheet's
/// formulas are worked out down the column from the macro's first cell, and its commands change the documents: SELECT
/// picks cells on the active document, FORMULA enters R1C1 formula text or a typed value in the active cell,
/// DEFINE.NAME and DELETE.NAME change its names, CLEAR clears the selection, and each change recalculates the document.
/// </summary>
/// <remarks>
/// The documents a macro names (its <c>!A1</c> references are to <see cref="ActiveDocument"/>, the rest through
/// <see cref="DocumentResolver"/>) are changed in place. Commands the runner does not carry out make
/// <see cref="Run(string)"/> return false.
/// </remarks>
public sealed class ExcelMacroRunner
{
    private readonly ExcelCalculator _macros;
    private readonly Dictionary<ExcelDocument, ExcelCalculator> _calculators = [];
    private ExcelDocument? _active;

    /// <summary>Creates a runner for the macros on a macro sheet.</summary>
    public ExcelMacroRunner(ExcelDocument macroSheet, ExcelVersion version = ExcelVersion.Excel100)
    {
        ArgumentNullException.ThrowIfNull(macroSheet);
        MacroSheet = macroSheet;
        Version = version;
        _macros = new ExcelCalculator(macroSheet, version) { DocumentResolver = Resolve };
    }

    /// <summary>Gets the macro sheet whose macros run.</summary>
    public ExcelDocument MacroSheet { get; }

    /// <summary>Gets the release whose rules the runner follows.</summary>
    public ExcelVersion Version { get; }

    /// <summary>
    /// Gets or sets how the runner finds the other documents macros name, by their names in the external-document
    /// table (a file name, or a path); see <see cref="ExcelCalculator.DocumentResolver"/>.
    /// </summary>
    public Func<string, ExcelDocument?>? DocumentResolver { get; set; }

    /// <summary>Gets or sets the active document, which <c>!A1</c> references and SELECT, FORMULA and the rest work on.</summary>
    public ExcelDocument? ActiveDocument
    {
        get => _active;
        set
        {
            _active = value;
            ActiveCell = default;
            Selection = [new ExcelRange(0, 0, 0, 0)];
        }
    }

    /// <summary>Gets the active cell of the active document.</summary>
    public ExcelCellAddress ActiveCell { get; internal set; }

    /// <summary>Gets the selected areas of the active document.</summary>
    public IReadOnlyList<ExcelRange> Selection { get; internal set; } = [new ExcelRange(0, 0, 0, 0)];

    /// <summary>Runs the macro a name on the macro sheet points at.</summary>
    /// <returns>False when the macro uses something the runner does not carry out; what it did before stays done.</returns>
    public bool Run(string macroName)
    {
        ArgumentNullException.ThrowIfNull(macroName);
        foreach (var name in MacroSheet.Names)
        {
            if (ExcelText.Equal(name.Name, macroName) && name.Definition.Length >= 4 && FormulaTokens.Normalize(name.Definition.Span[0]) is 0x24 or 0x2C)
            {
                var definition = name.Definition.Span;
                return Run(new ExcelCellAddress(RowWord.Row((ushort)(definition[1] << 8 | definition[2])), definition[3]));
            }
        }

        throw new ArgumentException($"The macro sheet has no macro named '{macroName}'.", nameof(macroName));
    }

    /// <summary>Runs the macro that starts at a cell of the macro sheet.</summary>
    public bool Run(ExcelCellAddress start)
    {
        var session = new CommandSession(this);
        return _macros.TryRunFunctionMacro(start, [], default, session, out _, out _);
    }

    // The calculator for a document the runner works on; one per document, so their state is kept.
    internal ExcelCalculator CalculatorFor(ExcelDocument document)
    {
        if (document == MacroSheet)
        {
            return _macros;
        }

        if (!_calculators.TryGetValue(document, out var calculator))
        {
            calculator = new ExcelCalculator(document, Version) { DocumentResolver = Resolve };
            _calculators[document] = calculator;
        }

        return calculator;
    }

    internal ExcelDocument? Resolve(string name) => DocumentResolver?.Invoke(name);
}

/// <summary>
/// A command macro's state: the runner, whose active document and selection the commands change.
/// </summary>
internal sealed class CommandSession(ExcelMacroRunner runner)
{
    public ExcelMacroRunner Runner { get; } = runner;

    public ExcelCalculator? Active => Runner.ActiveDocument is { } document ? Runner.CalculatorFor(document) : null;

    public static bool Handles(int number) => number is 57 or 90 or 99 or 100 or 102 or 104 or 107 or 136 or 145 or 149 or 169 or 170 or 186;

    /// <summary>
    /// Carries out a command: Missing when the runner cannot, which makes the formula, and so the run, unsupported.
    /// </summary>
    public Operand Command(FormulaEvaluator e, int number, ReadOnlySpan<Operand> a)
    {
        var active = Active;
        switch (number)
        {
            case 99 or 104 or 149 or 186:
                // ERROR, ECHO, MESSAGE and BEEP change nothing in the documents.
                return Operand.Of(true);
            case 169:
                return active is null ? Operand.Missing : Operand.Of(Area(Runner.ActiveCell, active));
            case 170:
            {
                if (active is null)
                {
                    return Operand.Missing;
                }

                var areas = new CellArea[Runner.Selection.Count];
                for (int i = 0; i < areas.Length; i++)
                {
                    var range = Runner.Selection[i];
                    areas[i] = new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn) { Source = active };
                }

                return Operand.Of(areas);
            }

            case 100:
                return Select(a, active);
            case 57:
                return Formula(e, a, active);
            case 102:
                return DefineName(e, a, active);
            case 107:
                return DeleteName(e, a, active);
            case 90:
                return Clear(e, a, active);
            case 136:
                Recalculate(active);
                return Operand.Of(true);
            default:
                return Operand.Missing;
        }
    }

    private static CellArea Area(ExcelCellAddress cell, ExcelCalculator source) => new(cell.Row, cell.Row, cell.Column, cell.Column) { Source = source };

    // SELECT(cells, active cell): the selection and active cell of the active document, which the cells must be on.
    private Operand Select(ReadOnlySpan<Operand> a, ExcelCalculator? active)
    {
        if (active is null || a.Length == 0 || a[0].Kind != OperandKind.Reference || a[0].GetArea(0).Source != active)
        {
            return Operand.Missing;
        }

        var selection = new ExcelRange[a[0].AreaCount];
        for (int i = 0; i < selection.Length; i++)
        {
            var area = a[0].GetArea(i);
            selection[i] = new ExcelRange(area.FirstRow, area.FirstColumn, area.LastRow, area.LastColumn);
        }

        var first = a[0].GetArea(0);
        var cell = new ExcelCellAddress(first.FirstRow, first.FirstColumn);
        if (a.Length > 1 && a[1].Kind == OperandKind.Reference)
        {
            cell = new ExcelCellAddress(a[1].GetArea(0).FirstRow, a[1].GetArea(0).FirstColumn);
        }

        Runner.Selection = selection;
        Runner.ActiveCell = cell;
        return Operand.Of(true);
    }

    /// <summary>
    /// FORMULA(text): enters a formula (R1C1 text, refused as FALSE when it is not one) or a value in the active cell,
    /// text read as a typed entry is: a number, a date (shown m/d/yy), TRUE or FALSE, or else text.
    /// </summary>
    private Operand Formula(FormulaEvaluator e, ReadOnlySpan<Operand> a, ExcelCalculator? active)
    {
        if (active is null || a.Length == 0)
        {
            return Operand.Missing;
        }

        var document = active.Document;
        var value = e.ToValue(a[0]);
        if (value.Kind == ExcelValueKind.Text && value.Text!.StartsWith('='))
        {
            // Refused text leaves the cell as it was.
            if (R1C1Formula.TryParse(value.Text, Runner.ActiveCell, document) is not { } formula)
            {
                return Operand.Of(false);
            }

            document.Cells[Runner.ActiveCell].SetFormula(formula);
            Recalculate(active);
            return Operand.Of(true);
        }

        var cell = document.Cells[Runner.ActiveCell];
        if (value.Kind == ExcelValueKind.Text)
        {
            string text = value.Text!;
            if (BooleanText.TryParse(text, out bool logical))
            {
                cell.SetBoolean(logical);
            }
            else if (ExcelNumberText.TryParse(text, out double number, out bool date))
            {
                cell.SetNumber(number);
                if (date)
                {
                    cell.NumberFormat = 10;
                }
            }
            else
            {
                cell.SetText(text);
            }
        }
        else
        {
            cell.SetValue(value);
        }

        Recalculate(active);
        return Operand.Of(true);
    }

    /// <summary>
    /// DEFINE.NAME(name, refers to): defines a name on the active document as a reference (written absolute), R1C1
    /// formula text, or a value.
    /// </summary>
    private Operand DefineName(FormulaEvaluator e, ReadOnlySpan<Operand> a, ExcelCalculator? active)
    {
        if (active is null || a.Length < 2 || !FormulaEvaluator.TryText(e.ToValue(a[0]), out string nameText, out _))
        {
            return Operand.Missing;
        }

        var document = active.Document;
        string definition;
        if (a[1].Kind == OperandKind.Reference)
        {
            var area = a[1].GetArea(0);
            if (area.Source != active || a[1].AreaCount != 1)
            {
                return Operand.Missing;
            }

            definition = "=" + Absolute(area);
        }
        else
        {
            var value = e.ToValue(a[1]);
            if (value.Kind == ExcelValueKind.Text && value.Text!.StartsWith('='))
            {
                if (!R1C1Formula.TryToA1(value.Text, Runner.ActiveCell, out definition, out _))
                {
                    return Operand.Of(false);
                }
            }
            else
            {
                definition = "=" + (value.Kind == ExcelValueKind.Text ? "\"" + value.Text!.Replace("\"", "\"\"") + "\"" : value.ToString());
            }
        }

        var name = FindName(document, nameText);
        if (name is null)
        {
            name = new ExcelDefinedName(nameText);
            document.Names.Add(name);
        }

        try
        {
            name.SetDefinition(definition, default, document);
        }
        catch (ExcelFormulaSyntaxException)
        {
            return Operand.Of(false);
        }

        Recalculate(active);
        return Operand.Of(true);
    }

    // DELETE.NAME(name): the name is left with no definition, so formulas that use it are #NAME?.
    private Operand DeleteName(FormulaEvaluator e, ReadOnlySpan<Operand> a, ExcelCalculator? active)
    {
        if (active is null || a.Length == 0 || !FormulaEvaluator.TryText(e.ToValue(a[0]), out string nameText, out _))
        {
            return Operand.Missing;
        }

        if (FindName(active.Document, nameText) is not { } name)
        {
            return Operand.Of(false);
        }

        name.Definition = ReadOnlyMemory<byte>.Empty;
        Recalculate(active);
        return Operand.Of(true);
    }

    // CLEAR(3): the selection's formulas and values go, its formats stay.
    private Operand Clear(FormulaEvaluator e, ReadOnlySpan<Operand> a, ExcelCalculator? active)
    {
        if (active is null || a.Length == 0 || !FormulaEvaluator.TryNumber(e.ToValue(a[0]), out double type, out _) || type != 3)
        {
            return Operand.Missing;
        }

        foreach (var range in Runner.Selection)
        {
            for (int row = range.FirstRow; row <= range.LastRow; row++)
            {
                for (int column = range.FirstColumn; column <= range.LastColumn; column++)
                {
                    active.Document.Cells.Find(row, column)?.Clear();
                }
            }
        }

        Recalculate(active);
        return Operand.Of(true);
    }

    private static ExcelDefinedName? FindName(ExcelDocument document, string text)
    {
        foreach (var name in document.Names)
        {
            if (ExcelText.Equal(name.Name, text))
            {
                return name;
            }
        }

        return null;
    }

    private static string Absolute(CellArea area)
    {
        static string Cell(int row, int column)
        {
            string a1 = new ExcelCellAddress(row, column).ToString();
            int digits = a1.IndexOfAny("0123456789".ToCharArray());
            return "$" + a1[..digits] + "$" + a1[digits..];
        }

        return area.IsCell ? Cell(area.FirstRow, area.FirstColumn) : Cell(area.FirstRow, area.FirstColumn) + ":" + Cell(area.LastRow, area.LastColumn);
    }

    // Excel's automatic calculation after a change.
    private static void Recalculate(ExcelCalculator? active) => active?.Recalculate();
}
