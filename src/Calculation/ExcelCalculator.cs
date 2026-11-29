namespace MacExcelReader;

/// <summary>
/// Calculates a worksheet's formulas as Excel 1.x does (docs/Calculation.md): the operators give exactly the IEEE
/// double result, a result outside the normal double range is #NUM! or 0, and each function follows Excel's own rules.
/// </summary>
/// <remarks>
/// A formula the calculator cannot work out (one that refers to another document, an array formula or table, or a
/// function it does not implement yet) keeps the result Excel saved, and <see cref="TryEvaluate(ExcelCellAddress, out ExcelValue)"/> says so.
/// </remarks>
public sealed class ExcelCalculator
{
    private readonly ExcelDocument _document;
    private readonly Dictionary<int, ExcelValue> _results = [];
    private readonly HashSet<int> _inProgress = [];
    private readonly List<FormulaEvaluator> _evaluators = [];
    private int _depth;
    private bool _recalculating;

    /// <summary>Creates a calculator for a document.</summary>
    /// <param name="document">The worksheet whose formulas to calculate.</param>
    /// <param name="version">The release whose rules to follow.</param>
    public ExcelCalculator(ExcelDocument document, ExcelVersion version = ExcelVersion.Excel100)
    {
        ArgumentNullException.ThrowIfNull(document);
        _document = document;
        Version = version;
    }

    /// <summary>Gets the release whose rules the calculator follows.</summary>
    public ExcelVersion Version { get; }

    /// <summary>Gets the document the calculator works on.</summary>
    public ExcelDocument Document => _document;

    /// <summary>
    /// Works out the formula in a cell from the values the cells it refers to hold now, without changing anything.
    /// </summary>
    /// <param name="cell">The cell holding the formula.</param>
    /// <param name="value">The formula's result.</param>
    /// <returns>Whether the calculator could work it out; false for a cell with no formula, or a formula it does not
    /// handle, which keeps its saved result.</returns>
    public bool TryEvaluate(ExcelCellAddress cell, out ExcelValue value)
    {
        value = default;
        return _document.Cells.Find(cell)?.Formula is { } formula && TryEvaluate(formula, cell, out value);
    }

    /// <summary>
    /// Works out a formula as if it were in a cell, from the values the cells it refers to hold now.
    /// </summary>
    /// <returns>Whether the calculator could work it out.</returns>
    public bool TryEvaluate(ExcelFormula formula, ExcelCellAddress cell, out ExcelValue value)
    {
        ArgumentNullException.ThrowIfNull(formula);
        return TryEvaluate(formula, cell, RecordContext.None, out value);
    }

    // A formula worked out with its relative rows taken in a record's row (a database function's computed criterion).
    internal bool TryEvaluate(ExcelFormula formula, ExcelCellAddress cell, RecordContext record, out ExcelValue value)
    {
        // One evaluator for each formula being worked out at once: a formula that refers to another formula works that
        // one out first, on the next.
        if (_depth == _evaluators.Count)
        {
            _evaluators.Add(new FormulaEvaluator(this));
        }

        _depth++;
        try
        {
            return _evaluators[_depth - 1].TryEvaluate(formula, cell, record, out value);
        }
        finally
        {
            _depth--;
        }
    }

    /// <summary>
    /// Recalculates every formula in the document, each after the cells it depends on, and stores the results as
    /// Excel does. A formula in a circular reference keeps the result it had, as Excel's does with iteration off.
    /// </summary>
    /// <returns>The number of formulas recalculated; the others kept their saved results.</returns>
    public int Recalculate()
    {
        _results.Clear();
        _inProgress.Clear();
        _recalculating = true;
        int count = 0;
        try
        {
            foreach (var cell in _document.Cells.NonEmptyCells)
            {
                var address = new ExcelCellAddress(cell.Row, cell.Column);
                if (_document.Cells[cell.Row, cell.Column].Formula is not null && Compute(address, out _))
                {
                    count++;
                }
            }

            foreach (var (key, value) in _results)
            {
                var cell = _document.Cells[key >> 8, key & 0xFF];
                if (cell.Formula is { } formula)
                {
                    formula.SetResult(value);
                    cell.SetFormula(formula);
                }
            }
        }
        finally
        {
            _recalculating = false;
        }

        return count;
    }

    // The value a cell holds for a formula that refers to it: during a recalculation a formula's new result, worked out
    // first if need be; otherwise what the cell holds.
    internal ExcelValue GetCellValue(int row, int column)
    {
        var cell = _document.Cells.Find(row, column);
        if (cell is null)
        {
            return ExcelValue.Empty;
        }

        if (_recalculating && cell.Formula is not null)
        {
            var address = new ExcelCellAddress(row, column);
            if (_results.TryGetValue(Key(address), out var computed))
            {
                return computed;
            }

            if (Compute(address, out var value))
            {
                return value;
            }
        }

        return cell.Value;
    }

    private bool Compute(ExcelCellAddress address, out ExcelValue value)
    {
        int key = Key(address);
        if (_results.TryGetValue(key, out value))
        {
            return true;
        }

        var cell = _document.Cells[address.Row, address.Column];
        if (!_inProgress.Add(key))
        {
            // A circular reference: Excel leaves the cells in the loop as they were.
            value = cell.Value;
            return false;
        }

        try
        {
            if (cell.Formula is { } formula && TryEvaluate(formula, address, out value))
            {
                _results[key] = value;
                return true;
            }

            value = cell.Value;
            return false;
        }
        finally
        {
            _inProgress.Remove(key);
        }
    }

    private static int Key(ExcelCellAddress address) => (address.Row << 8) | address.Column;
}
