namespace MacExcelReader;

// An argument of a function macro call: the operand, its value as the caller saw it, and whether it was left out.
internal readonly record struct MacroArgument(Operand Raw, ExcelValue Value, bool Missing);

// A function macro being run: its arguments, the next one ARGUMENT takes, the result's type, and where RETURN or GOTO
// leave it.
internal sealed class MacroRun(MacroArgument[] arguments)
{
    public MacroArgument[] Arguments { get; } = arguments;

    public int Next { get; set; }

    public ExcelValueTypes ResultType { get; set; } = FormulaEvaluator.AnyValue;

    // What RETURN gave (a reference keeps its cells on the macro sheet), or HALT.
    public Operand? Returned { get; set; }

    public bool Halted { get; set; }

    // The cell whose formula called the macro (CALLER); none for a macro started as a command.
    public CellArea? Caller { get; init; }

    // For a command macro, the documents, selection and active cell it works on.
    public CommandSession? Session { get; init; }

    public ExcelCellAddress? Jump { get; set; }

    // The FOR and WHILE loops under way, innermost last.
    public List<MacroLoop> Loops { get; } = [];

    // ERROR's setting, which the function macros the run calls share.
    public MacroErrorHandling ErrorHandling { get; set; } = null!;
}

// ERROR's setting for a macro run (docs/Calculation.md, "Error checking"): whether a failed command brings up Excel's
// alert, as it does when the run starts, and the macro ERROR(TRUE, ref) sends a failure to instead.
internal sealed class MacroErrorHandling(MacroRun owner)
{
    public MacroRun Owner { get; } = owner;

    public bool Checking { get; set; } = true;

    public ExcelCellAddress? Macro { get; set; }
}

// A loop under way: the FOR or WHILE cell, and for FOR its counter's name, last value and step, and whether its start and
// step are whole numbers (so the counter is kept as an integer).
internal sealed record MacroLoop(ExcelCellAddress Start, string? Counter, double End, double Step, bool Whole);
