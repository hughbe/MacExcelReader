namespace MacExcelReader;

/// <summary>Which alert Excel brings up when a command in a macro fails with error checking on.</summary>
public enum ExcelMacroErrorKind
{
    /// <summary>"Macro error at cell": the command gave #VALUE!.</summary>
    Failed,

    /// <summary>"Illegal reference argument at": the command gave #REF!, such as SELECT of text naming no cells.</summary>
    IllegalReference,
}

/// <summary>
/// A command that failed as a macro ran with error checking on (docs/Calculation.md, "Error checking"): Excel's alert
/// offers Continue, Halt and Step.
/// </summary>
/// <param name="Cell">The macro sheet's cell whose formula ran the command.</param>
/// <param name="Kind">Which alert Excel brings up.</param>
public readonly record struct ExcelMacroError(ExcelCellAddress Cell, ExcelMacroErrorKind Kind);
