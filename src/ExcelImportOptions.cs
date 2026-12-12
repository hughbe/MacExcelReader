namespace MacExcelReader;

/// <summary>
/// How the importers, such as <see cref="ExcelDocument.ImportText(ReadOnlySpan{byte}, ExcelImportOptions?)"/>, read a
/// file in another format as Excel's Open does (docs/Import.md).
/// </summary>
public sealed class ExcelImportOptions
{
    /// <summary>Gets the Excel release whose reader to follow. The default is Excel 1.00.</summary>
    public ExcelVersion Version { get; init; } = ExcelVersion.Excel100;

    /// <summary>
    /// Gets whether formulas in a text file are read in the R1C1 style, as Excel reads them while the workspace shows
    /// R1C1 references. The default is the A1 style.
    /// </summary>
    public bool R1C1References { get; init; }

    /// <summary>
    /// Gets the clock whose year a date given without one falls in (docs/Calculation.md, "Text and conversion"). The
    /// default is the system clock.
    /// </summary>
    public TimeProvider TimeProvider { get; init; } = TimeProvider.System;

    internal static ExcelImportOptions Default { get; } = new();
}
