namespace MacExcelReader;

/// <summary>
/// A record Excel's Open could not read, which it reports in its "Can't read record" alert (docs/Import.md): where the
/// record is, and the cell or name it was for when it names one.
/// </summary>
/// <param name="Line">The line of a SYLK file, from 1, that the record starts on, a WKS file's record number, from 1, or 0
/// for a Multiplan document.</param>
/// <param name="Cell">The cell the record was for, or null.</param>
/// <param name="Name">The name the record defined, or null.</param>
public sealed record ExcelImportError(int Line, ExcelCellAddress? Cell, string? Name);
