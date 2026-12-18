namespace MacExcelReader;

/// <summary>
/// Options for <see cref="ExcelDocument.ExportXlsx(Stream, ExcelExportOptions?)"/> and
/// <see cref="ExcelDocument.ExportXls(Stream, ExcelExportOptions?)"/>, which write an Excel 1.x document as a
/// workbook of one sheet.
/// </summary>
public sealed class ExcelExportOptions
{
    /// <summary>The name of the default sheet: <c>Sheet1</c>.</summary>
    public const string DefaultSheetName = "Sheet1";

    /// <summary>
    /// Gets or sets the name of the workbook's sheet. Characters a sheet name cannot hold (<c>: \ / ? * [ ]</c>) become
    /// underscores, and a name is cut to 31 characters. Null or empty gives <see cref="DefaultSheetName"/>.
    /// </summary>
    public string? SheetName { get; set; }

    /// <summary>
    /// Gets or sets how a formula's link to another Excel 1.x document becomes a link to another workbook: given the
    /// document's name as Excel stored it (a name or a Mac path such as <c>Disk:Budget:Expenses</c>), the path of
    /// the workbook the document was exported to and the name of its sheet. The default takes the last part of the
    /// path with the exported format's extension (<c>Expenses.xlsx</c>) and <see cref="DefaultSheetName"/>, which is
    /// right when each document of a folder is exported with the default options.
    /// </summary>
    public Func<string, ExcelExportLink>? LinkTarget { get; set; }

    /// <summary>
    /// Gets or sets the language the document was written in, which says which names are Excel's built-in ones
    /// (<c>Zone_d_impression</c> in the French Excel 1.01 is the print area). Null is English.
    /// </summary>
    public ExcelLanguage? Language { get; set; }
}

/// <summary>Where a linked Excel 1.x document went: the workbook's path and the name of its sheet.</summary>
/// <param name="Workbook">The path of the workbook, as the link stores it.</param>
/// <param name="Sheet">The name of the workbook's sheet.</param>
public readonly record struct ExcelExportLink(string Workbook, string Sheet);

/// <summary>Something an export could not carry over as it is.</summary>
/// <param name="Kind">What was lost.</param>
/// <param name="Cell">The cell it was in, or null for a name.</param>
/// <param name="Name">The defined name it was in, or null for a cell.</param>
public readonly record struct ExcelExportIssue(ExcelExportIssueKind Kind, ExcelCellAddress? Cell, string? Name);

/// <summary>The kinds of <see cref="ExcelExportIssue"/>.</summary>
public enum ExcelExportIssueKind
{
    /// <summary>A formula the format cannot express was written as its current value.</summary>
    FormulaWrittenAsValue,

    /// <summary>A name the format cannot express was left out.</summary>
    NameLeftOut,

    /// <summary>A name was renamed because the format reads it as something else, such as a cell (<c>TAX1</c>).</summary>
    NameRenamed,

    /// <summary>A table whose record holds no input cells, as in a damaged file, was written as its values.</summary>
    TableWrittenAsValues,

    /// <summary>
    /// An error code Excel does not define, which only a damaged import leaves, was written as the text Excel shows for
    /// it (<c>#ERR2</c>).
    /// </summary>
    ErrorWrittenAsText,
}
