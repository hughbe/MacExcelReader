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
    /// path as a file name (<see cref="GetFileName"/>) with the exported format's extension (<c>Expenses.xlsx</c>) and
    /// <see cref="DefaultSheetName"/>, which is right when each document of a folder is exported under that name with the
    /// default options.
    /// </summary>
    public Func<string, ExcelExportLink>? LinkTarget { get; set; }

    /// <summary>
    /// Gets the name to give a document's workbook, without an extension: the last part of the document's name as Excel
    /// 1.x stored it, which may be a Mac path, as a file name Windows, macOS and Linux all accept. The characters
    /// Windows refuses, <c>/</c> among them, become underscores, and so do the points and spaces it drops from the end of
    /// a name; a name Windows keeps for a device (<c>AUX</c>) gets an underscore in front.
    /// </summary>
    /// <param name="documentName">The document's name or Mac path, such as <c>Disk:Budget:Sales 1/2</c>.</param>
    public static string GetFileName(string documentName)
    {
        ArgumentNullException.ThrowIfNull(documentName);
        var name = documentName.AsSpan(documentName.LastIndexOf(':') + 1);
        if (name.IsEmpty)
        {
            return "_";
        }

        var safe = name.ToArray();
        for (int i = 0; i < safe.Length; i++)
        {
            if (safe[i] is < ' ' or '<' or '>' or '"' or '/' or '\\' or '|' or '?' or '*')
            {
                safe[i] = '_';
            }
        }

        for (int i = safe.Length - 1; i >= 0 && safe[i] is '.' or ' '; i--)
        {
            safe[i] = '_';
        }

        string text = new(safe);
        return IsDeviceName(text) ? "_" + text : text;
    }

    // The names Windows keeps for devices, with any extension: CON, PRN, AUX, NUL, COM0-9 and LPT0-9.
    private static bool IsDeviceName(string name)
    {
        int point = name.IndexOf('.');
        var stem = (point < 0 ? name : name.AsSpan(0, point)).TrimEnd(' ');
        foreach (string device in (ReadOnlySpan<string>)["CON", "PRN", "AUX", "NUL"])
        {
            if (stem.Equals(device, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return stem.Length == 4 && char.IsAsciiDigit(stem[3])
            && (stem.StartsWith("COM", StringComparison.OrdinalIgnoreCase) || stem.StartsWith("LPT", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>
    /// Gets or sets the language the document was written in, which says which names are Excel's built-in ones
    /// (<c>Zone_d_impression</c> in the French Excel 1.01 is the print area). Null is English.
    /// </summary>
    public ExcelLanguage? Language { get; set; }

    /// <summary>
    /// Gets the charts to add to the workbook, each as a chart sheet after the document's sheet. A series whose source
    /// document is <see cref="DocumentName"/> refers to the workbook's sheet; one from another document refers to the
    /// workbook <see cref="LinkTarget"/> gives for it. <see cref="Charts.ChartDocument.ExportXlsx(Stream, ExcelExportOptions?)"/>
    /// writes a chart on its own.
    /// </summary>
    public IList<ExcelExportChart> Charts { get; } = [];

    /// <summary>
    /// Gets or sets the name the document has in Excel 1.x, as a chart's series names its source document
    /// (<c>Sales</c>), so that the series of <see cref="Charts"/> from it refer to the workbook's sheet.
    /// </summary>
    public string? DocumentName { get; set; }

    /// <summary>
    /// Gets or sets whether a chart's series from another document refer to its cells in the workbook
    /// <see cref="LinkTarget"/> gives (the default), or hold only their values. Excel draws a linked series from the
    /// values the workbook keeps and offers to update them; LibreOffice and Numbers draw nothing for a series whose
    /// cells are in another workbook, so set this to false for them. Series from <see cref="DocumentName"/> always
    /// refer to the workbook's own sheet.
    /// </summary>
    public bool LinkChartSeries { get; set; } = true;
}

/// <summary>A chart to add to a workbook as a chart sheet.</summary>
/// <param name="Chart">The chart.</param>
/// <param name="Name">The name of its chart sheet; characters a sheet name cannot hold become underscores, and the name
/// is cut to 31 characters.</param>
public readonly record struct ExcelExportChart(Charts.ChartDocument Chart, string Name);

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

    /// <summary>A name was renamed because the format reads it as something else, such as a cell (<c>TAX1</c>), or
    /// because it holds a character a name cannot (<c>net pay</c>, which a SYLK file can define), which became an
    /// underscore.</summary>
    NameRenamed,

    /// <summary>A cell past the format's last row or column was left out, as column 257 of an imported text file is in
    /// .xls.</summary>
    CellLeftOut,

    /// <summary>A table whose record holds no input cells, as in a damaged file, was written as its values.</summary>
    TableWrittenAsValues,

    /// <summary>
    /// An error code Excel does not define, which only a damaged import leaves, was written as the text Excel shows for
    /// it (<c>#ERR2</c>).
    /// </summary>
    ErrorWrittenAsText,

    /// <summary>
    /// A chart's overlay was left out because one of the two charts is a pie, which has no axes to share a plot area
    /// with another chart.
    /// </summary>
    ChartOverlayLeftOut,

    /// <summary>
    /// A chart's free text or arrow was left out because the chart has never been drawn, so its place is not known.
    /// The xlsx and .xls exports both report it.
    /// </summary>
    ChartTextLeftOut,
}
