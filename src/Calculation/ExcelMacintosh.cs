namespace MacExcelReader;

/// <summary>
/// What Excel knows of the Macintosh it runs on, which a macro asks for with GET.WORKSPACE and GET.DOCUMENT
/// (docs/Calculation.md). A fact left null is not carried out: <see cref="ExcelMacroRunner.Run(string)"/> returns
/// false at a macro that asks for it.
/// </summary>
public sealed class ExcelMacintosh
{
    /// <summary>
    /// Gets or sets the screen's width as GET.WORKSPACE(13) reports it: 512 on a Mac Plus.
    /// </summary>
    public int? ScreenWidth { get; set; }

    /// <summary>
    /// Gets or sets the screen's height as GET.WORKSPACE(14) reports it: 305 on a Mac Plus's 342-pixel screen.
    /// </summary>
    public int? ScreenHeight { get; set; }

    /// <summary>Gets or sets the free memory in kilobytes, GET.WORKSPACE(16).</summary>
    public int? FreeMemory { get; set; }

    /// <summary>Gets or sets the memory Excel has in all, in kilobytes, GET.WORKSPACE(17).</summary>
    public int? TotalMemory { get; set; }

    /// <summary>Gets or sets whether a maths coprocessor is fitted, GET.WORKSPACE(18).</summary>
    public bool? Coprocessor { get; set; }

    /// <summary>
    /// Gets or sets the folder a document is in, given the name its window has, for GET.DOCUMENT(2): <c>Test</c> for a
    /// document on the disk named Test. Null, or null for a document, when it is not known.
    /// </summary>
    public Func<string, string?>? DocumentFolder { get; set; }
}
