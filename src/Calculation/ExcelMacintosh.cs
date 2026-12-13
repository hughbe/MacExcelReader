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
    /// Gets or sets the start of the print record the current printer driver gives by default (PrintDefault), which a
    /// page setup Excel makes itself starts from; <see langword="null"/> for the ImageWriter driver of Excel 1.00's
    /// System, whose record is version 2 (the System of Excel 1.04's disk, which the test harness runs 1.5 under, gives
    /// version 3).
    /// </summary>
    public byte[]? DefaultPrintRecord { get; set; }

    /// <summary>
    /// Gets or sets the folder a document is in, given the name its window has, for GET.DOCUMENT(2): <c>Test</c> for a
    /// document on the disk named Test. Null, or null for a document, when it is not known.
    /// </summary>
    public Func<string, string?>? DocumentFolder { get; set; }

    /// <summary>
    /// Gets or sets what the File Manager finds in a folder, for FILES: given the folder's path as Excel passes it,
    /// relative to the current folder (empty for the current folder itself, <c>Test:</c> for the disk named Test,
    /// <c>:Old:</c> for the folder Old in the current one, <c>::</c> for the one above), what is in it in the File
    /// Manager's order: a flat (MFS) disk's files in the order they were put on it, an HFS folder's by name. Null for
    /// a folder there is none of.
    /// </summary>
    public Func<string, IReadOnlyList<MacFolderItem>?>? ListFolder { get; set; }

    /// <summary>
    /// Gets or sets the current folder, the one the Open dialog starts in, for DIRECTORY: given a path relative to it
    /// (<c>Test:</c>, <c>:</c>, <c>:Old</c>), makes the folder it names current; given null, leaves it. Either way
    /// returns the current folder's path, its disk's and folders' names joined by colons (<c>Test</c>,
    /// <c>Test:Old</c>), or null when the path names no folder.
    /// </summary>
    public Func<string?, string?>? CurrentFolder { get; set; }
}

/// <summary>
/// A file or folder in a folder, as the File Manager reports it (<see cref="ExcelMacintosh.ListFolder"/>).
/// </summary>
/// <param name="Name">Its name.</param>
/// <param name="IsFolder">Whether it is a folder.</param>
/// <param name="IsInvisible">Whether the Finder hides it (its Finder flags' invisible bit).</param>
public readonly record struct MacFolderItem(string Name, bool IsFolder = false, bool IsInvisible = false);
