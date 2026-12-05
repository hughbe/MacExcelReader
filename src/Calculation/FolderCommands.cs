namespace MacExcelReader;

/// <summary>
/// Excel 1.5's FILES and DIRECTORY (docs/Calculation.md, "Files and folders"; `Files And Folders`), which ask the
/// File Manager through <see cref="ExcelMacintosh.ListFolder"/> and <see cref="ExcelMacintosh.CurrentFolder"/>.
/// </summary>
internal sealed partial class CommandSession
{
    /// <summary>The pattern FILES takes with none given, or empty text: every file.</summary>
    private const string EveryFile = "*";

    /// <summary>
    /// FILES(path) (68.16, 68.1c in 1.5): the names of the files in the folder the path names, as one row in the File
    /// Manager's order, that match the pattern after its last colon (<c>Test:F*</c>), all of each name, with <c>?</c>
    /// and <c>*</c> as wildcards and case ignored. Folders and invisible files are left out; a second argument is
    /// read and ignored. #N/A for none, a folder there is none of, or nothing after the last colon (<c>Test:</c>).
    /// </summary>
    private Operand Files(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (pathArgument, _) = arguments;
        if (Runner.Mac.ListFolder is not { } listFolder)
        {
            return Operand.Missing;
        }

        string path = EveryFile;
        if (pathArgument.IsGiven())
        {
            if (!FormulaEvaluator.TryText(e.ToValue(pathArgument), out string text, out _))
            {
                return Operand.Of(ExcelError.Value);
            }

            if (text.Length > 0)
            {
                path = text;
            }
        }

        // The folder is what comes before the last colon, with the colon; the pattern what comes after.
        int colon = path.LastIndexOf(':');
        var (folder, pattern) = colon < 0 ? ("", path) : (path[..(colon + 1)], path[(colon + 1)..]);
        var names = new List<string>();
        foreach (var item in listFolder(folder) ?? [])
        {
            if (!item.IsFolder && !item.IsInvisible && WorksheetFunctions.WildcardMatch(item.Name, pattern, prefix: false))
            {
                names.Add(item.Name);
            }
        }

        return names.Count == 0 ? Operand.Of(ExcelError.NotAvailable) : Operand.Of(Row([.. names]));
    }

    /// <summary>
    /// DIRECTORY(path) (68.1d in 1.5): makes the folder the path names, relative to the current one, current, and gives
    /// the current folder's path (<c>Test</c>). #VALUE! for empty text or a path that names no folder.
    /// </summary>
    private Operand Directory(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (pathArgument, _) = arguments;
        if (Runner.Mac.CurrentFolder is not { } currentFolder)
        {
            return Operand.Missing;
        }

        string? path = null;
        if (pathArgument.IsGiven())
        {
            if (!FormulaEvaluator.TryText(e.ToValue(pathArgument), out path, out _) || path.Length == 0)
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        return currentFolder(path) is { } current ? Operand.Of(current) : Operand.Of(ExcelError.Value);
    }
}
