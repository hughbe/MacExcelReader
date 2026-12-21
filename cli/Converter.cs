using System.Buffers.Binary;
using System.Text;
using MacExcelReader.Charts;

namespace MacExcelReader.Cli;

/// <summary>Runs <c>macexcel convert</c>: finds the documents, converts each, and reports what happened.</summary>
internal sealed class Converter(ConvertOptions options, TextWriter output)
{
    // The extensions an Excel 1.x document may have been given on a PC, which the workbook's name leaves out.
    private static readonly string[] DocumentExtensions = [".xls", ".xlm", ".xlc"];

    // At most this many places of one kind of issue are listed for a document; the rest are counted.
    private const int PlacesListed = 5;

    // Containers inside containers are opened to this depth: a disk image in an archive in a MacBinary file is three.
    private const int MaxContainerDepth = 8;

    // The Finder types of Excel 1.x's documents. A file of one of these types that is not a document is reported as
    // damaged rather than skipped.
    private static readonly string[] ExcelFinderTypes =
        [ExcelDocument.WorksheetFinderType, ExcelDocument.MacroSheetFinderType, ChartDocument.FinderType];

    private readonly List<Document> _documents = [];
    private readonly HashSet<string> _read = new(OperatingSystem.IsLinux() ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase);
    private readonly List<ReportRow> _report = [];
    private int _skipped;
    private int _unreadable;

    public int Run()
    {
        foreach (string input in options.Inputs)
        {
            Find(input);
        }

        if (options.AttachCharts)
        {
            AttachCharts();
        }

        PlanOutputs();
        int converted = 0, failed = 0, issues = 0;
        foreach (var document in _documents)
        {
            if (document.AttachedTo is not null)
            {
                continue;
            }

            if (document.Error is null)
            {
                Convert(document);
            }

            if (document.Error is { } error)
            {
                failed++;
                Failed(document, error);
                foreach (var chart in document.Charts)
                {
                    failed++;
                    Failed(chart, $"It was to go into the workbook of {document.Display}, which was not converted.");
                }

                continue;
            }

            converted++;
            issues += document.Issues.Count;
            output.WriteLine($"{document.Display} -> {document.Output}");
            foreach (var chart in document.Charts)
            {
                output.WriteLine($"  with the chart {chart.Display}");
            }

            WriteIssues(document);
        }

        output.WriteLine(Summary(converted, failed, issues));
        if (options.Report is { } report)
        {
            try
            {
                WriteReport(report);
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException)
            {
                output.WriteLine($"The report {report} was not written. {e.Message}");
                return MacExcelCommand.SomeFailed;
            }
        }

        return failed == 0 ? MacExcelCommand.Success : MacExcelCommand.SomeFailed;
    }

    private void Failed(Document document, string error)
    {
        output.WriteLine($"{document.Display}: not converted. {error}");
        _report.Add(new ReportRow(document.Display, "", "Failed", "", "", "", error));
    }

    // Adds the documents an argument names: a file, every file of a folder, or the files a name with * or ? matches.
    private void Find(string input)
    {
        var search = options.Recursive ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        if (Directory.Exists(input))
        {
            foreach (string path in Directory.EnumerateFiles(input, "*", search).Order(StringComparer.Ordinal))
            {
                Load(path, Path.GetRelativePath(input, Path.GetDirectoryName(path)!), found: true);
            }

            return;
        }

        string name = Path.GetFileName(input);
        if (name.AsSpan().IndexOfAny('*', '?') >= 0)
        {
            string folder = Path.GetDirectoryName(input) is { Length: > 0 } directory ? directory : ".";
            if (!Directory.Exists(folder))
            {
                Fail(input, "The folder does not exist.");
                return;
            }

            string[] matches = Directory.GetFiles(folder, name, search);
            if (matches.Length == 0)
            {
                Fail(input, "No file matches it.");
                return;
            }

            foreach (string path in matches.Order(StringComparer.Ordinal))
            {
                Load(path, Path.GetRelativePath(folder, Path.GetDirectoryName(path)!), found: true);
            }

            return;
        }

        if (!File.Exists(input))
        {
            Fail(input, "The file does not exist.");
            return;
        }

        Load(input, ".", found: false);
    }

    private void Fail(string input, string error)
        => _documents.Add(new Document(new Origin(input, Path.GetFullPath(input), ".", Path.GetDirectoryName(input) ?? ""), Path.GetFileName(input)) { Error = error });

    // Reads a file and adds the document it is, or the documents in the disk image, archive or Mac file it is. A file a
    // folder or pattern found that is neither is skipped, and so is one that is hidden.
    private void Load(string path, string subfolder, bool found)
    {
        if (found && Path.GetFileName(path).StartsWith('.') || !_read.Add(Path.GetFullPath(path)))
        {
            return;
        }

        byte[] data;
        try
        {
            data = File.ReadAllBytes(path);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            Fail(path, e.Message);
            return;
        }

        var place = new Origin(path, Path.GetFullPath(path), subfolder, Path.GetDirectoryName(path) ?? "");
        int documents = _documents.Count;
        string name = Path.GetFileName(path);
        if (!Add(data, name, null, place, depth: 0, out var container))
        {
            if (found)
            {
                _skipped++;
            }
            else
            {
                Fail(path, "It is not an Excel 1.x worksheet, macro sheet or chart, or a Mac file, disk image or archive holding one.");
            }
        }
        else if (container is { } kind && _documents.Count == documents)
        {
            // A container with no documents in it is skipped when a folder or pattern found it.
            if (found)
            {
                _skipped++;
            }
            else
            {
                Fail(path, kind == MacContainerKind.AppleDouble
                    ? "It is an AppleDouble file, which holds a file's resource fork and Finder information but not its data. Convert the file it belongs to."
                    : $"It is a {MacContainer.Describe(kind)} that holds no Excel 1.x documents.");
            }
        }
    }

    // Adds the document a file is, or the documents in the container it is, whose kind it gives. Returns false for a
    // file that is neither.
    private bool Add(byte[] data, string name, string? type, Origin place, int depth, out MacContainerKind? container)
    {
        container = null;
        ushort magic = data.Length >= sizeof(ushort) ? BinaryPrimitives.ReadUInt16BigEndian(data) : (ushort)0;
        if (magic is ExcelDocument.Magic or ChartDocument.Magic)
        {
            AddDocument(data, magic, name, place);
            return true;
        }

        if (depth >= MaxContainerDepth || MacContainer.Identify(data, name) is not { } kind)
        {
            if (type is not null && Array.IndexOf(ExcelFinderTypes, type) >= 0)
            {
                _documents.Add(new Document(place, name) { Error = $"Its Finder type is {type}, Excel's, but it is not an Excel 1.x document." });
                return true;
            }

            return false;
        }

        container = kind;

        int before = _documents.Count;
        bool oneFile = MacContainer.HoldsOneFile(kind);
        try
        {
            MacContainer.Open(
                data,
                kind,
                file => Add(file.Data, file.Name.Length > 0 ? file.Name : Path.GetFileNameWithoutExtension(name), file.Type, Inside(place, name, file, oneFile), depth + 1, out _),
                (file, reason) =>
                {
                    if (file.Type is not null && Array.IndexOf(ExcelFinderTypes, file.Type) >= 0)
                    {
                        _documents.Add(new Document(Inside(place, name, file, oneFile), file.Name) { Error = reason });
                    }
                    else
                    {
                        _unreadable++;
                    }
                });
        }
        catch (Exception e) when (e is not OutOfMemoryException)
        {
            string read = _documents.Count > before ? "could not be read to the end" : "could not be read";
            _documents.Add(new Document(place, name) { Error = $"It is a {MacContainer.Describe(kind)} that {read}: {e.Message}" });
        }

        return true;
    }

    // Where a file in a container is. A MacBinary, BinHex or AppleSingle file stands for the one file it holds, so its
    // workbook goes where the container is. A disk image or archive gets a folder of its own, named for it, holding
    // its folders.
    private static Origin Inside(Origin container, string containerName, MacFile file, bool oneFile)
    {
        string name = file.Name.Length > 0 ? file.Name : Path.GetFileNameWithoutExtension(containerName);
        if (oneFile)
        {
            return container with { FullPath = Path.Combine(Path.GetDirectoryName(container.FullPath)!, SafeFileName(name)) };
        }

        string[] folders = [ContentsFolder(containerName), .. file.Folders.Select(SafeFileName)];
        string display = string.Join('/', [container.Display, .. file.Folders, name]);
        return new Origin(
            display,
            Path.Combine([container.FullPath, .. folders, SafeFileName(name)]),
            container.Subfolder == "." ? Path.Combine(folders) : Path.Combine([container.Subfolder, .. folders]),
            Path.Combine([container.Folder, .. folders]));
    }

    // The folder a disk image's or archive's workbooks go in: its name without its extension, or with " contents"
    // added when it has none, so the folder does not take the name of the file beside it.
    private static string ContentsFolder(string containerName)
    {
        string stem = Path.GetFileNameWithoutExtension(containerName);
        return SafeFileName(stem.Length > 0 && stem != containerName ? stem : containerName + " contents");
    }

    // A file or folder's Mac name as a name every system accepts. No Mac name has a colon, which is how macOS gives a /.
    private static string SafeFileName(string name) => ExcelExportOptions.GetFileName(name.Replace(':', '/'));

    private void AddDocument(byte[] data, ushort magic, string name, Origin place)
    {
        var document = new Document(place, name);
        try
        {
            if (magic == ExcelDocument.Magic)
            {
                document.Sheet = ExcelDocument.Read(data, copyData: false);
            }
            else
            {
                document.Chart = ChartDocument.Read(data);
            }
        }
        catch (ExcelFormatException e)
        {
            document.Error = $"It is damaged: {e.Message}";
        }

        _documents.Add(document);
    }

    // Puts each chart whose series all come from one sheet being converted into that sheet's workbook.
    private void AttachCharts()
    {
        foreach (var document in _documents)
        {
            if (document.Chart is not { } chart || document.Error is not null)
            {
                continue;
            }

            string? source = null;
            foreach (var series in chart.Series)
            {
                string name = LastPathPart(series.GetSourceDocument(chart.OpenedVersion));
                if (name.Length == 0)
                {
                    continue;
                }

                if (source is not null && !source.Equals(name, StringComparison.OrdinalIgnoreCase))
                {
                    source = null;
                    break;
                }

                source = name;
            }

            if (source is not null && SheetNamed(source, document) is { } sheet)
            {
                document.AttachedTo = sheet;
                sheet.Charts.Add(document);
            }
        }
    }

    // The sheet being converted that Excel 1.x knew by this name, preferring one in the same folder as `from`. Excel
    // 1.x's names ignore case, as the Mac's file names do.
    private Document? SheetNamed(string name, Document from)
    {
        Document? match = null;
        int matches = 0;
        foreach (var document in _documents)
        {
            if (document.Sheet is null || document.Error is not null || !document.MacName.Equals(name, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            if (Path.GetDirectoryName(document.FullPath) == Path.GetDirectoryName(from.FullPath))
            {
                return document;
            }

            match = document;
            matches++;
        }

        return matches == 1 ? match : null;
    }

    // Names each workbook, and refuses one that would replace its document, another document's workbook, or a file
    // that exists without --overwrite.
    private void PlanOutputs()
    {
        var planned = new Dictionary<string, Document>(OperatingSystem.IsLinux() ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase);
        foreach (var document in _documents)
        {
            if (document.Error is not null || document.AttachedTo is not null)
            {
                continue;
            }

            string extension = options.Xls ? ".xls" : document.Sheet?.Kind == ExcelDocumentKind.MacroSheet ? ".xlsm" : ".xlsx";
            string folder = options.OutputFolder is { } outputFolder
                ? document.Origin.Subfolder == "." ? outputFolder : Path.Combine(outputFolder, document.Origin.Subfolder)
                : document.Origin.Folder;
            document.Output = Path.Combine(folder, ExcelExportOptions.GetFileName(document.MacName) + extension);
            string full = Path.GetFullPath(document.Output);
            if (planned.TryGetValue(full, out var other))
            {
                document.Error = $"Its workbook {document.Output} would replace the one for {other.Display}.";
            }
            else if (planned.Comparer.Equals(full, document.FullPath))
            {
                document.Error = $"Its workbook would replace it. Use --output to write it to another folder.";
            }
            else if (!options.Overwrite && File.Exists(full))
            {
                document.Error = $"{document.Output} already exists. Use --overwrite to replace it.";
            }
            else
            {
                planned.Add(full, document);
            }
        }
    }

    private void Convert(Document document)
    {
        var exportOptions = new ExcelExportOptions
        {
            LinkChartSeries = options.LinkChartSeries,
            LinkTarget = name => LinkTarget(name, document),
        };

        var stream = new MemoryStream();
        IReadOnlyList<ExcelExportIssue> issues;
        try
        {
            if (document.Sheet is { } sheet)
            {
                exportOptions.DocumentName = document.MacName;
                foreach (var chart in document.Charts)
                {
                    exportOptions.Charts.Add(new ExcelExportChart(chart.Chart!, chart.MacName));
                }

                _ = options.Xls ? sheet.ExportXls(stream, out issues, exportOptions) : sheet.ExportXlsx(stream, out issues, exportOptions);
            }
            else
            {
                var chart = document.Chart!;
                _ = options.Xls ? chart.ExportXls(stream, out issues, exportOptions) : chart.ExportXlsx(stream, out issues, exportOptions);
            }
        }
        catch (ExcelFormatException e)
        {
            document.Error = $"It is damaged: {e.Message}";
            return;
        }

        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(document.Output!))!);
            using var file = new FileStream(document.Output!, options.Overwrite ? FileMode.Create : FileMode.CreateNew, FileAccess.Write);
            stream.Position = 0;
            stream.CopyTo(file);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            document.Error = e.Message;
            return;
        }

        document.Issues.AddRange(issues);
    }

    // A link to a document converted in the same run that went to the same folder names its workbook, which has the
    // .xlsm extension for a macro sheet; any other keeps the library's default, the document's name with the format's
    // extension.
    private ExcelExportLink LinkTarget(string name, Document from)
    {
        string fromFolder = Path.GetDirectoryName(Path.GetFullPath(from.Output!))!;
        foreach (var document in _documents)
        {
            if (document.Sheet is not null && document.Error is null && document.Output is not null
                && document.MacName.Equals(LastPathPart(name), StringComparison.OrdinalIgnoreCase)
                && Path.GetDirectoryName(Path.GetFullPath(document.Output)) == fromFolder)
            {
                return new ExcelExportLink(Path.GetFileName(document.Output), ExcelExportOptions.DefaultSheetName);
            }
        }

        string extension = options.Xls ? ".xls" : ".xlsx";
        return new ExcelExportLink(ExcelExportOptions.GetFileName(name) + extension, ExcelExportOptions.DefaultSheetName);
    }

    // Lists a document's issues, a line for each kind with the first few cells or names it happened in.
    private void WriteIssues(Document document)
    {
        if (document.Issues.Count == 0)
        {
            _report.Add(new ReportRow(document.Display, document.Output!, "Converted", "", "", "", ""));
            return;
        }

        foreach (var group in document.Issues.GroupBy(issue => issue.Kind))
        {
            var places = group.Select(Place).Where(place => place.Length > 0).ToList();
            var line = new StringBuilder($"  {Describe(group.Key)}");
            if (places.Count > 0)
            {
                line.Append(": ").AppendJoin(", ", places.Take(PlacesListed));
                if (places.Count > PlacesListed)
                {
                    line.Append($" and {places.Count - PlacesListed} more");
                }
            }

            output.WriteLine(line);
            foreach (var issue in group)
            {
                _report.Add(new ReportRow(document.Display, document.Output!, "Converted", Describe(issue.Kind), issue.Cell?.ToString() ?? "", issue.Name ?? "", ""));
            }
        }
    }

    private static string Place(ExcelExportIssue issue) => issue.Cell?.ToString() ?? issue.Name ?? "";

    // An issue's kind in words: FormulaWrittenAsValue is "Formula written as value".
    private static string Describe(ExcelExportIssueKind kind)
    {
        string name = kind.ToString();
        var text = new StringBuilder(name.Length + 8);
        foreach (char c in name)
        {
            if (char.IsUpper(c) && text.Length > 0)
            {
                text.Append(' ').Append(char.ToLowerInvariant(c));
            }
            else
            {
                text.Append(c);
            }
        }

        return text.ToString();
    }

    private string Summary(int converted, int failed, int issues)
    {
        var text = new StringBuilder($"Converted {converted} {Plural(converted, "document")}");
        int attached = _documents.Count(document => document.AttachedTo is not null);
        if (attached > 0)
        {
            text.Append($" and {attached} {Plural(attached, "chart")} into their sheets' workbooks");
        }

        text.Append($", with {issues} {Plural(issues, "issue")}.");
        if (failed > 0)
        {
            text.Append($" {failed} could not be converted.");
        }

        if (_skipped > 0)
        {
            text.Append(_skipped == 1
                ? " Skipped 1 file that is not an Excel 1.x document."
                : $" Skipped {_skipped} files that are not Excel 1.x documents.");
        }

        if (_unreadable > 0)
        {
            text.Append(_unreadable == 1
                ? " Could not read 1 other file in a disk image or archive."
                : $" Could not read {_unreadable} other files in disk images or archives.");
        }

        return text.ToString();
    }

    private static string Plural(int count, string noun) => count == 1 ? noun : noun + "s";

    private void WriteReport(string path)
    {
        var csv = new StringBuilder("Document,Workbook,Result,Issue,Cell,Name,Message\r\n");
        foreach (var row in _report)
        {
            csv.AppendJoin(',', Csv(row.Document), Csv(row.Workbook), Csv(row.Result), Csv(row.Issue), Csv(row.Cell), Csv(row.Name), Csv(row.Message)).Append("\r\n");
        }

        File.WriteAllText(path, csv.ToString(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
    }

    private static string Csv(string field)
        => field.AsSpan().IndexOfAny(",\"\r\n") >= 0 ? "\"" + field.Replace("\"", "\"\"") + "\"" : field;

    // The last part of an Excel 1.x document name, which can be a Mac path such as Disk:Budget:Expenses.
    private static string LastPathPart(string name) => name[(name.LastIndexOf(':') + 1)..];

    // Where a document came from. Display names it for messages: its path, or a container's path followed by the
    // document's folders and name in it. FullPath identifies it, and its folder is the one other documents are looked
    // for in first; for a document in a container it is a path inside the container's, which does not exist. Subfolder
    // is the folder its workbook goes in under --output, and Folder the one it goes in otherwise.
    private sealed record Origin(string Display, string FullPath, string Subfolder, string Folder);

    private sealed class Document(Origin place, string name)
    {
        public Origin Origin { get; } = place;

        public string FullPath => Origin.FullPath;

        public string Display => Origin.Display;

        // The name Excel 1.x knew the document by: its file name, less an extension a PC gave it.
        // macOS gives a / in a file's name as a colon, which no Mac name has.
        public string MacName
        {
            get
            {
                string extension = Path.GetExtension(name);
                string macName = Array.Exists(DocumentExtensions, e => e.Equals(extension, StringComparison.OrdinalIgnoreCase)) && name.Length > extension.Length
                    ? name[..^extension.Length]
                    : name;
                return macName.Replace(':', '/');
            }
        }

        public ExcelDocument? Sheet { get; set; }

        public ChartDocument? Chart { get; set; }

        public string? Error { get; set; }

        public string? Output { get; set; }

        public Document? AttachedTo { get; set; }

        public List<Document> Charts { get; } = [];

        public List<ExcelExportIssue> Issues { get; } = [];
    }

    private readonly record struct ReportRow(string Document, string Workbook, string Result, string Issue, string Cell, string Name, string Message);
}
