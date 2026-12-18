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

    private readonly List<Document> _documents = [];
    private readonly List<ReportRow> _report = [];
    private int _skipped;

    public int Run()
    {
        foreach (string input in options.Inputs)
        {
            Find(input);
        }

        foreach (var document in _documents)
        {
            Load(document);
        }

        if (options.AttachCharts)
        {
            AttachCharts();
        }

        PlanOutputs();
        int converted = 0, failed = 0, issues = 0;
        foreach (var document in _documents)
        {
            if (document.AttachedTo is not null || document.Skipped)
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

        if (options.Report is { } report)
        {
            WriteReport(report);
        }

        output.WriteLine(Summary(converted, failed, issues));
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
                Add(path, Path.GetRelativePath(input, Path.GetDirectoryName(path)!), found: true);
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

            foreach (string path in Directory.EnumerateFiles(folder, name, search).Order(StringComparer.Ordinal))
            {
                Add(path, Path.GetRelativePath(folder, Path.GetDirectoryName(path)!), found: true);
            }

            return;
        }

        if (!File.Exists(input))
        {
            Fail(input, "The file does not exist.");
            return;
        }

        Add(input, ".", found: false);
    }

    private void Add(string path, string subfolder, bool found)
    {
        // A file a folder or a pattern found is skipped when it is hidden; one named on the command line is not.
        if (found && Path.GetFileName(path).StartsWith('.'))
        {
            return;
        }

        string full = Path.GetFullPath(path);
        if (_documents.Exists(document => document.FullPath == full))
        {
            return;
        }

        _documents.Add(new Document(path, full, subfolder, found));
    }

    private void Fail(string input, string error)
        => _documents.Add(new Document(input, Path.GetFullPath(input), ".", found: false) { Error = error });

    // Reads a document. A file a folder or pattern found that is not an Excel 1.x document is skipped.
    private void Load(Document document)
    {
        if (document.Error is not null)
        {
            return;
        }

        byte[] data;
        try
        {
            data = File.ReadAllBytes(document.Path);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            document.Error = e.Message;
            return;
        }

        ushort magic = data.Length >= sizeof(ushort) ? BinaryPrimitives.ReadUInt16BigEndian(data) : (ushort)0;
        try
        {
            switch (magic)
            {
                case ExcelDocument.Magic:
                    document.Sheet = ExcelDocument.Read(data, copyData: false);
                    break;
                case ChartDocument.Magic:
                    document.Chart = ChartDocument.Read(data);
                    break;
                default:
                    document.Error = "It is not an Excel 1.x worksheet, macro sheet or chart.";
                    if (document.Found)
                    {
                        document.Skipped = true;
                    }

                    break;
            }
        }
        catch (ExcelFormatException e)
        {
            document.Error = $"It is damaged: {e.Message}";
        }

        if (document.Skipped)
        {
            _skipped++;
        }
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
                ? document.Subfolder == "." ? outputFolder : Path.Combine(outputFolder, document.Subfolder)
                : Path.GetDirectoryName(document.Path) ?? "";
            document.Output = Path.Combine(folder, document.MacName + extension);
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
        return new ExcelExportLink(LastPathPart(name) + extension, ExcelExportOptions.DefaultSheetName);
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

    private sealed class Document(string path, string fullPath, string subfolder, bool found)
    {
        public string Path { get; } = path;

        public string FullPath { get; } = fullPath;

        public string Subfolder { get; } = subfolder;

        public bool Found { get; } = found;

        public string Display => Path;

        // The name Excel 1.x knew the document by: its file name, less an extension a PC gave it.
        public string MacName
        {
            get
            {
                string name = System.IO.Path.GetFileName(Path);
                string extension = System.IO.Path.GetExtension(name);
                return Array.Exists(DocumentExtensions, e => e.Equals(extension, StringComparison.OrdinalIgnoreCase)) && name.Length > extension.Length
                    ? name[..^extension.Length]
                    : name;
            }
        }

        public ExcelDocument? Sheet { get; set; }

        public ChartDocument? Chart { get; set; }

        public string? Error { get; set; }

        public bool Skipped { get; set; }

        public string? Output { get; set; }

        public Document? AttachedTo { get; set; }

        public List<Document> Charts { get; } = [];

        public List<ExcelExportIssue> Issues { get; } = [];
    }

    private readonly record struct ReportRow(string Document, string Workbook, string Result, string Issue, string Cell, string Name, string Message);
}
