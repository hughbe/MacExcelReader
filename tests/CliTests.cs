using System.IO.Compression;
using MacExcelReader.Cli;

namespace MacExcelReader.Tests;

/// <summary>Tests of the <c>macexcel</c> command-line tool, run in process on copies of samples.</summary>
public sealed class CliTests : IDisposable
{
    private readonly string _folder = Directory.CreateTempSubdirectory("macexcel-").FullName;

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    private string Input => Path.Combine(_folder, "in");

    private string Output => Path.Combine(_folder, "out");

    // Copies samples into the input folder, under their own names.
    private void Copy(params string[] samples)
    {
        Directory.CreateDirectory(Input);
        foreach (string sample in samples)
        {
            File.Copy(TestData.SamplePath(sample), Path.Combine(Input, Path.GetFileName(sample)));
        }
    }

    private static (int ExitCode, string Output, string Error) Run(params string[] args)
    {
        var output = new StringWriter();
        var error = new StringWriter();
        int exitCode = MacExcelCommand.Run(args, output, error);
        return (exitCode, output.ToString(), error.ToString());
    }

    private static List<string> Entries(string workbook)
    {
        using var zip = ZipFile.OpenRead(workbook);
        return zip.Entries.Select(entry => entry.FullName).ToList();
    }

    [Fact]
    public void Convert_Folder_WritesAWorkbookForEachDocumentAndSkipsOtherFiles()
    {
        Copy("Excel 1.00/CLOCK.WS", "Excel 1.00/CLOCK.MS", "Excel 1.00/CLOCK.CH");
        File.WriteAllText(Path.Combine(Input, "notes.txt"), "Not a sheet.");

        var (exitCode, output, _) = Run("convert", Input, "--output", Output);

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.Equal(["CLOCK.CH.xlsx", "CLOCK.MS.xlsm", "CLOCK.WS.xlsx"], Directory.GetFiles(Output).Select(Path.GetFileName).Order(StringComparer.Ordinal));
        Assert.Contains("xl/chartsheets/sheet1.xml", Entries(Path.Combine(Output, "CLOCK.CH.xlsx")));
        Assert.Contains("Skipped 1 file that is not an Excel 1.x document.", output);
    }

    [Fact]
    public void Convert_AttachCharts_PutsAChartIntoItsSheetsWorkbook()
    {
        Copy("Excel 1.00/CLOCK.WS", "Excel 1.00/CLOCK.CH");

        var (exitCode, output, _) = Run("convert", Input, "-o", Output, "--attach-charts");

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.Equal(["CLOCK.WS.xlsx"], Directory.GetFiles(Output).Select(Path.GetFileName));
        var entries = Entries(Path.Combine(Output, "CLOCK.WS.xlsx"));
        Assert.Contains("xl/worksheets/sheet1.xml", entries);
        Assert.Contains("xl/chartsheets/sheet1.xml", entries);
        Assert.Contains("1 chart into their sheets' workbooks", output);
    }

    [Fact]
    public void Convert_Xls_WritesExcel97Workbooks()
    {
        Copy("Excel 1.00/CLOCK.WS");

        var (exitCode, _, _) = Run("convert", Path.Combine(Input, "CLOCK.WS"), "--format=xls", "-o", Output);

        Assert.Equal(MacExcelCommand.Success, exitCode);
        byte[] header = File.ReadAllBytes(Path.Combine(Output, "CLOCK.WS.xls"))[..8];
        Assert.Equal<byte>([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1], header);
    }

    [Fact]
    public void Convert_Pattern_ConvertsTheMatchingFiles()
    {
        Copy("Excel 1.00/CLOCK.WS", "Excel 1.00/CLOCK.MS", "Excel 1.00/Calc 1");

        var (exitCode, _, _) = Run("convert", Path.Combine(Input, "CLOCK.*"), "-o", Output);

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.Equal(["CLOCK.MS.xlsm", "CLOCK.WS.xlsx"], Directory.GetFiles(Output).Select(Path.GetFileName).Order(StringComparer.Ordinal));
    }

    [Fact]
    public void Convert_Recursive_KeepsTheSubfolders()
    {
        Copy("Excel 1.00/CLOCK.WS");
        Directory.CreateDirectory(Path.Combine(Input, "Sub"));
        File.Copy(TestData.SamplePath("Excel 1.00/Calc 1"), Path.Combine(Input, "Sub", "Calc 1"));

        var (exitCode, _, _) = Run("convert", Input, "-r", "-o", Output);

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.True(File.Exists(Path.Combine(Output, "CLOCK.WS.xlsx")));
        Assert.True(File.Exists(Path.Combine(Output, "Sub", "Calc 1.xlsx")));
    }

    [Fact]
    public void Convert_ExistingWorkbook_IsKeptWithoutOverwrite()
    {
        Copy("Excel 1.00/CLOCK.WS");
        Directory.CreateDirectory(Output);
        string workbook = Path.Combine(Output, "CLOCK.WS.xlsx");
        File.WriteAllText(workbook, "Keep me.");

        var (exitCode, output, _) = Run("convert", Input, "-o", Output);
        Assert.Equal(MacExcelCommand.SomeFailed, exitCode);
        Assert.Equal("Keep me.", File.ReadAllText(workbook));
        Assert.Contains("Use --overwrite", output);

        (exitCode, _, _) = Run("convert", Input, "-o", Output, "--overwrite");
        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.Contains("xl/workbook.xml", Entries(workbook));
    }

    [Fact]
    public void Convert_DocumentWithAPcExtension_IsNotReplaced()
    {
        Directory.CreateDirectory(Input);
        string document = Path.Combine(Input, "Clock.xls");
        File.Copy(TestData.SamplePath("Excel 1.00/CLOCK.WS"), document);
        byte[] before = File.ReadAllBytes(document);

        var (exitCode, output, _) = Run("convert", document, "-f", "xls");

        Assert.Equal(MacExcelCommand.SomeFailed, exitCode);
        Assert.Equal(before, File.ReadAllBytes(document));
        Assert.Contains("Use --output", output);

        (exitCode, _, _) = Run("convert", document);
        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.True(File.Exists(Path.Combine(Input, "Clock.xlsx")));
    }

    [Fact]
    public void Convert_DamagedDocument_IsReportedAndTheRestConverted()
    {
        Copy("Excel 1.00/CLOCK.WS");
        byte[] damaged = File.ReadAllBytes(TestData.SamplePath("Excel 1.00/Calc 1"))[..40];
        File.WriteAllBytes(Path.Combine(Input, "Damaged"), damaged);
        string report = Path.Combine(_folder, "report.csv");

        var (exitCode, output, _) = Run("convert", Input, "-o", Output, "--report", report);

        Assert.Equal(MacExcelCommand.SomeFailed, exitCode);
        Assert.True(File.Exists(Path.Combine(Output, "CLOCK.WS.xlsx")));
        Assert.Contains("Damaged: not converted. It is damaged:", output);
        var rows = File.ReadAllLines(report);
        Assert.Equal("Document,Workbook,Result,Issue,Cell,Name,Message", rows[0].TrimStart('\uFEFF'));
        Assert.Contains(rows, row => row.Contains("Damaged") && row.Contains(",Failed,"));
        Assert.Contains(rows, row => row.Contains("CLOCK.WS") && row.Contains(",Converted,"));
    }

    [Fact]
    public void Convert_Issues_AreListedByKind()
    {
        // The first sample with a formula that .xlsx cannot hold.
        string sample = TestData.AllSamples().First(path =>
        {
            byte[] data = File.ReadAllBytes(TestData.SamplePath(path));
            if (data[0] != 0x53)
            {
                return false;
            }

            ExcelDocument.Read(data).ExportXlsx(new MemoryStream(), out var issues);
            return issues.Any(issue => issue.Kind == ExcelExportIssueKind.FormulaWrittenAsValue);
        });
        Copy(sample);

        var (exitCode, output, _) = Run("convert", Input, "-o", Output);

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.Contains("  Formula written as value", output);
    }

    [Theory]
    [InlineData("convert", "--format", "csv", "x")]
    [InlineData("convert", "--unknown", "x")]
    [InlineData("convert", "--output")]
    [InlineData("convert")]
    [InlineData("translate", "x")]
    public void Run_WrongCommandLine_IsAUsageError(params string[] args)
    {
        var (exitCode, _, error) = Run(args);

        Assert.Equal(MacExcelCommand.UsageError, exitCode);
        Assert.StartsWith("macexcel", error);
    }

    [Fact]
    public void Run_Help_ShowsTheUsage()
    {
        var (exitCode, output, _) = Run("--help");

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.StartsWith("Usage: macexcel convert", output);
    }

    [Fact]
    public void Convert_ReportThatCannotBeWritten_Fails()
    {
        Copy("Excel 1.00/CLOCK.WS");
        var (exitCode, output, _) = Run("convert", Input, "-o", Output, "--report", Path.Combine(_folder, "missing", "report.csv"));
        Assert.Equal(MacExcelCommand.SomeFailed, exitCode);
        Assert.Contains("was not written", output);
        Assert.True(File.Exists(Path.Combine(Output, "CLOCK.WS.xlsx")));
    }

    [Fact]
    public void Convert_PatternMatchingNothing_Fails()
    {
        Copy("Excel 1.00/CLOCK.WS");
        var (exitCode, output, _) = Run("convert", Path.Combine(Input, "*.xyz"));
        Assert.Equal(MacExcelCommand.SomeFailed, exitCode);
        Assert.Contains("No file matches it.", output);
    }
}
