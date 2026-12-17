namespace MacExcelReader.Tests;

public class MacroSweepTests
{
    private static string DifferencesFile => Path.Combine(AppContext.BaseDirectory, "Data", "macro-differences.txt");

    [Theory]
    [InlineData("1.00", "Macro Sweep", 2000)]
    [InlineData("1.5", "Macro Sweep", 2000)]
    [InlineData("1.00", "Macro Fuzz", 2000)]
    [InlineData("1.5", "Macro Fuzz", 2000)]
    [InlineData("1.00", "Macro Probes", 1000)]
    [InlineData("1.5", "Macro Probes", 1000)]
    [InlineData("1.00", "Chart Sweep", 1000)]
    [InlineData("1.5", "Chart Sweep", 1200)]
    [InlineData("1.00", "Gallery Probe", 80)]
    [InlineData("1.5", "Gallery Probe", 80)]
    [InlineData("1.00", "Gallery Two", 100)]
    [InlineData("1.5", "Gallery Two", 100)]
    [InlineData("1.00", "Gallery Three", 70)]
    [InlineData("1.5", "Gallery Three", 70)]
    public void EveryMacroSweepCell_IsWhatExcelGaveOrAKnownDifference(string release, string sweep, int least)
    {
        // Excel ran each Macro Sweep sheet's Go (built from tests/Data/macro-sweep-<release>.txt by dumper calc-sweep
        // --macros): a new worksheet filled with the sweep's values, then every macro command and macro-sheet function
        // with each argument given each value in turn, and saved the macro sheet with each formula's result. The Macro
        // Fuzz sheets (tests/Data/macro-fuzz-*.txt, calc-sweep --macros --random) run random commands one after another
        // instead, and the Macro Probes sheets the commands the fuzz found the runner wrong on, each named for what it
        // probes (`Array Entry`, `Frozen Scroll`). The Chart Sweep sheets (calc-sweep --macros --charts) run the chart
        // commands with a chart of the new worksheet in front and save it beside them as Chart NN saved, and the Gallery
        // sheets probe the commands the chart sweep found the runner wrong on. The runner runs Go again on the same sheet and must leave every result as Excel saved it, a number to
        // the bit, but for those tests/Data/macro-differences.txt lists. A line there whose reason starts "stops" is a
        // command the runner does not carry out: the run must stop at that cell, and the cells below it in the column go
        // unchecked.
        var version = release == "1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        string folder = Path.Combine(AppContext.BaseDirectory, "Samples", "Excel " + release, sweep);
        var lines = File.ReadLines(DifferencesFile).Where(l => !l.StartsWith('#') && l.StartsWith($"Excel {release}/{sweep}/", StringComparison.Ordinal))
            .Select(l => l.Split('\t')).ToList();
        var known = lines.Where(fields => !fields[2].StartsWith("stops", StringComparison.Ordinal)).Select(fields => fields[0] + "\t" + fields[1]).ToHashSet();
        var stops = lines.Where(fields => fields[2].StartsWith("stops", StringComparison.Ordinal))
            .ToDictionary(fields => fields[0], fields => ExcelCellAddress.Parse(fields[1]));
        var differ = new List<string>();
        var details = new Dictionary<string, string>();
        int same = 0;
        foreach (string path in Directory.EnumerateFiles(folder).Order(StringComparer.Ordinal))
        {
            // A chart a Chart Sweep or Gallery sheet saved is compared by EveryChartSweepChart_HasExcelsSettings.
            if (IsSweepChart(sweep, path))
            {
                continue;
            }

            string sample = $"Excel {release}/{sweep}/{Path.GetFileName(path)}";
            bool stopsAt = stops.TryGetValue(sample, out var stop);
            var (excel, runner, ran, _) = RunGo(path, version);
            Assert.True(ran != stopsAt, $"{sample} {(stopsAt ? "ran past " + stop : "stopped")}");
            if (stopsAt)
            {
                Assert.Equal(stop, runner.StoppedAt);
            }

            foreach (var entry in excel.Cells.NonEmptyCells)
            {
                if (entry.GetCell().Formula is not { } formula || stopsAt && entry.Column == stop.Column && entry.Row >= stop.Row)
                {
                    continue;
                }

                var address = new ExcelCellAddress(entry.Row, entry.Column);
                var (theirs, ours) = (excel.Cells[address].Value, runner.GetMacroValue(address));
                if (Same(theirs, ours))
                {
                    same++;
                    continue;
                }

                string key = $"{sample}\t{address}";
                differ.Add(key);
                details[key] = $"{key}\t{formula.ToText(excel)}\tExcel {Show(theirs)}, runner {Show(ours)}";
            }
        }

        Assert.True(!differ.Except(known).Any(), string.Join('\n', differ.Except(known).Select(k => details[k])));
        Assert.Empty(known.Except(differ));
        Assert.True(same > least, $"{same} cells match");
    }

    [Fact]
    public void GetWindowNames_AreWhatExcelGave()
    {
        // Excel 1.5 ran GET.WINDOW with a window named after NEW made Worksheet2 and ACTIVATE.NEXT brought the harness's
        // Driver to the front: a name that is open, in any case and with its window number, gives that window; one
        // that is not gives 0; an empty name reads the last call's again, or gives 0 if none named an open window.
        var (excel, runner, ran, _) = RunGo(TestData.SampleFile("Excel 1.5/Get Window Names"), ExcelVersion.Excel150);
        Assert.True(ran);
        for (int row = 0; excel.Cells[row, GoColumn].Formula is not null; row++)
        {
            var address = new ExcelCellAddress(row, GoColumn);
            Assert.Equal($"{address} {excel.Cells[address].Value}", $"{address} {runner.GetMacroValue(address)}");
        }

        Assert.Equal("Worksheet2", excel.Cells["T16"].Value.ToString());
    }

    [Fact]
    public void GetWindowMissing_IsZeroForEveryType()
    {
        // GET.WINDOW of types 1 to 10 with a window name that is not open, "nowhere" or 1, is 0 in Excel 1.5 whatever
        // the type, the title and the logical values too. The runner matches up to the cells that name Driver, the
        // harness's own macro sheet, which it does not have.
        var path = TestData.SampleFile("Excel 1.5/Get Window Missing");
        var (excel, runner, ran, _) = RunGo(path, ExcelVersion.Excel150);
        Assert.False(ran);
        int missing = 0;
        for (int row = 0; excel.Cells[row, GoColumn].Formula is { } formula; row++)
        {
            string text = formula.ToText(excel);
            if (text.StartsWith("=GET.WINDOW(", StringComparison.Ordinal) && (text.EndsWith(",\"nowhere\")", StringComparison.Ordinal) || text.EndsWith(",1)", StringComparison.Ordinal)))
            {
                Assert.Equal(ExcelValue.FromNumber(0), excel.Cells[row, GoColumn].Value);
                missing++;
            }
        }

        Assert.Equal(20, missing);
        foreach (string cell in (string[])["T5", "T6"])
        {
            Assert.Equal(excel.Cells[cell].Value, runner.GetMacroValue(ExcelCellAddress.Parse(cell)));
        }
    }

    // The column the sweep's Go macro and the probes run in.
    private const int GoColumn = 19;

    /// <summary>
    /// Runs the Go macro of a macro sheet Excel saved after a harness run made it run Go, from the sheet as it was built:
    /// the names the run defined go, and every result is 0, as the sheet was built, which a formula that reads its own
    /// cell reads (`Macro Fuzz`: TEXTREF("C") in column B is 0). Go's third cell holds the title of the worksheet NEW made, Worksheet2 for the first file of
    /// a batch: the batch's earlier files left theirs open, so the runner opens them first, as the earlier windows step
    /// the new one's place (GET.WINDOW(5) is 477 in Worksheet3, 485 in Worksheet2).
    /// </summary>
    internal static (ExcelDocument Excel, ExcelMacroRunner Runner, bool Ran, Dictionary<string, byte[]> Saved) RunGo(string path, ExcelVersion version)
    {
        var saved = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        var excel = ExcelDocument.Read(File.ReadAllBytes(path));
        var macros = ExcelDocument.Read(File.ReadAllBytes(path));
        macros.Names.RemoveAll(name => name.Name != "Go");
        foreach (var entry in macros.Cells.NonEmptyCells)
        {
            entry.GetCell().Formula?.SetResult(0);
        }

        var runner = new ExcelMacroRunner(macros, version)
        {
            ActiveDocument = macros,
            MacroError = _ => true,
            WorksheetsCreated = 1,
            WriteFile = (name, bytes) =>
            {
                saved[name] = bytes;
                return true;
            },
        };

        // The ImageWriter driver of the System Excel 1.5 runs under in the harness, Excel 1.04's, gives version 3 of the
        // print record a page setup starts from (`Chart Sweep 1.5`: COPY.CHART(2)).
        if (version == ExcelVersion.Excel150)
        {
            runner.Mac.DefaultPrintRecord = Convert.FromHexString(
                "00030000004800500000000002F00280FFDCFFEC02F402940102052803FC00010000004800500000000002F002800050002002800C800018000101010000");
        }

        // The Mac Plus's screen, which MOVE and SIZE keep a window on, and the harness's own macro sheet behind.
        runner.Mac.ScreenWidth = 512;
        runner.Mac.ScreenHeight = 305;
        runner.Windows.Add("Driver");
        int earlier = int.Parse(excel.Cells["T3"].Value.ToString()["Worksheet".Length..]) - 2;

        // Each earlier file of a chart sweep's batch made a chart too, and closed it, so this one's NEW numbers its chart
        // after theirs (`Chart Sweep 1.5`: GET.DOCUMENT(1) is Chart3).
        runner.ChartsCreated = earlier;
        if (earlier > 0)
        {
            // A column the sweep leaves empty opens them.
            const int OpenColumn = 25;
            for (int row = 0; row < earlier; row++)
            {
                macros.Cells[row, OpenColumn].SetFormula(ExcelFormula.Parse("=NEW(1)", macros, version));
            }

            // Chart Sweep 1.5 11, on the same disk before 12, ended with FULL(), which left the zoom flag set: Excel hands
            // the zoom to each window that comes forward, so 12's sheet and chart opened filling the screen (GET.WINDOW(3)
            // is 1 with its chart in front).
            int last = earlier;
            if (Path.GetFileName(path) == "Chart Sweep 1.5 12 saved")
            {
                macros.Cells[last++, OpenColumn].SetFormula(ExcelFormula.Parse("=FULL(TRUE)", macros, version));
            }

            macros.Cells[last, OpenColumn].SetFormula(ExcelFormula.Parse("=RETURN()", macros, version));
            Assert.True(runner.Run(new ExcelCellAddress(0, OpenColumn)));
            runner.ActiveDocument = macros;
        }

        runner.Windows.Insert(0, Path.GetFileName(path).Replace(" saved", string.Empty));
        bool ran = runner.Run("Go");
        return (excel, runner, ran, saved);
    }

    // A chart a Chart Sweep or Gallery sheet saved beside it: Chart NN saved.
    private static bool IsSweepChart(string sweep, string path)
        => Path.GetFileName(path) is var name && name.StartsWith("Chart ", StringComparison.Ordinal) && !name.StartsWith(sweep, StringComparison.Ordinal);

    [Theory]
    [InlineData("1.00", "Chart Sweep")]
    [InlineData("1.5", "Chart Sweep")]
    [InlineData("1.00", "Gallery Probe")]
    [InlineData("1.5", "Gallery Probe")]
    [InlineData("1.00", "Gallery Two")]
    [InlineData("1.5", "Gallery Two")]
    [InlineData("1.00", "Gallery Three")]
    [InlineData("1.5", "Gallery Three")]
    public void EveryChartSweepChart_HasExcelsSettings(string release, string sweep)
    {
        // Each sheet's Go ends by saving its chart as Chart NN saved: the chart the runner saves must have every setting
        // Excel's has. What Excel works out when it draws the chart on screen (where the axes and labels fall, the plot
        // area's box, the automatic scale's values) and the window's place are left out: the runner does not draw.
        var version = release == "1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        string folder = Path.Combine(AppContext.BaseDirectory, "Samples", "Excel " + release, sweep);
        int charts = 0;
        foreach (string path in Directory.EnumerateFiles(folder).Order(StringComparer.Ordinal))
        {
            if (IsSweepChart(sweep, path))
            {
                continue;
            }

            var (_, runner, _, saved) = RunGo(path, version);
            foreach (var (name, bytes) in saved)
            {
                string excelChart = Path.Combine(folder, name);
                if (!name.StartsWith("Chart ", StringComparison.Ordinal) || !File.Exists(excelChart))
                {
                    continue;
                }

                var theirs = ChartSettings.Describe(Charts.ChartDocument.Read(File.ReadAllBytes(excelChart)));
                var ours = ChartSettings.Describe(Charts.ChartDocument.Read(bytes));
                Assert.True(theirs.SequenceEqual(ours), $"{sweep}/{name}:\n" + string.Join('\n', theirs.Except(ours).Select(l => "Excel  " + l).Concat(ours.Except(theirs).Select(l => "runner " + l))));
                charts++;
            }
        }

        Assert.True(charts > 10, $"{charts} charts compared");
    }

    private static string Show(ExcelValue value) => value.Kind == ExcelValueKind.Number
        ? $"{BitConverter.DoubleToInt64Bits(value.Number):X16} {value.Number:R}"
        : value.ToString();

    private static bool Same(ExcelValue a, ExcelValue b) => a.Kind == b.Kind && (a.Kind == ExcelValueKind.Number
        ? BitConverter.DoubleToInt64Bits(a.Number) == BitConverter.DoubleToInt64Bits(b.Number)
        : a.Equals(b));
}
