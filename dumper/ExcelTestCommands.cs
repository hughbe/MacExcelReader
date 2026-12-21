using System.ComponentModel;
using System.Globalization;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using Spectre.Console;
using Spectre.Console.Cli;
using MacExcelReader;
using MacExcelReader.Charts;

// Round trip through a real Excel: `pack` puts files on a floppy image with a generated Driver macro sheet;
// in Excel, run Driver (Macro > Run, or automatically in 1.5); `check` reads Excel's results back. See
// docs/Testing.md.

sealed class PackSettings : CommandSettings
{
    [CommandArgument(0, "<disk>")]
    [Description("The floppy image to write (.dsk).")]
    public required string Disk { get; init; }

    [CommandArgument(1, "<files>")]
    [Description("Worksheets, macro sheets and charts (data forks) to test.")]
    public required string[] Files { get; init; }

    [CommandOption("--volume <NAME>")]
    [Description("The disk's name (default: Test). Driver opens and saves files by Volume:Name.")]
    public string Volume { get; init; } = "Test";

    [CommandOption("--excel <VERSION>")]
    [Description("The Excel that will run Driver: 1.0 (the default), 1.01, 1.03, 1.04, 1.06, 1.5 or 2.2; in 1.5 and 2.2 Driver also runs by itself when opened (Auto_Open).")]
    public string Excel { get; init; } = "1.0";

    [CommandOption("--system-code <CODE>")]
    [Description("The country code of the System the run boots (its INTL 0 resource), written as Driver's system code: from 1.01 Excel calls a document whose code differs from its System's foreign and stops Open with an alert (spec §5). 0, the United States, by default.")]
    public byte SystemCode { get; init; }

    [CommandOption("--alerts")]
    [Description("Leave Excel's alerts on (no ERROR(FALSE)), so the run shows and logs the alerts Open gives. A failing command then stops Driver.")]
    public bool Alerts { get; init; }

    [CommandOption("--keep-open")]
    [Description("Leave each file open after saving it, so its windows can be looked at.")]
    public bool KeepOpen { get; init; }

    [CommandOption("--save-as <TYPE>")]
    [Description("Save each file's copy with SAVE.AS's type instead of the normal format: 2 SYLK, 3 text, 4 WKS (1 is normal). ")]
    public int? SaveAsType { get; init; }

    [CommandOption("--no-probe")]
    [Description("Do not record GET.FORMULA for formula cells; only open and re-save.")]
    public bool NoProbe { get; init; }

    [CommandOption("--recompile")]
    [Description("Re-enter every formula from Excel's own text (FORMULA, or FORMULA.ARRAY for an array formula), so the re-saved file holds Excel's compilation of it; check then compares its tokens with ours.")]
    public bool Recompile { get; init; }

    [CommandOption("--each <FORMULA>")]
    [Description("A macro command to run on each file after probing, before it is saved, such as =CALCULATION(3). Repeatable. A file can also have its own commands, one per line, in FILE.commands next to it, " +
        "and formulas for excel-test run to type into its cells after Driver has saved it, \"CELL TEXT\" per line, in FILE.type.")]
    public string[] Each { get; init; } = [];

    [CommandOption("--end <FORMULA>")]
    [Description("A macro command to run after Driver has saved itself, such as =FULL(TRUE). Repeatable.")]
    public string[] End { get; init; } = [];

    [CommandOption("--disk-size <K>")]
    [Description("The floppy's size, 400 or 800. By default 400 when the files fit and 800 otherwise.")]
    public int? DiskSize { get; init; }
}

sealed class CheckSettings : CommandSettings
{
    [CommandArgument(0, "<disk>")]
    [Description("The floppy image after Driver has run.")]
    public required string Disk { get; init; }

    [CommandOption("-o|--output <DIR>")]
    [Description("Also extract every file on the disk to this folder.")]
    public string? Output { get; init; }

    [CommandOption("--all")]
    [Description("Show every difference, including the ones Excel is expected to make (recalculated values, windows, table size).")]
    public bool All { get; init; }

    [CommandOption("--bytes")]
    [Description("Also list raw byte differences the JSON model does not show: the sheet state block, window state, name flag and shortcut bytes, and external-document entries.")]
    public bool Bytes { get; init; }
}

static class ExcelTest
{
    public const string DriverName = "Driver";
    public const string SavedSuffix = " saved";
    public const string FinishedAlert = "Driver finished";

    // The files on the disk listing what excel-test run types once Driver has finished, one line per formula in
    // Mac OS Roman: Typing, from pack, "file<TAB>cell<TAB>text"; Typed, from run, the same with Excel's answer in
    // front, "typed" or "refused". Excel does not list text files in its Open dialog.
    public const string TypingName = "Typing";
    public const string TypedName = "Typed";

    public static List<string[]> ReadTable(byte[] data, int columns)
        => [.. MacRoman.GetString(data, ExcelDocument.TextVariant).Split('\n', StringSplitOptions.RemoveEmptyEntries).Select(l => l.Split('\t', columns))];

    // The suffix keeps names within the 31 characters Excel's dialogs allow.
    // Whether Driver saves a copy of this file of the test disk: a sheet, macro sheet or chart other than Driver.
    public static bool IsSaved(MfsFile file) => file.Name != DriverName && !file.Name.EndsWith(SavedSuffix, StringComparison.Ordinal)
        && file.Type is ExcelDocument.WorksheetFinderType or ExcelDocument.MacroSheetFinderType or ChartDocument.FinderType;

    public static string SavedName(string name) => (name.Length + SavedSuffix.Length > 31 ? name[..(31 - SavedSuffix.Length)] : name) + SavedSuffix;

    // Finder type of a Multiplan document, which Open hands to its Multiplan reader.
    public const string MultiplanType = "MPBN";

    // The Finder type to give a file in another format that Open imports, by its extension: SYLK, text, WKS or
    // Multiplan (.mp); null for anything else.
    public static string? ImportType(string path) => Path.GetExtension(path).ToLowerInvariant() switch
    {
        ".slk" or ".txt" or ".wks" => "TEXT",
        ".mp" => MultiplanType,
        _ => null,
    };

    public static bool IsChart(byte[] data) => data.Length >= 2 && data[0] == 0x01 && data[1] == 0x8C;
}

sealed class PackCommand : Command<PackSettings>
{
    // SAVE.AS's type for Excel's own format.
    private const int NormalSaveType = 1;

    public override int Execute(CommandContext context, PackSettings settings, CancellationToken cancellationToken)
    {
        // Excel 2.2 opens Excel 1.5's files, so it gets Excel 1.5's Driver, which runs itself (Auto_Open).
        var version = settings.Excel switch { "1.5" or "2.2" => ExcelVersion.Excel150, "1.04" or "1.06" => ExcelVersion.Excel104, _ => ExcelVersion.Excel100 };
        var files = new List<MfsFile>();
        var targets = new List<(string Name, ExcelDocument? Sheet)>();
        var commands = new Dictionary<string, string[]>();
        var typing = new List<(string File, string Cell, string Text)>();
        var typed = new HashSet<string>();
        var imports = new HashSet<string>();
        foreach (string path in settings.Files)
        {
            string name = Path.GetFileName(path).Replace(':', '-');
            if (name.Length > 31 || name == ExcelTest.DriverName)
            {
                throw new InvalidOperationException($"Rename {path}: names must be at most 31 characters and not \"{ExcelTest.DriverName}\".");
            }

            byte[] data = File.ReadAllBytes(path);
            if (File.Exists(path + ".commands"))
            {
                commands[name] = ReadCommands(path + ".commands");
                foreach (string command in commands[name])
                {
                    foreach (string warning in CommandLint.Check(command))
                    {
                        AnsiConsole.MarkupLine($"[yellow]{Markup.Escape(name)}: {Markup.Escape(warning)}[/]");
                    }
                }
            }

            if (File.Exists(path + ".type"))
            {
                foreach (var (cell, text) in ReadTyping(path + ".type"))
                {
                    typing.Add((name, cell, text));
                }

                typed.Add(name);
            }

            if (ExcelTest.ImportType(path) is { } import)
            {
                // A file in another format, for Open to import (72.00 in 1.00): saved back in Excel's own format.
                files.Add(new MfsFile(name, import, import == ExcelTest.MultiplanType ? "MPNT" : "dumr", data, []));
                targets.Add((name, null));
                imports.Add(name);
            }
            else if (ExcelTest.IsChart(data))
            {
                files.Add(new MfsFile(name, ChartDocument.FinderType, ExcelDocument.FinderCreator, data, []));
                targets.Add((name, null));
            }
            else if (TryRead(data, out var sheet))
            {
                files.Add(new MfsFile(name, sheet.FinderType, ExcelDocument.FinderCreator, data, []));
                targets.Add((name, sheet));
                // Open grows a worksheet's table to every cell its formulas refer to (spec §6.1), and Excel refuses a
                // sheet whose table would not fit in memory: one formula referring to IV16384 is enough.
                if (sheet.Kind == ExcelDocumentKind.Worksheet)
                {
                    var (rows, columns) = sheet.GetReferencedExtent();
                    long bytes = (long)Math.Max(rows + 1, sheet.Cells.RowCount) * Math.Max(columns + 1, sheet.Cells.ColumnCount) * 6;
                    if (bytes > 1 << 20)
                    {
                        AnsiConsole.MarkupLine($"[yellow]{Markup.Escape(name)}'s formulas refer to cells up to row {rows} and column {columns}: Open will grow its table to about {bytes >> 20} MB, which Excel 1.00 under MAME (4 MB) refuses or cannot save to a floppy. Refer to nearer cells.[/]");
                    }
                }
            }
            else if (settings.NoProbe)
            {
                // A file the library refuses, to see whether Excel opens it (excel-test junk): its Finder type comes
                // from the document-kind byte after the state block (spec §5).
                int kind = ((data[22] << 8) | data[23]) + 2 + ExcelSheetState.Size;
                files.Add(new MfsFile(name, kind < data.Length && data[kind] == 0x40 ? ExcelDocument.MacroSheetFinderType : ExcelDocument.WorksheetFinderType, ExcelDocument.FinderCreator, data, []));
                targets.Add((name, null));
            }
            else
            {
                throw new InvalidOperationException($"The library cannot read {path}; pack it with --no-probe to test it in Excel anyway.");
            }
        }

        foreach (string command in settings.Each.Concat(settings.End))
        {
            foreach (string warning in CommandLint.Check(command))
            {
                AnsiConsole.MarkupLine($"[yellow]{Markup.Escape(warning)}[/]");
            }
        }

        var (driver, probes) = BuildDriver(settings, version, targets, commands, typed, imports);
        files.Insert(0, new MfsFile(ExcelTest.DriverName, ExcelDocument.MacroSheetFinderType, ExcelDocument.FinderCreator, driver.ToArray(), []));
        if (typing.Count > 0)
        {
            files.Add(new MfsFile(ExcelTest.TypingName, "TEXT", "dumr", MacRoman.GetBytes(string.Concat(typing.Select(t => $"{t.File}\t{t.Cell}\t{t.Text}\n")), ExcelDocument.TextVariant), []));
        }

        if (settings.DiskSize is { } chosen && chosen is not (400 or 800))
        {
            throw new InvalidOperationException("--disk-size is 400 or 800.");
        }

        // Driver saves a copy of each file beside it, so the disk needs room for the files and as much again for the
        // saves. A save in another format (BIFF2 from Excel 2.2, text) is about the same size or smaller.
        int needed = files.Sum(f => (f.Data.Length + 1023) / 1024 + 1)
            + files.Where(ExcelTest.IsSaved).Sum(f => (f.Data.Length + 1023) / 1024 + 1);
        int size = settings.DiskSize ?? (needed <= 380 ? 400 : 800);
        if (needed > size - 20)
        {
            AnsiConsole.MarkupLine($"[yellow]The files and their saves need about {needed}K, more than the {size}K disk holds; Excel cannot save them all. Pack fewer files.[/]");
        }
        File.WriteAllBytes(settings.Disk, MfsImage.Write(settings.Volume, files, size));
        AnsiConsole.MarkupLine($"Wrote [bold]{Markup.Escape(settings.Disk)}[/] ({size}K, volume \"{Markup.Escape(settings.Volume)}\"): Driver and {targets.Count} file(s), {probes} formula cells to probe.");
        // Excel 1.03 ran out of memory opening a small file after a 345-row Driver had recompiled a 100-formula sheet.
        if (driver.Cells.RowCount > 250)
        {
            AnsiConsole.MarkupLine($"[yellow]Driver has {driver.Cells.RowCount} rows; Excel 1.03 may run out of memory. Pack fewer files, or recompile one sheet per disk.[/]");
        }

        AnsiConsole.MarkupLine(version == ExcelVersion.Excel150
            ? "In Excel 1.5 or 2.2: open Driver; it runs by itself. Then run [bold]excel-test check[/]."
            : "Run [bold]excel-test run[/] (Excel in MAME), or in Excel open Driver and choose Macro > Run > Driver!Run (Option-Command-R). Then run [bold]excel-test check[/].");
        return 0;
    }

    // A .commands file is UTF-8, one command per line; Driver stores it as Mac OS Roman. Bytes that are not UTF-8 (a
    // file written as Latin-1 or Mac OS Roman) would otherwise turn into replacement characters without a word.
    internal static string[] ReadCommands(string path) => ReadCommandLines(path).Where(l => l.TrimStart().StartsWith('=')).ToArray();

    private static string[] ReadCommandLines(string path)
    {
        string[] lines;
        try
        {
            lines = File.ReadAllLines(path, new System.Text.UTF8Encoding(false, throwOnInvalidBytes: true));
        }
        catch (System.Text.DecoderFallbackException)
        {
            throw new InvalidOperationException($"{path} is not UTF-8: save it as UTF-8.");
        }

        foreach (string line in lines)
        {
            if (line.Any(c => c > 0x7F && MacRoman.GetString(MacRoman.GetBytes(c.ToString(), ExcelDocument.TextVariant), ExcelDocument.TextVariant) != c.ToString()))
            {
                throw new InvalidOperationException($"{path}: \"{line}\" has a character Mac OS Roman cannot hold.");
            }
        }

        return lines;
    }

    // A .type file is UTF-8, one formula per line: the cell, then after spaces or a tab the text to type, exactly as
    // a person would type it. Blank lines and lines starting with # are ignored.
    internal static List<(string Cell, string Text)> ReadTyping(string path)
    {
        var entries = new List<(string Cell, string Text)>();
        int number = 0;
        foreach (string line in ReadCommandLines(path))
        {
            number++;
            if (line.Trim().Length == 0 || line.TrimStart().StartsWith('#'))
            {
                continue;
            }

            var match = Regex.Match(line, @"^\s*([A-Za-z]{1,2}[0-9]{1,5})[ \t]+(\S.*?)\s*$");
            if (!match.Success)
            {
                throw new InvalidOperationException($"{path} line {number}: not \"CELL TEXT\": {line}");
            }

            entries.Add((ExcelCellAddress.Parse(match.Groups[1].Value).ToString(), match.Groups[2].Value));
        }

        return entries;
    }

    // Driver: column A holds the commands; column B labels each one, so check can map results back. A probe
    // row is =GET.FORMULA(File!B4); when Driver saves itself, each probe's value is Excel's text for that cell.
    // Whether a formula refers to another document (an external-sheet token other than the active sheet's).
    private static bool ReferencesOtherDocuments(ExcelFormula formula)
    {
        foreach (var token in FormulaTokens.Enumerate(formula.IsArrayFormula ? formula.SharedExpression : formula.Expression))
        {
            if (token.Code == FormulaTokens.ExternalSheet)
            {
                return true;
            }
        }

        return false;
    }

    private static bool TryRead(byte[] data, out ExcelDocument sheet)
    {
        try
        {
            sheet = ExcelDocument.Read(data);
            return true;
        }
        catch (ExcelFormatException)
        {
            sheet = null!;
            return false;
        }
    }

    private static (ExcelDocument Driver, int Probes) BuildDriver(PackSettings settings, ExcelVersion version, List<(string Name, ExcelDocument? Sheet)> targets, Dictionary<string, string[]> commands, HashSet<string> typed, HashSet<string> imports)
    {
        var driver = ExcelDocument.CreateMacroSheet();
        if (settings.SystemCode != 0)
        {
            driver.SystemCode = settings.SystemCode;
        }

        driver.State.SetColumnWidth(0, 200);
        driver.State.SetColumnWidth(1, 120);
        // Probes use active-sheet references (!B4), which every release resolves against the document OPEN has
        // just brought to the front. Excel 1.00 does not resolve a reference to a named document opened after
        // Driver was loaded ('Name'!B4 gives #REF!).
        driver.ExternalDocuments.Add(new ExcelExternalDocument("\0"));

        int row = 0, probes = 0;
        void Put(string formula, string label)
        {
            var parsed = ExcelFormula.Parse(formula, driver, version, language: ExcelLanguage.English);
            parsed.SetResult(0);
            driver.Cells[row, 0].SetFormula(parsed);
            driver.Cells[row, 1].SetText(label);
            row++;
        }

        static string Quote(string text) => "\"" + text.Replace("\"", "\"\"") + "\"";

        // Carry on past errors, so one bad file does not stop the rest; its probes come back as error values. ERROR(FALSE)
        // also stops Excel showing alerts, so --alerts leaves it out.
        if (!settings.Alerts)
        {
            Put("=ERROR(FALSE)", "start");
        }
        foreach (var (name, sheet) in targets)
        {
            // The file's block of rows, laid out first so the guards after OPEN know where the next file starts.
            // Each entry is a formula and its label; {P:n} in a formula stands for the row of the block's n-th entry.
            var block = new List<(string Formula, string Label)>();
            var probeRows = new List<(int Row, int Column, ExcelFormula Formula, int Entry)>();
            if (sheet is not null && !settings.NoProbe)
            {
                foreach (var entry in sheet.Cells.NonEmptyCells)
                {
                    int r = entry.Row;
                    int c = entry.Column;
                    var cell = entry.GetCell();
                    if (cell.Formula is { } formula)
                    {
                        string address = new ExcelCellAddress(r, c).ToString();
                        probeRows.Add((r, c, formula, block.Count));
                        block.Add(($"=GET.FORMULA(!{address})", name + "!" + address));
                        probes++;
                    }
                }
            }

            // Excel compiles the text it just gave back, so its re-save holds its own tokens for each formula.
            // Formulas that refer to other documents are left alone: re-entering one makes Excel ask for the file.
            if (settings.Recompile)
            {
                foreach (var (r, c, formula, entry) in probeRows)
                {
                    string address = new ExcelCellAddress(r, c).ToString();
                    if (ReferencesOtherDocuments(formula))
                    {
                        continue;
                    }

                    if (formula.IsArrayFormula)
                    {
                        if (!formula.IsSharedAnchor || formula.SharedRange is not { } range)
                        {
                            continue;
                        }

                        string area = new ExcelCellAddress(range.FirstRow, range.FirstColumn) + ":" + new ExcelCellAddress(range.LastRow, range.LastColumn);
                        block.Add(($"=SELECT(!{area},!{address})", "select " + name + "!" + area));
                        block.Add(($"=FORMULA.ARRAY(A{{P:{entry}}})", "recompile " + name + "!" + address));
                    }
                    else
                    {
                        block.Add(($"=SELECT(!{address})", "select " + name + "!" + address));
                        block.Add(($"=FORMULA(A{{P:{entry}}})", "recompile " + name + "!" + address));
                    }
                }
            }

            foreach (string command in settings.Each.Concat(commands.GetValueOrDefault(name, [])))
            {
                block.Add((command.Trim(), "command " + name));
            }

            block.Add((imports.Contains(name) ? NormalSaveType : settings.SaveAsType) is { } type
                ? ($"=SAVE.AS({Quote(settings.Volume + ":" + ExcelTest.SavedName(name))},{type})", "save " + name)
                : ($"=SAVE.AS({Quote(settings.Volume + ":" + ExcelTest.SavedName(name))})", "save " + name));
            // A file to type into stays open for excel-test run, which saves it again when it has typed.
            if (!settings.KeepOpen && !typed.Contains(name))
            {
                block.Add(("=CLOSE()", "close " + name));
            }

            // 0: do not update links, which would otherwise stop Driver with a question. If OPEN fails (a missing
            // file, or Excel out of memory), skip to the next file rather than run its commands on Driver itself.
            int open = row, first = row + 3, next = first + block.Count;
            Put($"=OPEN({Quote(settings.Volume + ":" + name)},0)", "open " + name);
            Put($"=IF(ISERROR(A{open + 1}),GOTO(A{next + 1}))", "skip if not opened");
            Put($"=IF(NOT(A{open + 1}),GOTO(A{next + 1}))", "skip if not opened");
            foreach (var (formula, label) in block)
            {
                Put(Regex.Replace(formula, @"\{P:(\d+)\}", m => (first + int.Parse(m.Groups[1].Value) + 1).ToString()), label);
            }
        }

        Put($"=ACTIVATE({Quote(ExcelTest.DriverName)})", "activate");
        Put("=SAVE()", "save Driver");
        foreach (string command in settings.End)
        {
            Put(command, "end command");
        }

        // The alert tells whoever runs Driver, person or excel-test run, that it has finished.
        Put($"=ALERT({Quote(ExcelTest.FinishedAlert)},2)", "finished");
        Put("=RETURN()", "end");

        // Next (Option-Command-W) brings the next window to the front, for excel-test run to capture it.
        int nextMacro = row;
        Put("=ACTIVATE.NEXT()", "next window");
        Put("=RETURN()", "end next");

        // Run is the command macro for Macro > Run (Option-Command-R); Excel 1.5 also runs Auto_Open on open.
        var names = new List<string> { "Run", "Next" };
        if (version == ExcelVersion.Excel150)
        {
            names.Add("Auto_Open");
        }

        foreach (string name in names)
        {
            driver.Names.Add(new ExcelDefinedName(name, [], ExcelNameFlags.Reference)
            {
                MacroKind = ExcelMacroKind.Command,
                ShortcutKey = name switch { "Run" => 'r', "Next" => 'w', _ => null },
            });
        }

        driver.Names.Sort((a, b) => string.CompareOrdinal(a.Name.ToUpperInvariant(), b.Name.ToUpperInvariant()));
        foreach (string name in names)
        {
            driver.Names.Single(n => n.Name == name).SetDefinition(name == "Next" ? $"=$A${nextMacro + 1}" : "=$A$1", driver, version, ExcelLanguage.English);
        }

        return (driver, probes);
    }
}

sealed class CheckCommand : Command<CheckSettings>
{
    public override int Execute(CommandContext context, CheckSettings settings, CancellationToken cancellationToken)
    {
        var (volume, files) = MfsImage.Read(File.ReadAllBytes(settings.Disk));
        var byName = files.ToDictionary(f => f.Name, f => f);
        if (settings.Output is { } output)
        {
            Directory.CreateDirectory(output);
            foreach (var file in files)
            {
                File.WriteAllBytes(Path.Combine(output, file.Name.Replace('/', ':')), file.Data);
            }
        }

        if (!byName.TryGetValue(ExcelTest.DriverName, out var driverFile))
        {
            AnsiConsole.MarkupLine("[red]No Driver on the disk.[/]");
            return 1;
        }

        // Driver's results: label in column B, value of the command in column A.
        var driver = ExcelDocument.Read(driverFile.Data);
        var results = new Dictionary<string, ExcelCell>();
        for (int r = 0; r < driver.Cells.RowCount; r++)
        {
            if (driver.Cells.GetCellType(r, 1) == ExcelCellType.Text)
            {
                results[driver.Cells[r, 1].TextValue] = driver.Cells[r, 0];
            }
        }

        if (!results.TryGetValue("save Driver", out var done) || done.Formula?.Result is null)
        {
            AnsiConsole.MarkupLine("[yellow]Driver does not seem to have run to the end.[/]");
        }

        // What excel-test run typed into each file, and whether Excel took it, by "file!cell".
        var typed = byName.TryGetValue(ExcelTest.TypedName, out var typedFile)
            ? ExcelTest.ReadTable(typedFile.Data, 4).ToDictionary(t => t[1] + "!" + t[2], t => (Typed: t[0] == "typed", Text: t[3]))
            : [];

        int problems = 0;
        var originals = files.Where(ExcelTest.IsSaved);
        foreach (var original in originals)
        {
            AnsiConsole.Write(new Rule($"[bold]{Markup.Escape(original.Name)}[/]").LeftJustified());
            if (!byName.TryGetValue(ExcelTest.SavedName(original.Name), out var saved))
            {
                AnsiConsole.MarkupLine("[red]Excel did not save it[/] (it could not open it, or Driver did not reach it).");
                problems++;
                continue;
            }

            // A save can reach the disk with zeros where some of its data should be: a sector the run could not
            // decode from MAME's flux (MameFloppyImage). Say so rather than stopping the check.
            if (Unreadable(saved.Data) is { } reason)
            {
                AnsiConsole.MarkupLine($"[red]Excel's save cannot be read[/]: {Markup.Escape(reason)}. Run it again.");
                problems++;
                continue;
            }

            AnsiConsole.MarkupLine(original.Data.AsSpan().SequenceEqual(saved.Data)
                ? "  Bytes: identical."
                : $"  Bytes: ours {original.Data.Length:N0}, Excel {saved.Data.Length:N0}; {DifferingBytes(original.Data, saved.Data):N0} differ in the common length.");
            if (original.Type == ChartDocument.FinderType)
            {
                var ours = ChartDocument.Read(original.Data);
                var excel = ChartDocument.Read(saved.Data);
                problems += CompareJson(JsonCommand.ChartModel(ours), JsonCommand.ChartModel(excel), settings.All);
                if (settings.Bytes)
                {
                    CompareChartBytes(ours, excel);
                }
            }
            else
            {
                problems += CheckSheet(original, saved, results, typed, settings);
            }
        }

        AnsiConsole.MarkupLine(problems == 0 ? "[green]No unexpected differences.[/]" : $"[yellow]{problems} unexpected difference(s).[/]");
        return problems == 0 ? 0 : 1;
    }

    // Whether Excel's save is a file this library can read in full: a chart, or a sheet whose every formula decodes.
    // Under emulation a save sometimes reaches the disk with its data, or one 512-byte sector of it, as zeros.
    internal static bool IsReadable(byte[] data) => Unreadable(data) is null;

    // Why Excel's save cannot be read, or null if it can, naming any whole sectors of zeros in it.
    internal static string? Unreadable(byte[] data)
    {
        if (ExcelTest.IsChart(data))
        {
            return UnreadableChart(data);
        }

        try
        {
            var document = ExcelDocument.Read(data, copyData: false);
            foreach (var entry in document.Cells.NonEmptyCells)
            {
                _ = entry.GetCell().Formula?.ToText(document);
            }

            for (int i = 0; i < document.Names.Count; i++)
            {
                _ = document.Names[i].GetDefinitionText(document);
            }

            return null;
        }
        catch (Exception e) when (e is ExcelFormatException or ArgumentException or IndexOutOfRangeException)
        {
            var zeroed = new List<string>();
            for (int sector = 0; sector + 512 <= data.Length; sector += 512)
            {
                if (!data.AsSpan(sector, 512).ContainsAnyExcept((byte)0))
                {
                    zeroed.Add($"0x{sector:X}");
                }
            }

            return zeroed.Count == 0
                ? e.Message.TrimEnd('.')
                : $"{e.Message.TrimEnd('.')}; the 512-byte sector(s) at {string.Join(", ", zeroed)} are all zeros, so part of the save did not reach the disk";
        }
    }

    // A chart that lost a sector usually still reads, its series cut short. The series lists come last, from the
    // offset in header word 26, and no chart sample has a long run of zeros there, so a sector of them that is all
    // zeros (whole, or at least 64 bytes of the last one) did not reach the disk. Only a series of 8 or more zero
    // values in a row could look the same; rerunning it does no harm. Sectors before them can be zeros: the page
    // setup mostly is.
    private static string? UnreadableChart(byte[] data)
    {
        int seriesLists = data.Length >= 28 ? (data[26] << 8) | data[27] : 0;
        var zeroed = new List<string>();
        for (int sector = seriesLists / 512 * 512; sector < data.Length; sector += 512)
        {
            int from = Math.Max(sector, seriesLists), length = Math.Min(sector + 512, data.Length) - from;
            if (length >= 64 && !data.AsSpan(from, length).ContainsAnyExcept((byte)0))
            {
                zeroed.Add($"0x{sector:X}");
            }
        }

        string? error = null;
        try
        {
            _ = ChartDocument.Read(data);
        }
        catch (Exception e) when (e is ExcelFormatException or ArgumentException or IndexOutOfRangeException)
        {
            error = e.Message.TrimEnd('.');
        }

        if (zeroed.Count == 0)
        {
            return error;
        }

        return $"{error ?? "its series are cut short"}: the sector(s) at {string.Join(", ", zeroed)} are all zeros, so part of the save did not reach the disk";
    }

    // Whether an expression has an area spanning every row or every column with a relative end: whole rows or
    // columns that GET.FORMULA's R1C1 text cannot give back as one area.
    internal static bool HasRelativeWholeRowsOrColumns(ReadOnlySpan<byte> expression)
    {
        try
        {
            foreach (var token in FormulaTokens.Enumerate(expression))
            {
                if (token.Code != 0x25 || token.Offset + 7 > expression.Length)
                {
                    continue;
                }

                int first = (expression[token.Offset + 1] << 8) | expression[token.Offset + 2];
                int last = (expression[token.Offset + 3] << 8) | expression[token.Offset + 4];
                bool allRows = (first & 0x3FFF) == 0 && (last & 0x3FFF) == ExcelCellGrid.MaxRows - 1;
                bool allColumns = expression[token.Offset + 5] == 0 && expression[token.Offset + 6] == ExcelCellGrid.MaxColumns - 1;
                if ((allRows && ((first | last) & 0x4000) != 0) || (allColumns && ((first | last) & 0x8000) != 0))
                {
                    return true;
                }
            }
        }
        catch (ExcelFormatException)
        {
        }

        return false;
    }

    private static int CheckSheet(MfsFile original, MfsFile saved, Dictionary<string, ExcelCell> results, Dictionary<string, (bool Typed, string Text)> typed, CheckSettings settings)
    {
        bool all = settings.All;
        var ours = ExcelDocument.Read(original.Data);
        var excel = ExcelDocument.Read(saved.Data);
        int problems = 0, probed = 0;

        // What Excel itself made of each formula, from GET.FORMULA.
        foreach (var entry in ours.Cells.NonEmptyCells)
        {
            int r = entry.Row;
            int c = entry.Column;
            var cell = entry.GetCell();
            if (cell.Formula is not { } formula || !results.TryGetValue(original.Name + "!" + new ExcelCellAddress(r, c), out var result))
            {
                continue;
            }

            probed++;
            string intended = formula.ToText(ours);
            if (result.Formula?.Result is not { } value || value.Kind != ExcelValueKind.Text)
            {
                AnsiConsole.MarkupLine($"  [red]{new ExcelCellAddress(r, c)}[/] {Markup.Escape(intended)}: GET.FORMULA gave {Markup.Escape(result.Formula is { } f ? f.Result.ToString() : result.Type.ToString())}");
                problems++;
                continue;
            }

            // GET.FORMULA gives every cell of an array formula the anchor's text, its offsets counted from the anchor.
            string text = value.Text!;
            var origin = formula.IsArrayFormula && formula.SharedAnchor is { } anchor ? anchor : new ExcelCellAddress(r, c);
            string back = R1C1.ToA1(text, origin.Row, origin.Column);
            if (!R1C1.Same(intended, back))
            {
                AnsiConsole.MarkupLine($"  [yellow]{new ExcelCellAddress(r, c)}[/] {Markup.Escape(intended)} | Excel: {Markup.Escape(text)} | as A1: {Markup.Escape(back)}");
                problems++;
            }
        }

        if (probed > 0)
        {
            AnsiConsole.MarkupLine($"  GET.FORMULA: {probed} formula(s) probed.");
        }

        // The tokens in Excel's re-save, with the bytes left over from memory cleared. After --recompile they are
        // Excel's own compilation of each formula.
        int compared = 0, refused = 0, expected = 0;
        foreach (var entry in ours.Cells.NonEmptyCells)
        {
            int r = entry.Row;
            int c = entry.Column;
            var cell = entry.GetCell();
            if (cell.Formula is not { } formula || (formula.IsArrayFormula && !formula.IsSharedAnchor) || excel.Cells.Find(r, c)?.Formula is not { } theirs)
            {
                continue;
            }

            // A recompile Excel refused (FORMULA gave an error, as for text its compiler rejects) leaves the cell with
            // our tokens, which would otherwise pass as a match.
            if (results.TryGetValue("recompile " + original.Name + "!" + new ExcelCellAddress(r, c), out var recompiled)
                && recompiled.Formula?.Result is { Kind: ExcelValueKind.Error } refusal)
            {
                AnsiConsole.MarkupLine($"  [red]{new ExcelCellAddress(r, c)} not recompiled[/] {Markup.Escape(formula.ToText(ours))}: FORMULA gave {Markup.Escape(refusal.ToString())}, so Excel's compiler rejects its text");
                refused++;
                problems++;
                continue;
            }

            // A typed formula Excel refused leaves the cell with our tokens too.
            if (typed.TryGetValue(original.Name + "!" + new ExcelCellAddress(r, c), out var typing) && !typing.Typed)
            {
                AnsiConsole.MarkupLine($"  [red]{new ExcelCellAddress(r, c)} refused when typed[/] {Markup.Escape(typing.Text)}: Excel's compiler rejects the text, ours compiles it to {Markup.Escape(formula.ToText(ours))}");
                refused++;
                problems++;
                continue;
            }

            compared++;
            var a = FormulaTokens.ClearStaleBytes(formula.IsArrayFormula ? formula.SharedExpression : formula.Expression);
            var b = FormulaTokens.ClearStaleBytes(theirs.IsArrayFormula ? theirs.SharedExpression : theirs.Expression);
            bool sameFixups = formula.IsArrayFormula || formula.FixupWords.ToArray().SequenceEqual(theirs.FixupWords.ToArray());
            if (!a.AsSpan().SequenceEqual(b) || !sameFixups)
            {
                string label = $"{new ExcelCellAddress(r, c)} tokens";
                string line = $"{Markup.Escape(formula.ToText(ours))}: ours {Convert.ToHexString(a)}, Excel {Convert.ToHexString(b)}" + (sameFixups ? "" : " (fix-ups differ)");
                if (results.ContainsKey("recompile " + original.Name + "!" + new ExcelCellAddress(r, c)) && HasRelativeWholeRowsOrColumns(a))
                {
                    // Recompiling goes through GET.FORMULA's R1C1 text, which turns relative whole rows and columns
                    // into two areas joined by ':' (docs/ExcelBugs.md): not a difference in how Excel compiles A1.
                    AnsiConsole.MarkupLine($"  [grey]{label} {line} (R1C1 text cannot say this; type the formula with a FILE.type to check it)[/]");
                    expected++;
                }
                else
                {
                    AnsiConsole.MarkupLine($"  [yellow]{label}[/] {line}");
                    problems++;
                }
            }
        }

        if (compared + refused > 0)
        {
            AnsiConsole.MarkupLine($"  Tokens: {compared} formula(s) compared" + (refused > 0 ? $"; {refused} Excel would not compile" : "")
                + (expected > 0 ? $"; {expected} differ only as R1C1 text makes them." : "."));
        }

        // Typed formulas in cells our copy leaves empty (the library refused the text, or the .type file names a cell
        // of its own): compile the text here and compare with what Excel made of it.
        var typedHere = typed.Where(t => t.Key.StartsWith(original.Name + "!", StringComparison.Ordinal)).ToList();
        foreach (var (key, (accepted, text)) in typedHere)
        {
            var address = ExcelCellAddress.Parse(key[(original.Name.Length + 1)..]);
            if (ours.Cells.Find(address.Row, address.Column)?.Formula is not null)
            {
                continue;
            }

            byte[]? compiled = null;
            string? why = null;
            try
            {
                compiled = FormulaTokens.ClearStaleBytes(ExcelFormula.Parse(text, ExcelDocument.Read(original.Data), ExcelVersion.Excel100).Expression);
            }
            catch (ExcelFormulaSyntaxException e)
            {
                why = e.Message;
            }

            var theirs = accepted ? excel.Cells.Find(address.Row, address.Column)?.Formula : null;
            byte[]? excelTokens = theirs is null ? null : FormulaTokens.ClearStaleBytes(theirs.Expression);
            if (excelTokens is null && compiled is null)
            {
                if (all)
                {
                    AnsiConsole.MarkupLine($"  {address} typed {Markup.Escape(text)}: refused by Excel and by us");
                }
            }
            else if (excelTokens is null)
            {
                AnsiConsole.MarkupLine($"  [red]{address} refused when typed[/] {Markup.Escape(text)}: Excel's compiler rejects the text, ours compiles it to {Convert.ToHexString(compiled!)}");
                problems++;
            }
            else if (compiled is null)
            {
                AnsiConsole.MarkupLine($"  [yellow]{address} typed[/] {Markup.Escape(text)}: Excel compiles it to {Convert.ToHexString(excelTokens)}, ours refuses it ({Markup.Escape(why!)})");
            }
            else if (!compiled.AsSpan().SequenceEqual(excelTokens))
            {
                AnsiConsole.MarkupLine($"  [yellow]{address} typed tokens[/] {Markup.Escape(text)}: ours {Convert.ToHexString(compiled)}, Excel {Convert.ToHexString(excelTokens)}");
                problems++;
            }
        }

        if (typedHere.Count > 0)
        {
            AnsiConsole.MarkupLine($"  Typed: {typedHere.Count} formula(s), {typedHere.Count(t => !t.Value.Typed)} refused by Excel.");
        }

        // Those cells are compared above; the rest of the sheet is compared as usual.
        foreach (var (key, _) in typedHere)
        {
            var address = ExcelCellAddress.Parse(key[(original.Name.Length + 1)..]);
            if (ours.Cells.Find(address.Row, address.Column)?.Formula is null && excel.Cells.Find(address.Row, address.Column) is not null)
            {
                excel.Cells[address.Row, address.Column].Clear();
            }
        }

        if (settings.Bytes)
        {
            CompareBytes(ours, excel);
        }

        problems += CompareJson(JsonCommand.SheetModel(ours, false), JsonCommand.SheetModel(excel, false), all);
        return problems;
    }

    // Compares the JSON models of our file and Excel's re-save. Unless all is set, skips what Excel is expected
    // to change: formula results (it recalculates), windows, the code signature and the table's size.
    private static int CompareJson(object ours, object excel, bool all)
    {
        var options = new JsonSerializerOptions { Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping, NumberHandling = System.Text.Json.Serialization.JsonNumberHandling.AllowNamedFloatingPointLiterals };
        var a = JsonSerializer.SerializeToNode(ours, options)!;
        var b = JsonSerializer.SerializeToNode(excel, options)!;
        var differences = new List<string>();
        Compare(a, b, "", differences, all);
        foreach (string difference in differences.Take(50))
        {
            AnsiConsole.MarkupLine($"  [yellow]{Markup.Escape(difference)}[/]");
        }

        if (differences.Count > 50)
        {
            AnsiConsole.MarkupLine($"  … and {differences.Count - 50} more.");
        }

        if (differences.Count == 0)
        {
            AnsiConsole.MarkupLine("  Excel's re-save matches.");
        }

        return differences.Count;
    }

    // The window block, then chart records and text objects byte by byte (offsets as in spec §16).
    private static void CompareChartBytes(ChartDocument ours, ChartDocument excel)
    {
        short[] Window(ChartDocument d) => [d.WindowTop, d.WindowLeft, d.WindowHeight, d.WindowWidth, d.ChartWidth, d.ChartHeight];
        if (!Window(ours).SequenceEqual(Window(excel)))
        {
            AnsiConsole.MarkupLine($"  [blue]Window[/]: ours {string.Join(", ", Window(ours))}, Excel {string.Join(", ", Window(excel))}");
        }

        for (int i = 0; i < Math.Min(ours.Charts.Count, excel.Charts.Count); i++)
        {
            ReportBytes($"Chart {i + 1} record", ours.Charts[i].Record, excel.Charts[i].Record);
            for (int t = 0; t < Math.Min(ours.Charts[i].Texts.Count, excel.Charts[i].Texts.Count); t++)
            {
                ReportBytes($"Chart {i + 1} text {t + 1}", ours.Charts[i].Texts[t].Record, excel.Charts[i].Texts[t].Record);
            }

            if (ours.Charts[i].Texts.Count != excel.Charts[i].Texts.Count)
            {
                AnsiConsole.MarkupLine($"  [blue]Chart {i + 1} text objects[/]: ours {ours.Charts[i].Texts.Count}, Excel {excel.Charts[i].Texts.Count}");
            }
        }
    }

    private static void ReportBytes(string what, ReadOnlySpan<byte> a, ReadOnlySpan<byte> b, Func<int, bool>? skip = null)
    {
        var parts = new List<string>();
        for (int i = 0; i < Math.Max(a.Length, b.Length); i++)
        {
            int x = i < a.Length ? a[i] : -1, y = i < b.Length ? b[i] : -1;
            if (x != y && skip?.Invoke(i) != true)
            {
                parts.Add($"{i}: {(x < 0 ? "--" : x.ToString("X2"))}→{(y < 0 ? "--" : y.ToString("X2"))}");
            }
        }

        if (parts.Count > 0)
        {
            AnsiConsole.MarkupLine($"  [blue]{Markup.Escape(what)}[/] {string.Join(", ", parts)}");
        }
    }

    // Raw differences in the parts the JSON model leaves out. Informational: they do not count as problems.
    private static void CompareBytes(ExcelDocument ours, ExcelDocument excel)
    {
        void Report(string what, ReadOnlySpan<byte> a, ReadOnlySpan<byte> b, Func<int, bool>? skip = null)
        {
            var parts = new List<string>();
            for (int i = 0; i < Math.Max(a.Length, b.Length); i++)
            {
                int x = i < a.Length ? a[i] : -1, y = i < b.Length ? b[i] : -1;
                if (x != y && skip?.Invoke(i) != true)
                {
                    parts.Add($"0x{i:X3}: {(x < 0 ? "--" : x.ToString("X2"))}→{(y < 0 ? "--" : y.ToString("X2"))}");
                }
            }

            if (parts.Count > 0)
            {
                AnsiConsole.MarkupLine($"  [blue]{Markup.Escape(what)}[/] {string.Join(", ", parts)}");
            }
        }

        AnsiConsole.MarkupLine($"  Function count: ours {ours.FunctionCount}, Excel {excel.FunctionCount}; extra header: ours {Convert.ToHexString(ours.ExtraHeader.ToArray())}, Excel {Convert.ToHexString(excel.ExtraHeader.ToArray())}");

        // State block offsets the spec marks as memory pointers.
        static bool Garbage(int i) => i is >= 0x026 and < 0x03E or >= 0x256 and < 0x25A or >= 0x266 and < 0x26A;
        Report("State block", ours.State.RawData, excel.State.RawData, Garbage);
        for (int i = 0; i < Math.Min(ours.Windows.Count, excel.Windows.Count); i++)
        {
            // Window state bytes 23–25 and 29–32 are stale pointers and padding (spec §13).
            Report($"Window {i + 1} state", ours.Windows[i].State, excel.Windows[i].State, j => j is >= 23 and < 26 or >= 29 and < 33);
        }

        foreach (var name in ours.Names)
        {
            if (excel.Names.FirstOrDefault(n => n.Name == name.Name) is { } other)
            {
                Report($"Name {name.Name} flags, key, key flags", [(byte)name.Flags, name.RawShortcutKey, name.RawMacroKind], [(byte)other.Flags, other.RawShortcutKey, other.RawMacroKind]);
            }
        }

        for (int i = 0; i < Math.Min(ours.ExternalDocuments.Count, excel.ExternalDocuments.Count); i++)
        {
            Report($"External document {i + 1} entry bytes", ours.ExternalDocuments[i].Reserved.Span, excel.ExternalDocuments[i].Reserved.Span);
        }
    }

    private static int DifferingBytes(byte[] a, byte[] b)
    {
        int count = 0;
        for (int i = 0; i < Math.Min(a.Length, b.Length); i++)
        {
            count += a[i] != b[i] ? 1 : 0;
        }

        return count;
    }

    // Top-level fields Excel is expected to change on re-saving: the code signature and chart version say which
    // Excel saved it, the table size and windows follow from what Excel did while the file was open.
    private static readonly HashSet<string> s_expected = ["signature", "version", "rows", "columns", "windows"];

    private static void Compare(JsonNode? a, JsonNode? b, string path, List<string> differences, bool all)
    {
        if (a is JsonObject oa && b is JsonObject ob)
        {
            foreach (var key in oa.Select(p => p.Key).Union(ob.Select(p => p.Key)))
            {
                if (!all && path.Length == 0 && s_expected.Contains(key))
                {
                    continue;
                }

                // Excel's Save keeps only the external names some formula uses (spec §10).
                if (!all && key == "names" && path.StartsWith("externalDocuments", StringComparison.Ordinal)
                    && oa[key] is JsonArray na && ob[key] is JsonArray nb
                    && nb.All(n => na.Any(m => JsonNode.DeepEquals(m, n))))
                {
                    continue;
                }

                // A series with an empty reference gets a few bytes left over from memory as one (spec §16.9).
                if (!all && key is "categoriesReference" or "valuesReference" && oa[key]?.GetValue<string>() is "")
                {
                    continue;
                }

                // An automatic scale limit is whatever Excel worked out the last time it drew the chart (spec §16.5).
                if (!all && key is "Minimum" or "Maximum" && oa[$"Auto{key}"]?.GetValue<bool>() == true)
                {
                    continue;
                }

                if (key == "cells" && oa[key] is JsonArray ca && ob[key] is JsonArray cb)
                {
                    CompareCells(ca, cb, differences, all);
                    continue;
                }

                Compare(oa[key], ob[key], path.Length == 0 ? key : path + "." + key, differences, all);
            }
        }
        else if (a is JsonArray aa && b is JsonArray ab)
        {
            for (int i = 0; i < Math.Max(aa.Count, ab.Count); i++)
            {
                Compare(i < aa.Count ? aa[i] : null, i < ab.Count ? ab[i] : null, $"{path}[{i}]", differences, all);
            }
        }
        else if (!JsonNode.DeepEquals(a, b))
        {
            differences.Add($"{path}: ours {a?.ToJsonString() ?? "(none)"}, Excel {b?.ToJsonString() ?? "(none)"}");
        }
    }

    private static void CompareCells(JsonArray ours, JsonArray excel, List<string> differences, bool all)
    {
        var a = ours.OfType<JsonObject>().ToDictionary(c => (string)c["address"]!);
        var b = excel.OfType<JsonObject>().ToDictionary(c => (string)c["address"]!);
        foreach (var address in a.Keys.Union(b.Keys))
        {
            a.TryGetValue(address, out var x);
            b.TryGetValue(address, out var y);
            if (x is null || y is null)
            {
                differences.Add(x is null ? $"{address}: only in Excel's copy ({y!["type"]} {y["display"]})" : $"{address}: lost by Excel ({x["type"]} {x["display"]})");
                continue;
            }

            bool formula = x["formula"] is not null && JsonNode.DeepEquals(x["formula"], y["formula"]);
            foreach (var (key, value) in x)
            {
                if (!all && formula && key is "value" or "display" or "type")
                {
                    continue;   // recalculated
                }

                if (!JsonNode.DeepEquals(value, y[key]))
                {
                    differences.Add($"{address}.{key}: ours {value?.ToJsonString() ?? "null"}, Excel {y[key]?.ToJsonString() ?? "null"}");
                }
            }
        }
    }
}

/// <summary>
/// Turns the R1C1 text GET.FORMULA returns into A1 text, and compares it with the decompiler's.
/// </summary>
static class R1C1
{
    // Whole rows and columns: R1:R3, C[-1]:C, and one row or column on its own (R2, C2), which GET.FORMULA writes
    // for an area whose ends are the same row or column.
    private static readonly Regex s_wholeRows = new(@"(?<![A-Za-z.\]\d])R(\[-?\d+\]|\d*):R(\[-?\d+\]|\d*)(?![C\d\[A-Za-z(])", RegexOptions.Compiled);
    private static readonly Regex s_wholeColumns = new(@"(?<![A-Za-z.\]\d])C(\[-?\d+\]|\d*):C(\[-?\d+\]|\d*)(?![\d\[A-Za-z(])", RegexOptions.Compiled);
    private static readonly Regex s_wholeRow = new(@"(?<![A-Za-z.\]\d:])R(\[-?\d+\]|\d+)(?![C\d\[A-Za-z(:])", RegexOptions.Compiled);
    private static readonly Regex s_wholeColumn = new(@"(?<![A-Za-z.\]\d:])C(\[-?\d+\]|\d+)(?![\d\[A-Za-z(:])", RegexOptions.Compiled);
    private static readonly Regex s_cell = new(@"(?<![A-Za-z.])R(\[-?\d+\]|\d*)C(\[-?\d+\]|\d*)(?![A-Za-z(])", RegexOptions.Compiled);
    private static readonly Regex s_external = new(@"':([^']+)'!", RegexOptions.Compiled);
    private static readonly Regex s_number = new(@"(?<![A-Za-z$\d.\[])\d+(\.\d+)?([Ee][+-]?\d+)?(?![\d\]])", RegexOptions.Compiled);

    private static readonly Regex s_quoted = new(@"('(?:[^']|'')*'|""(?:[^""]|"""")*"")", RegexOptions.Compiled);

    // Quoted text and document names are left as they are.
    public static string ToA1(string text, int row, int column)
    {
        string[] parts = s_quoted.Split(text);
        for (int i = 0; i < parts.Length; i += 2)
        {
            parts[i] = ReferencesToA1(parts[i], row, column);
        }

        // Excel names an external document ':Name' (relative to the current folder).
        return s_external.Replace(string.Concat(parts), m => Regex.IsMatch(m.Groups[1].Value, @"^\w+$") ? m.Groups[1].Value + "!" : $"'{m.Groups[1].Value}'!");
    }

    private static string ReferencesToA1(string text, int row, int column)
    {
        string Part(string group, int origin, out bool absolute)
        {
            absolute = !(group.Length == 0 || group[0] == '[');
            return (absolute ? int.Parse(group, CultureInfo.InvariantCulture) : origin + 1 + (group.Length == 0 ? 0 : int.Parse(group[1..^1], CultureInfo.InvariantCulture))).ToString(CultureInfo.InvariantCulture);
        }

        string Row(string group)
        {
            string number = Part(group, row, out bool absolute);
            return (absolute ? "$" : "") + number;
        }

        string Column(string group)
        {
            int number = int.Parse(Part(group, column, out bool absolute), CultureInfo.InvariantCulture);
            return (absolute ? "$" : "") + ExcelCellAddress.ColumnName(number - 1);
        }

        text = s_wholeRows.Replace(text, m => Row(m.Groups[1].Value) + ":" + Row(m.Groups[2].Value));
        text = s_wholeRow.Replace(text, m => Row(m.Groups[1].Value) + ":" + Row(m.Groups[1].Value));
        text = s_wholeColumns.Replace(text, m => Column(m.Groups[1].Value) + ":" + Column(m.Groups[2].Value));
        text = s_wholeColumn.Replace(text, m => Column(m.Groups[1].Value) + ":" + Column(m.Groups[1].Value));

        return s_cell.Replace(text, m =>
        {
            string r = Part(m.Groups[1].Value, row, out bool absoluteRow);
            int c = int.Parse(Part(m.Groups[2].Value, column, out bool absoluteColumn), CultureInfo.InvariantCulture);
            return $"{(absoluteColumn ? "$" : "")}{ExcelCellAddress.ColumnName(c - 1)}{(absoluteRow ? "$" : "")}{r}";
        });
    }

    // Equal apart from case, array braces and how numbers are written (1.5E-10 / 0.00000000015).
    public static bool Same(string intended, string excel)
    {
        string Normalise(string text)
        {
            if (text.StartsWith("{=", StringComparison.Ordinal) && text.EndsWith('}'))
            {
                text = text[1..^1];
            }

            return s_number.Replace(text, m => double.Parse(m.Value, CultureInfo.InvariantCulture).ToString("R", CultureInfo.InvariantCulture)).ToUpperInvariant();
        }

        return Normalise(intended) == Normalise(excel);
    }
}
