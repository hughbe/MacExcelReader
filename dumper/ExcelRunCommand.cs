using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using MacExcelReader.Rendering;
using ResourceForkReader;
using Spectre.Console;
using Spectre.Console.Cli;

// Runs a disk written by `excel-test pack` in a real Excel, 1.00 to 1.5, headless: MAME's Mac Plus boots a disk built
// from the release's Program disk and a System, with Excel as its startup application, and excel-test.lua types the
// keys that open Driver and run it, captures windows from the screen buffer and ejects the test disk. See
// docs/Testing.md.

sealed class RunSettings : CommandSettings
{
    [CommandArgument(0, "<disk>")]
    [Description("The floppy image written by excel-test pack. Excel's saves are written back to it.")]
    public required string Disk { get; init; }

    [CommandOption("--excel <VERSION>")]
    [Description("The Excel to run: 1.0 (the default), 1.01, 1.03, 1.04, 1.06, 1.5 or 2.2. Pack the disk with the same --excel.")]
    public string Excel { get; init; } = "1.0";

    [CommandOption("--system <IMAGE>")]
    [Description("A startup disk whose System and Finder the Mac boots, such as Excel 1.00's Data disk. Not needed when the Program disk has a System Folder (1.03, 1.04). " +
        "Defaults to $MACEXCEL_SYSTEM for 1.0 and $MACEXCEL_SYSTEM_1_03 and so on for the others.")]
    public string? System { get; init; }

    [CommandOption("--program <IMAGE>")]
    [Description("The disk with the Excel application (MFS or HFS), or a folder holding it with its resource fork (macOS). " +
        "Defaults to $MACEXCEL_PROGRAM for 1.0 and $MACEXCEL_PROGRAM_1_03 and so on for the others.")]
    public string? Program { get; init; }

    [CommandOption("--rom <FILE>")]
    [Description("The Mac Plus ROM (128K; checksum 4D1F8172), the 512K Mac's 64K ROM (28BA4E50), or the Mac II's (256K, 9779D2C4) to run on a colour screen, with its video card's ROM 3410868.bin and ADB ROM 342s0440-b.bin beside it. Defaults to $MACEXCEL_ROM.")]
    public string? Rom { get; init; }

    [CommandOption("--printer <NAME>")]
    [Description("The printer the System starts with, the name of a printer driver beside it such as LaserWriter (the System's current printer, STR -8192, which the Chooser sets). " +
        "The Mac Plus and 512K take only a name no longer than the System's own; the Mac II's hard disk takes any.")]
    public string? Printer { get; init; }

    [CommandOption("--depth <BITS>")]
    [Description("On the Mac II, the screen's depth: 1, 2, 4 or 8 bits (the default, 256 colours), as the Monitors control panel sets it.")]
    public int Depth { get; init; } = 8;

    [CommandOption("--capture <TITLE>")]
    [Description("After Driver has run, bring the window with this title to the front and save it as a PNG, like tests/Data/Screens. " +
        "TITLE=FILE names the PNG; otherwise it is the title with ':' as ' - '. Repeatable. Pack with --keep-open.")]
    public string[] Capture { get; init; } = [];

    [CommandOption("--drag <DRAG>")]
    [Description("After Driver has run, and before any capture, bring the window with this title to the front, drag the mouse in it and save it in place (Command-S). " +
        "TITLE=X1,Y1>X2,Y2, in pixels from the top left of the window's content, such as a split box to where the split goes. Repeatable. Pack with --keep-open.")]
    public string[] Drag { get; init; } = [];

    [CommandOption("--click <TEXT>")]
    [Description("In any dialog the script answers with Return while Driver runs, first click the item with this text, such as Print's \"Preview\" check box, unless it is a check box already ticked. A push button so clicked answers the dialog itself, " +
        "such as \"Continue\" in \"Macro error at cell\". Repeatable.")]
    public string[] Click { get; init; } = [];

    [CommandOption("--answer <TEXT>")]
    [Description("While Driver runs, type this text into the next dialog that has a text field, such as INPUT's, before answering it with Return. Repeatable, in the order the dialogs come up; " +
        "once the answers run out, such dialogs are answered with Return alone.")]
    public string[] Answer { get; init; } = [];

    [CommandOption("--capture-modal <TITLE>")]
    [Description("While Driver runs, capture the window with this title when a command leaves it in front, such as Print Preview's \"Preview: Page 1\", then close it with its Cancel button, " +
        "or click its Next button when the next --capture-modal is its next page (\"Preview: Page 2\" after \"Preview: Page 1\"). TITLE=FILE names the PNG, as for --capture. " +
        "TITLE@X,Y=FILE first clicks at (X, Y) in the window's content, such as on Print Preview's page to see it full size, and clicks there again after the capture, before the window's button. Repeatable, in the order the windows come up.")]
    public string[] CaptureModal { get; init; } = [];

    [CommandOption("--memory")]
    [Description("With each capture, also save the Mac's 4MB of memory beside the PNG, as FILE.ram, to read what Excel holds at that moment.")]
    public bool Memory { get; init; }

    [CommandOption("-o|--output <DIR>")]
    [Description("Where to write captured windows (default: the current folder).")]
    public string Output { get; init; } = ".";

    [CommandOption("--screen <FILE>")]
    [Description("Also save the whole screen as a PNG at the end.")]
    public string? Screen { get; init; }

    [CommandOption("--tty <FILE>")]
    [Description("Capture what Excel prints to a TTY printer (PRINTER.SETUP(2,…)): the bytes sent out of the printer port go to FILE, and those out of the modem port to FILE.modem when there are any.")]
    public string? Tty { get; init; }

    [CommandOption("--timeout <SECONDS>")]
    [Description("Give up after this many seconds of emulated time (default 3600). MAME runs the Mac Plus about 30 times faster than real time.")]
    public int Timeout { get; init; } = 3600;

    [CommandOption("--mame <PATH>")]
    [Description("The MAME executable (default: mame on the PATH).")]
    public string Mame { get; init; } = "mame";

    [CommandOption("--show")]
    [Description("Show MAME's window, at real speed, to watch the run.")]
    public bool Show { get; init; }

    [CommandOption("--then <STEP>")]
    [Description("After Driver has run, and before any typing, drag or capture, a step, in the order given. Repeatable. " +
        "A letter presses Option-Command and the letter, to run the macro with that shortcut in a sheet Driver left open, and waits for it to show ALERT(\"Driver finished\",2) as Driver does. " +
        "suspend sends Excel a suspend event that asks it to convert the clipboard, then a resume, as Switcher does when it switches away and back: Excel writes its own clipboard to the Mac's (the desk scrap) without the large-clipboard dialog. " +
        "The scrap as the suspend leaves it goes to scrapN.bin in --output.")]
    public string[] Then { get; init; } = [];

    [CommandOption("--work <DIR>")]
    [Description("Keep MAME's working files (boot disk, ROMs, script, log) in this folder instead of a temporary one.")]
    public string? Work { get; init; }
}

sealed class RunCommand : Command<RunSettings>
{
    // Excel's name on the boot disk: the boot blocks name the startup application in 15 characters.
    private const int MaxStartupName = 15;

    public static readonly string[] Releases = ["1.0", "1.01", "1.03", "1.04", "1.06", "1.5", "2.2"];

    // The releases that run Driver by itself as they open it (Auto_Open).
    private static bool RunsAutoOpen(string release) => release is "1.5" or "2.2";

    // The environment variables' suffix for a release: none for 1.0, "_1_03" for 1.03 and so on.
    public static string Suffix(string release) => release == "1.0" ? "" : "_" + release.Replace('.', '_');

    private static string? Variable(string name) => Environment.GetEnvironmentVariable(name) is { Length: > 0 } value ? value : null;

    public override int Execute(CommandContext context, RunSettings settings, CancellationToken cancellationToken)
    {
        if (!Releases.Contains(settings.Excel))
        {
            AnsiConsole.MarkupLine($"[red]--excel must be one of {string.Join(", ", Releases)}.[/]");
            return 2;
        }

        string suffix = Suffix(settings.Excel);
        string? system = settings.System ?? Variable("MACEXCEL_SYSTEM" + suffix);
        string? program = settings.Program ?? Variable("MACEXCEL_PROGRAM" + suffix);
        string? rom = settings.Rom ?? Variable("MACEXCEL_ROM");
        if (program is null || rom is null)
        {
            AnsiConsole.MarkupLine($"[red]Pass --program and --rom, or set MACEXCEL_PROGRAM{suffix} and MACEXCEL_ROM (and --system or MACEXCEL_SYSTEM{suffix} unless the Program disk has a System Folder).[/]");
            return 2;
        }

        if (settings.Depth is not (1 or 2 or 4 or 8))
        {
            AnsiConsole.MarkupLine("[red]--depth must be 1, 2, 4 or 8.[/]");
            return 2;
        }

        var captures = settings.Capture.Concat(settings.CaptureModal).Select(ParseCapture).ToList();
        var drags = settings.Drag.Select(ParseDrag).ToList();
        var (testVolume, testFiles) = MfsImage.Read(File.ReadAllBytes(settings.Disk));
        if (!testFiles.Any(f => f.Name == ExcelTest.DriverName))
        {
            AnsiConsole.MarkupLine("[red]No Driver on the disk: write it with excel-test pack.[/]");
            return 2;
        }

        string work = settings.Work ?? Directory.CreateTempSubdirectory("excel-run-").FullName;
        Directory.CreateDirectory(work);
        bool keep = settings.Work is not null;
        try
        {
            var model = WriteRoms(rom, Path.Combine(work, "roms"));
            string disk = Path.Combine(work, "test.img");
            File.Copy(settings.Disk, disk, overwrite: true);
            // The 64K ROM reads only 400K disks, too small for Excel and a System: the test files go on the startup
            // disk, with the System, and the Program disk goes in the second drive.
            string second = disk;
            string boot = Path.Combine(work, model.HardDisk ? "boot.hd" : "boot.img");
            var (application, icon) = model.DiskK == SingleSidedDisk
                ? WriteSingleSidedDisks(system, program, testVolume, testFiles, boot, second = Path.Combine(work, "program.img"))
                : (WriteBootDisk(system, program, boot, model.HardDisk, settings.Printer), null);
            if (model.Colour)
            {
                string pram = Path.Combine(work, "nvram", model.Machine);
                Directory.CreateDirectory(pram);
                File.WriteAllBytes(Path.Combine(pram, "rtc"), MacIIParameterRam(settings.Depth));
            }

            // Each file to type into is open in a window titled with the volume and its saved name.
            var typing = testFiles.FirstOrDefault(f => f.Name == ExcelTest.TypingName) is { } list
                ? ExcelTest.ReadTable(list.Data, 3).Select(p => (File: p[0], Window: testVolume + ":" + ExcelTest.SavedName(p[0]), Cell: p[1], Text: p[2])).ToList()
                : [];
            // MAME gets the disks as flux, which it writes back as the Mac left it, and they are decoded here: from a
            // raw image MAME itself would decode each track once round, losing a sector rewritten across the index.
            string bootFlux = ToFlux(boot), secondFlux = ToFlux(second);
            File.WriteAllText(Path.Combine(work, "excel-test.lua"), Script(application, testVolume, model.DiskK == SingleSidedDisk ? 1 : 2, icon, model.Colour, model.HardDisk ? secondFlux : null, captures, drags, typing, settings));

            int exit = RunMame(settings, work, bootFlux, secondFlux, model);
            FromFlux(bootFlux, boot);
            FromFlux(secondFlux, second);
            if (model.DiskK == SingleSidedDisk && File.Exists(Path.Combine(work, "boot.img")))
            {
                // Excel's saves, from the startup disk back onto a test disk of their own.
                var startup = MfsImage.Read(File.ReadAllBytes(Path.Combine(work, "boot.img"))).Files;
                File.WriteAllBytes(disk, MfsImage.Write(testVolume, [.. startup.Where(f => f.Creator != "MACS" && f.Type is not ("PRES" or "PRER" or "PRDR"))], SingleSidedDisk));
            }

            string log = Path.Combine(work, "result.txt");
            var results = File.Exists(log) ? File.ReadAllLines(log) : [];
            foreach (string line in results)
            {
                AnsiConsole.MarkupLine(Markup.Escape(line));
            }

            if (settings.Screen is { } screen && File.Exists(Path.Combine(work, "screen.bin")))
            {
                File.WriteAllBytes(screen, ReadScreen(Path.Combine(work, "screen.bin"), null));
            }

            if (settings.Tty is { } tty)
            {
                CopyTty(Path.Combine(work, "tty-printer.bin"), tty);
                CopyTty(Path.Combine(work, "tty-modem.bin"), tty + ".modem");
            }

            if (!results.Contains("done"))
            {
                keep = true;
                AnsiConsole.MarkupLine($"[red]The run did not finish (MAME exit code {exit}).[/] The disk is unchanged; MAME's files are in {Markup.Escape(work)}.");
                if (settings.Screen is null && File.Exists(Path.Combine(work, "screen.bin")))
                {
                    File.WriteAllBytes(Path.Combine(work, "screen.png"), ReadScreen(Path.Combine(work, "screen.bin"), null));
                    AnsiConsole.MarkupLine($"The last screen is {Markup.Escape(Path.Combine(work, "screen.png"))}.");
                }

                // MAME's snapshot, which the script takes as it stops, shows the screen even after a crash.
                string snapshots = Path.Combine(work, "snap");
                if (Directory.Exists(snapshots) && Directory.GetFiles(snapshots, "*.png", SearchOption.AllDirectories).Order(StringComparer.Ordinal).LastOrDefault() is { } snapshot)
                {
                    AnsiConsole.MarkupLine($"MAME's snapshot of the screen is {Markup.Escape(snapshot)}.");
                }

                return 1;
            }

            // What became of each typed formula, as the script wrote it in typed.txt ("typed" or "refused" and the
            // formula's number), goes on the disk for check.
            if (typing.Count > 0)
            {
                var outcomes = File.ReadAllLines(Path.Combine(work, "typed.txt")).Select(l => l.Split('\t')).ToDictionary(p => int.Parse(p[1], CultureInfo.InvariantCulture), p => p[0]);
                string table = string.Concat(typing.Select((t, i) => $"{outcomes.GetValueOrDefault(i + 1, "missing")}\t{t.File}\t{t.Cell}\t{t.Text}\n"));
                byte[] image = File.ReadAllBytes(disk);
                File.WriteAllBytes(disk, MfsImage.AddFiles(image, [new MfsFile(ExcelTest.TypedName, "TEXT", "dumr", MacOSRoman.MacRoman.GetBytes(table, MacExcelReader.ExcelDocument.TextVariant), [])], image.Length / 1024));
            }

            File.Copy(disk, settings.Disk, overwrite: true);
            Directory.CreateDirectory(settings.Output);
            int missing = 0;

            // Driver goes on when a SAVE.AS fails, as it does on a full disk, so a file with no save beside it is
            // reported here: excel-test check cannot read every release's saves.
            byte[] after = File.ReadAllBytes(disk);
            var onDisk = MfsImage.Read(after).Files;
            var savedNames = onDisk.Select(f => f.Name).ToHashSet(StringComparer.Ordinal);
            var unsaved = onDisk.Where(f => ExcelTest.IsSaved(f) && !savedNames.Contains(ExcelTest.SavedName(f.Name))).Select(f => f.Name).ToList();
            if (unsaved.Count > 0)
            {
                AnsiConsole.MarkupLine($"[yellow]Excel saved no copy of {unsaved.Count} file(s), with {MfsImage.FreeK(after)}K free on the disk: {Markup.Escape(string.Join(", ", unsaved))}.[/]");
                missing += unsaved.Count;
            }
            for (int i = 0; i < captures.Count; i++)
            {
                string raw = Path.Combine(work, $"capture{i + 1}.bin");
                if (!File.Exists(raw))
                {
                    AnsiConsole.MarkupLine($"[yellow]No window titled \"{Markup.Escape(captures[i].Title)}\".[/]");
                    missing++;
                    continue;
                }

                string png = Path.Combine(settings.Output, captures[i].File);
                File.WriteAllBytes(png, ReadScreen(raw, File.ReadAllText(raw + ".rect")));
                AnsiConsole.MarkupLine($"Captured \"{Markup.Escape(captures[i].Title)}\" as [bold]{Markup.Escape(png)}[/].");
                if (settings.Memory && File.Exists(raw + ".ram"))
                {
                    File.Copy(raw + ".ram", png + ".ram", overwrite: true);
                }
            }

            // The desk scrap after each --then suspend.
            for (int i = 1; File.Exists(Path.Combine(work, $"scrap{i}.bin")); i++)
            {
                string scrap = Path.Combine(settings.Output, $"scrap{i}.bin");
                File.Copy(Path.Combine(work, $"scrap{i}.bin"), scrap, overwrite: true);
                AnsiConsole.MarkupLine($"The desk scrap after suspend {i} is in [bold]{Markup.Escape(scrap)}[/].");
            }

            AnsiConsole.MarkupLine($"Driver ran; Excel's saves are on [bold]{Markup.Escape(settings.Disk)}[/]. Next: [bold]excel-test check[/].");
            return missing == 0 ? 0 : 1;
        }
        finally
        {
            if (!keep)
            {
                Directory.Delete(work, recursive: true);
            }
        }
    }

    // A --capture-modal title, with "@X,Y" after it for a click at that point of the window's content before the
    // capture.
    private static string ModalEntry(string title, int index)
    {
        static string Quote(string text) => "\"" + string.Concat(text.Select(c => c is '\\' or '"' || c < ' ' || c > '~' ? $"\\{(int)c:D3}" : c.ToString())) + "\"";
        int at = title.LastIndexOf('@');
        var point = at > 0 ? title[(at + 1)..].Split(',') : [];
        if (point.Length == 2 && int.TryParse(point[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out int x)
            && int.TryParse(point[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out int y))
        {
            return $"{{ title = {Quote(MacRoman(title[..at]))}, index = {index}, x = {x}, y = {y} }}";
        }

        return $"{{ title = {Quote(MacRoman(title))}, index = {index} }}";
    }

    private static (string Title, string File) ParseCapture(string text)
    {
        int equals = text.LastIndexOf('=');
        return equals > 0 && text.EndsWith(".png", StringComparison.OrdinalIgnoreCase)
            ? (text[..equals], text[(equals + 1)..])
            : (text, text.Replace(":", " - ") + ".png");
    }

    private static (string Title, int X1, int Y1, int X2, int Y2) ParseDrag(string text)
    {
        int equals = text.LastIndexOf('=');
        string[] ends = equals > 0 ? text[(equals + 1)..].Split('>') : [];
        int[][] points = ends.Select(e => e.Split(',').Select(n => int.TryParse(n, NumberStyles.Integer, CultureInfo.InvariantCulture, out int v) ? v : int.MinValue).ToArray()).ToArray();
        if (points.Length != 2 || points.Any(p => p.Length != 2 || p.Contains(int.MinValue)))
        {
            throw new ArgumentException($"--drag takes TITLE=X1,Y1>X2,Y2, not \"{text}\".");
        }

        return (text[..equals], points[0][0], points[0][1], points[1][0], points[1][1]);
    }

    // A disk that boots straight into Excel, with Excel as the startup application named in the boot blocks
    // (bbHelloName, offset 0x5A), which the System launches instead of the Finder.
    //
    // An MFS Program disk (1.00) is kept as it is, since Excel 1.00's copy protection checks the disk it runs from:
    // it is grown to 800K, the System disk's System and Finder are added with everything already on it left where it
    // was, and the System disk's boot blocks are copied in.
    //
    // Later releases came on HFS disks, where the System looks for the startup application in the System Folder:
    // Excel is lifted off the disk (or out of a folder) with the System and Finder, from the disk's own System Folder if
    // it has one, onto a new MFS volume, which is flat, with the boot blocks of the disk the System came from: an 800K
    // floppy, or on the Mac II a SCSI hard disk (AppleHardDisk) with the driver from the Apple HD SC Setup on either disk.
    //
    // The printer drivers go beside the System, the ones in its own folder or else every one on its disk, and with
    // printer, the System's current printer is set to that one.
    private static string WriteBootDisk(string? systemImage, string program, string path, bool hardDisk, string? printer)
    {
        List<(string Path, MfsFile File)> programFiles;
        byte[]? programBytes = null;
        if (Directory.Exists(program))
        {
            programFiles = MacFolder.Read(program);
        }
        else
        {
            programBytes = File.ReadAllBytes(program);
            programFiles = HfsImage.IsHfs(programBytes)
                ? HfsImage.Read(programBytes)
                : [.. MfsImage.Read(programBytes).Files.Select(f => (f.Name, f))];
        }

        var excel = programFiles.FirstOrDefault(f => f.File.Type == "APPL" && f.File.Creator == MacExcelReader.ExcelDocument.FinderCreator);
        if (excel.File is null)
        {
            throw new InvalidOperationException($"No Excel application (type APPL, creator XCEL) on {program}.");
        }

        byte[]? systemBytes = systemImage is null ? null : File.ReadAllBytes(systemImage);
        List<(string Path, MfsFile File)> systemFiles = systemBytes is null ? []
            : HfsImage.IsHfs(systemBytes) ? HfsImage.Read(systemBytes) : [.. MfsImage.Read(systemBytes).Files.Select(f => (f.Name, f))];

        // The System and Finder: the Program disk's own, in its System Folder, or the System disk's.
        static bool IsSystem(MfsFile f) => f.Type == "ZSYS" && f.Name == "System";
        static bool IsFinder(MfsFile f) => f.Type == "FNDR" && f.Name == "Finder";
        static bool IsPrinter(MfsFile f) => f.Type is "PRES" or "PRER" or "PRDR";
        static string Folder(string path) => path.Contains(':') ? path[..path.LastIndexOf(':')] : "";

        // The printer drivers beside the System, which the Printing Manager opens from the startup disk: without
        // one, PRINT and PAGE.SETUP give #VALUE!. Where its folder has none, a disk with room (the hard disk) takes
        // every one on the System's disk, with the LaserWriter's Laser Prep, which it sends the printer first.
        List<MfsFile> Printers(List<(string Path, MfsFile File)> files, (string Path, MfsFile File) system)
        {
            List<MfsFile> beside = [.. files.Where(f => IsPrinter(f.File) && system.File is not null && Folder(f.Path) == Folder(system.Path)).Select(f => f.File)];
            return beside.Count > 0 || !hardDisk ? beside
                : [.. files.Where(f => IsPrinter(f.File) || f.File.Type == "LROM").Select(f => f.File).DistinctBy(f => f.Name)];
        }

        var system = programFiles.FirstOrDefault(f => IsSystem(f.File));
        var finderFile = programFiles.FirstOrDefault(f => IsFinder(f.File) && system.File is not null && Folder(f.Path) == Folder(system.Path));
        var printers = Printers(programFiles, system);
        bool hfs = programBytes is not null && HfsImage.IsHfs(programBytes);
        byte[] bootBlocks;
        if (hfs && system.File is not null && finderFile.File is not null)
        {
            bootBlocks = programBytes![..1024];
        }
        else
        {
            if (systemBytes is null)
            {
                throw new InvalidOperationException($"{program} has no System Folder: pass --system, a startup disk.");
            }

            system = systemFiles.FirstOrDefault(f => IsSystem(f.File));
            finderFile = systemFiles.FirstOrDefault(f => IsFinder(f.File) && system.File is not null && Folder(f.Path) == Folder(system.Path));
            printers = Printers(systemFiles, system);
            if (system.File is null || finderFile.File is null)
            {
                throw new InvalidOperationException($"No System and Finder on {systemImage}.");
            }

            bootBlocks = systemBytes[..1024];
        }

        if (bootBlocks[0] != 0x4C || bootBlocks[1] != 0x4B)
        {
            throw new InvalidOperationException("The disk with the System has no boot blocks: it is not a startup disk.");
        }

        var systemFile = printer is null ? system.File : system.File with { Resource = WithPrinter(system.File.Resource, printer, printers, resize: hardDisk) };
        byte[] image;
        if (programBytes is not null && !hfs)
        {
            if (excel.File.Name.Length > MaxStartupName)
            {
                throw new InvalidOperationException($"The startup application's name, {excel.File.Name}, is longer than {MaxStartupName} characters.");
            }

            var add = new[] { systemFile, finderFile.File }.Concat(printers).Where(f => !programFiles.Any(p => p.File.Name == f.Name)).ToList();
            image = MfsImage.AddFiles(programBytes, add, 800);
        }
        else
        {
            // Excel, renamed if its name is too long for the boot blocks ("Microsoft Excel 1.01F"), and its help
            // file beside it, which it opens by name.
            if (excel.File.Name.Length > MaxStartupName)
            {
                excel = (excel.Path, excel.File with { Name = "Microsoft Excel" });
            }

            List<MfsFile> files = [systemFile, finderFile.File, excel.File, .. printers];
            files.AddRange(programFiles.Where(f => Folder(f.Path) == Folder(excel.Path) && f.File.Creator == MacExcelReader.ExcelDocument.FinderCreator && f.File.Type == "XHLP").Select(f => f.File));
            image = MfsImage.Write("Excel", files, hardDisk ? HardDiskVolumeK : 800);
        }

        bootBlocks.CopyTo(image, 0);
        var hello = image.AsSpan(0x5A, 16);
        hello.Clear();
        hello[0] = (byte)excel.File.Name.Length;
        MacOSRoman.MacRoman.GetBytes(excel.File.Name, hello[1..]);
        if (hardDisk)
        {
            var setup = programFiles.Concat(systemFiles).FirstOrDefault(f => f.File.Type == "APPL" && f.File.Creator == AppleHardDisk.SetupCreator);
            if (setup.File is null)
            {
                throw new InvalidOperationException("The Mac II starts from a hard disk, whose driver comes from Apple HD SC Setup: pass --system a disk with it, such as System 5.0's System Tools.");
            }

            image = AppleHardDisk.Write(AppleHardDisk.Driver(setup.File.Resource), image);
        }

        File.WriteAllBytes(path, image);
        return excel.File.Name;
    }

    // The volume on the Mac II's hard disk: room for the System, the Finder, Excel, its help file, every printer driver
    // and whatever Excel writes there.
    private const int HardDiskVolumeK = 4096;

    // The System's current printer, the name of the printer driver the Printing Manager opens (STR -8192, which the
    // Chooser sets), set to the one asked for. On a floppy it keeps its length, since the disk has no room to spare.
    private static byte[] WithPrinter(byte[] systemFork, string printer, List<MfsFile> printers, bool resize)
    {
        if (!printers.Any(p => p.Name == printer))
        {
            throw new InvalidOperationException($"No printer driver named {printer} beside the System (there are: {string.Join(", ", printers.Select(p => p.Name))}).");
        }

        byte[] name = MacOSRoman.MacRoman.GetBytes(printer, MacExcelReader.ExcelDocument.TextVariant);
        byte[] text = [(byte)name.Length, .. name];
        var fork = new ResourceForkBuilder(new ResourceFork(new MemoryStream(systemFork, writable: false)));
        if (!fork.TryGetResource(StringType, CurrentPrinter, out var current))
        {
            throw new InvalidOperationException($"The System names no current printer ({StringType}{CurrentPrinter}).");
        }

        if (!resize && current.Data.Length != text.Length)
        {
            throw new InvalidOperationException($"On a floppy the printer's name must be as long as the System's own, {MacOSRoman.MacRoman.GetString(current.Data.Span[1..], MacExcelReader.ExcelDocument.TextVariant)}.");
        }

        current.Data = text;
        return fork.ToArray();
    }

    // The resource that holds the System's current printer's name: STR -8192.
    private const string StringType = "STR ";
    private const short CurrentPrinter = -8192;

    // The 400K disks of a Mac with the 64K ROM. The startup disk is a new one named for the test disk, holding the
    // System disk's System, Finder and printer drivers and the test disk's files. The Program disk, an MFS one (1.00),
    // goes in the second drive as it is, since Excel's copy protection checks it. The System cannot start Excel on a
    // disk not yet mounted, so it starts the Finder, and the script opens Excel's icon in the Program disk's window:
    // returned with Excel's name.
    private static (string Application, FinderIcon Icon) WriteSingleSidedDisks(string? systemImage, string program, string testVolume, List<MfsFile> testFiles, string bootPath, string programPath)
    {
        byte[] programBytes = File.ReadAllBytes(program);
        if (HfsImage.IsHfs(programBytes) || systemImage is null)
        {
            throw new InvalidOperationException("The 64K ROM runs Excel 1.00 only: pass its MFS Program disk and, with --system, its Data disk.");
        }

        var (programVolume, programFiles) = MfsImage.Read(programBytes);
        var excel = programFiles.FirstOrDefault(f => f.Type == "APPL" && f.Creator == MacExcelReader.ExcelDocument.FinderCreator)
            ?? throw new InvalidOperationException($"No Excel application (type APPL, creator XCEL) on {program}.");
        var (h, v) = MfsImage.IconLocation(programBytes, excel.Name);

        byte[] systemBytes = File.ReadAllBytes(systemImage);
        var systemFiles = MfsImage.Read(systemBytes).Files;
        var startup = systemFiles.Where(f => (f.Type == "ZSYS" && f.Name == "System") || (f.Type == "FNDR" && f.Name == "Finder") || f.Type is "PRES" or "PRER" or "PRDR").ToList();
        if (!startup.Any(f => f.Type == "ZSYS") || systemBytes[0] != 0x4C || systemBytes[1] != 0x4B)
        {
            throw new InvalidOperationException($"No System and boot blocks on {systemImage}.");
        }

        byte[] image = MfsImage.Write(testVolume, [.. startup, .. testFiles], SingleSidedDisk);
        systemBytes.AsSpan(0, 1024).CopyTo(image);
        File.WriteAllBytes(bootPath, image);
        File.WriteAllBytes(programPath, programBytes);
        return (excel.Name, new FinderIcon(programVolume, h, v));
    }

    // An icon for the script to open in the Finder: its window's title and its location there.
    private sealed record FinderIcon(string Window, short H, short V);

    // The bytes a run's serial port sent, written where asked when there are any.
    private static void CopyTty(string captured, string destination)
    {
        if (File.Exists(captured) && new FileInfo(captured).Length > 0)
        {
            File.Copy(captured, destination, overwrite: true);
            AnsiConsole.MarkupLine($"TTY output: {new FileInfo(captured).Length:N0} bytes to {Markup.Escape(destination)}");
        }
    }

    // A file in MAME's set for a Mac: its folder (the machine's, or a device's such as the video card's), its name and
    // size, and where its bytes come from.
    private enum RomSource
    {
        // The ROM given, whole.
        Whole,

        // The ROM's even bytes, or its odd bytes, as the Mac Plus and 512K hold them in two chips.
        Even,
        Odd,

        // A file found beside the ROM given (in its folder or one above), checked against its CRC-32.
        Beside,

        // Zeros: a part MAME will not start without but the run does not use, such as the keyboard's microcontroller
        // (the script posts key events itself) or the Mac II's other ROM revision. MAME warns that its checksum is wrong.
        StandIn,
    }

    private sealed record RomFile(string Folder, string Name, int Size, RomSource Source, uint Crc = 0);

    // The Macs a run can boot, told apart by the ROM's checksum, its first long: MAME's set name, the ROM's size and
    // MAME's files, the size of the disks its drives read in K, and whether it has a colour screen. The Mac II's
    // video card (MAME's default, the Macintosh Display Card 8•24) and its ADB microcontroller need ROMs of their own.
    // A Mac MAME runs: its ROM, its floppy disks' size, whether its screen is in colour, MAME's options for it, and whether
    // it starts from a SCSI hard disk rather than a floppy.
    private sealed record MacModel(uint Checksum, string Machine, int RomSize, RomFile[] Files, int DiskK, bool Colour = false, string[]? Options = null, bool HardDisk = false);

    private const int SingleSidedDisk = 400;

    private static readonly MacModel[] Models =
    [
        new(0x4D1F8172, "macplus", 0x20000,
            [new("macplus", "342-0341-c.u6d", 0x10000, RomSource.Even), new("macplus", "342-0342-b.u8d", 0x10000, RomSource.Odd),
             new("macplus", "341-0332-a.bin", 1024, RomSource.StandIn)], 800),
        new(0x28BA4E50, "mac512k", 0x10000,
            [new("mac512k", "342-0220-b.u6d", 0x8000, RomSource.Even), new("mac512k", "342-0221-b.u8d", 0x8000, RomSource.Odd),
             new("mac512k", "ip8021h_2173.bin", 1024, RomSource.StandIn)], SingleSidedDisk),
        new(0x9779D2C4, "macii", 0x40000,
            [new("macii", "9779d2c4.rom", 0x40000, RomSource.Whole), new("macii", "97851db6.rom", 0x40000, RomSource.StandIn),
             new("nb_mdc824", "3410868.bin", 0x8000, RomSource.Beside, 0x57F925FA),
             new("adbmodem", "342s0440-b.bin", 1024, RomSource.Beside, 0xCFFB33EB)], 800, Colour: true,
            // MAME fits the Mac II with one floppy drive: the test disk goes in a second. It starts from a hard disk,
            // since System 4.2, Excel 1.5 and a printer driver or two overflow an 800K floppy.
            Options: ["-fdc:1", "35dd"], HardDisk: true),
    ];

    // MAME's set for the ROM's Mac, in a folder of its own for each part under the folder given. Returns the Mac.
    private static MacModel WriteRoms(string rom, string roms)
    {
        byte[] bytes = File.ReadAllBytes(rom);
        uint checksum = bytes.Length >= 4 ? System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(bytes) : 0;
        var model = Array.Find(Models, m => m.Checksum == checksum && bytes.Length >= m.RomSize)
            ?? throw new InvalidOperationException($"{rom} is not the Mac Plus ROM (128K, checksum 4D1F8172), the 512K's (64K, 28BA4E50) or the Mac II's (256K, 9779D2C4).");

        foreach (var file in model.Files)
        {
            byte[] data = file.Source switch
            {
                RomSource.Whole => bytes[..model.RomSize],
                RomSource.Even or RomSource.Odd => Interleaved(bytes, file.Size, file.Source == RomSource.Odd ? 1 : 0),
                RomSource.Beside => Beside(rom, file),
                _ => new byte[file.Size],
            };
            string folder = Path.Combine(roms, file.Folder);
            Directory.CreateDirectory(folder);
            File.WriteAllBytes(Path.Combine(folder, file.Name), data);
        }

        return model;

        static byte[] Interleaved(byte[] bytes, int size, int phase)
        {
            var half = new byte[size];
            for (int i = 0; i < size; i++)
            {
                half[i] = bytes[2 * i + phase];
            }

            return half;
        }
    }

    // The Mac II's parameter RAM as its ROM leaves it after a first start (MAME's nvram/macii/rtc), with the video card's
    // mode set. The card's slot record starts at 0x46: its board ID, 0x0027, then the mode it starts in, 0x80 for 1 bit
    // per pixel up to 0x83 for 8, which the Monitors control panel saves.
    private const int VideoCardMode = 0x48;

    private static byte[] MacIIParameterRam(int depth)
    {
        var pram = new byte[256];
        foreach (var (offset, bytes) in (ReadOnlySpan<(int, string)>)[(0x01, "804F48"), (0x08, "0388004C4E754D63A8"), (0x14, "CC0ACC0A"), (0x1D, "0263"), (0x47, "2780B6B600FF"), (0x77, "01FFFFFFDF")])
        {
            Convert.FromHexString(bytes).CopyTo(pram, offset);
        }

        pram[VideoCardMode] = (byte)(0x80 + System.Numerics.BitOperations.Log2((uint)depth));
        return pram;
    }

    // A device's ROM, from the ROM's folder or the nearest folder above holding a file of its name.
    private static byte[] Beside(string rom, RomFile file)
    {
        for (var folder = new FileInfo(rom).Directory; folder is not null; folder = folder.Parent)
        {
            string path = Path.Combine(folder.FullName, file.Name);
            if (File.Exists(path))
            {
                byte[] data = File.ReadAllBytes(path);
                if (data.Length != file.Size || Crc32.Compute(data) != file.Crc)
                {
                    throw new InvalidOperationException($"{path} is not MAME's {file.Folder} ROM ({file.Size:N0} bytes, CRC-32 {file.Crc:x8}).");
                }

                return data;
            }
        }

        throw new InvalidOperationException($"The Mac II needs {file.Name} ({file.Folder}, {file.Size:N0} bytes, CRC-32 {file.Crc:x8}) in the ROM's folder or a folder above it.");
    }

    private static string Script(string application, string volume, int testDrive, FinderIcon? icon, bool colour, string? insert, List<(string Title, string File)> captures, List<(string Title, int X1, int Y1, int X2, int Y2)> drags, List<(string File, string Window, string Cell, string Text)> typing, RunSettings settings)
    {
        static string Quote(string text) => "\"" + string.Concat(text.Select(c => c is '\\' or '"' || c < ' ' || c > '~' ? $"\\{(int)c:D3}" : c.ToString())) + "\"";
        var config = new StringBuilder();
        config.AppendLine("CONFIG = {");
        config.AppendLine($"  application = {Quote(application)},");
        config.AppendLine($"  volume = {Quote(volume)},");
        config.AppendLine($"  drive = {testDrive.ToString(CultureInfo.InvariantCulture)},");
        config.AppendLine($"  colour = {(colour ? "true" : "false")},");
        if (insert is not null)
        {
            config.AppendLine($"  insert = {Quote(insert)},");
        }

        if (icon is not null)
        {
            config.AppendLine(CultureInfo.InvariantCulture, $"  finder = {{ window = {Quote(MacRoman(icon.Window))}, h = {icon.H}, v = {icon.V} }},");
        }

        config.AppendLine($"  driver = {Quote(ExcelTest.DriverName)},");
        config.AppendLine($"  finished = {Quote(ExcelTest.FinishedAlert)},");
        config.AppendLine($"  timeout = {settings.Timeout.ToString(CultureInfo.InvariantCulture)},");
        config.AppendLine($"  auto_open = {(RunsAutoOpen(settings.Excel) ? "true" : "false")},");
        config.AppendLine($"  captures = {{ {string.Join(", ", captures.Take(settings.Capture.Length).Select(c => Quote(MacRoman(c.Title))))} }},");
        config.AppendLine($"  modal = {{ {string.Join(", ", captures.Skip(settings.Capture.Length).Select((c, i) => ModalEntry(c.Title, settings.Capture.Length + i + 1)))} }},");
        config.AppendLine($"  memory = {(settings.Memory ? "true" : "false")},");
        config.AppendLine("  steps = {");
        foreach (string step in settings.Then)
        {
            if (step == "suspend")
            {
                config.AppendLine("    { suspend = true },");
            }
            else if (step.Length == 1 && char.IsAsciiLetter(step[0]))
            {
                // Excel takes a macro's shortcut by the character Option makes of the letter on the US keyboard.
                char letter = char.ToLowerInvariant(step[0]);
                config.AppendLine($"    {{ key = {Quote(letter.ToString())}, char = {Quote(((char)OptionCharacters[letter - 'a']).ToString())} }},");
            }
            else
            {
                throw new ArgumentException($"--then takes a letter or suspend, not {step}.");
            }
        }

        config.AppendLine("  },");

        config.AppendLine($"  tty = {(settings.Tty is null ? "false" : "true")},");
        config.AppendLine($"  clicks = {{ {string.Join(", ", settings.Click.Select(c => Quote(MacRoman(c))))} }},");
        config.AppendLine($"  answers = {{ {string.Join(", ", settings.Answer.Select(c => Quote(MacRoman(c))))} }},");
        config.AppendLine("  drags = {");
        foreach (var (title, x1, y1, x2, y2) in drags)
        {
            config.AppendLine(CultureInfo.InvariantCulture, $"    {{ window = {Quote(MacRoman(title))}, x1 = {x1}, y1 = {y1}, x2 = {x2}, y2 = {y2} }},");
        }

        config.AppendLine("  },");
        config.AppendLine("  typing = {");
        foreach (var (_, window, cell, text) in typing)
        {
            config.AppendLine($"    {{ window = {Quote(MacRoman(window))}, cell = {Quote(cell)}, text = {Quote(MacRoman(text))} }},");
        }

        config.AppendLine("  },");
        config.AppendLine("}");
        using var stream = typeof(RunCommand).Assembly.GetManifestResourceStream("excel-test.lua")
            ?? throw new InvalidOperationException("excel-test.lua is not embedded in the dumper.");
        using var reader = new StreamReader(stream);
        return config + reader.ReadToEnd();
    }

    // The Mac Roman character Option and each letter a to z make on the US keyboard (the accents' dead keys give the
    // accent itself).
    private static ReadOnlySpan<byte> OptionCharacters =>
    [
        0x8C, 0xBA, 0x8D, 0xB6, 0xAB, 0xC4, 0xA9, 0xFA, 0xF6, 0xC6, 0xFB, 0xC2, 0xB5,
        0xF7, 0xBF, 0xB9, 0xCF, 0xA8, 0xA7, 0xA0, 0xAC, 0xC3, 0xB7, 0xC5, 0xB4, 0xBD,
    ];

    // Lua strings are bytes: the titles go in as Mac Roman, as the Mac holds them.
    private static string MacRoman(string text)
    {
        return string.Concat(MacOSRoman.MacRoman.GetBytes(text).Select(b => (char)b));
    }

    // A raw 400K or 800K disk as MAME's flux image beside it, or the disk itself if it is neither.
    private static string ToFlux(string disk)
    {
        if (!MameFloppyImage.IsRawDisk(new FileInfo(disk).Length))
        {
            return disk;
        }

        string flux = Path.ChangeExtension(disk, ".mfi");
        File.WriteAllBytes(flux, MameFloppyImage.FromRaw(File.ReadAllBytes(disk)));
        return flux;
    }

    // The sectors MAME left in a flux image, back into the raw disk it was made from. A sector that cannot be read is
    // left as zeros, as MAME would leave it, and named.
    private static void FromFlux(string flux, string disk)
    {
        if (flux == disk)
        {
            return;
        }

        var (raw, unreadable, _) = MameFloppyImage.ToRaw(File.ReadAllBytes(flux));
        File.WriteAllBytes(disk, raw);
        foreach (var place in unreadable)
        {
            AnsiConsole.MarkupLine($"[yellow]Track {place.Track} side {place.Head} sector {place.Sector} of {Markup.Escape(Path.GetFileName(disk))} could not be read: it is left as zeros.[/]");
        }
    }

    private static int RunMame(RunSettings settings, string work, string boot, string disk, MacModel model)
    {
        var start = new ProcessStartInfo(settings.Mame)
        {
            WorkingDirectory = work,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        string[] arguments =
        [
            // The machine, then its slot options, which must come before the media they add (-flop2 on the Mac II).
            model.Machine, .. model.Options ?? [], "-rompath", Path.Combine(work, "roms"),
            // The Mac II starts from its hard disk, and the script puts the test disk in once Excel is running.
            .. model.HardDisk ? ["-hard", boot] : (string[])["-flop1", boot, "-flop2", disk],
            "-autoboot_script", Path.Combine(work, "excel-test.lua"),
            "-skip_gameinfo", "-sound", "none", "-nvram_directory", Path.Combine(work, "nvram"),
            "-cfg_directory", Path.Combine(work, "cfg"), "-snapshot_directory", Path.Combine(work, "snap"),
            "-seconds_to_run", (settings.Timeout + 60).ToString(CultureInfo.InvariantCulture),
        ];
        foreach (string argument in arguments)
        {
            start.ArgumentList.Add(argument);
        }

        // An RS-232 patch box on each serial port, whose CTS line the script drives (excel-test.lua).
        if (settings.Tty is not null)
        {
            foreach (string argument in (string[])["-printer", "patch", "-modem", "patch"])
            {
                start.ArgumentList.Add(argument);
            }
        }

        // Fully in the background: with -video none MAME's SDL layer still opens a blank window and registers as a
        // foreground app, taking focus, unless SDL_VIDEODRIVER and SDL_AUDIODRIVER are "dummy" (the -videodriver and
        // -audiodriver options alone are not enough). The script needs no host input: it posts its keys in memory.
        string[] background =
        [
            "-video", "none", "-nothrottle", "-videodriver", "dummy", "-audiodriver", "dummy",
            "-keyboardprovider", "none", "-mouseprovider", "none", "-joystickprovider", "none", "-lightgunprovider", "none",
        ];
        foreach (string argument in settings.Show ? ["-window"] : background)
        {
            start.ArgumentList.Add(argument);
        }

        if (!settings.Show)
        {
            start.Environment["SDL_VIDEODRIVER"] = "dummy";
            start.Environment["SDL_AUDIODRIVER"] = "dummy";
        }

        Process process;
        try
        {
            process = Process.Start(start) ?? throw new InvalidOperationException($"Could not start {settings.Mame}.");
        }
        catch (System.ComponentModel.Win32Exception e)
        {
            throw new InvalidOperationException($"Could not start {settings.Mame} ({e.Message}). Install MAME (brew install mame) or pass --mame.", e);
        }

        using var _ = process;
        var output = new StringBuilder();
        process.OutputDataReceived += (_, e) => { if (e.Data is not null) { lock (output) { output.AppendLine(e.Data); } } };
        process.ErrorDataReceived += (_, e) => { if (e.Data is not null) { lock (output) { output.AppendLine(e.Data); } } };
        process.BeginOutputReadLine();
        process.BeginErrorReadLine();
        process.WaitForExit();
        File.WriteAllText(Path.Combine(work, "mame.log"), output.ToString());
        return process.ExitCode;
    }

    // The screen as the script writes it (save_screen in excel-test.lua), as a PNG: one-bit greyscale for a 1-bit
    // screen, indexed colour with the screen's colour table for a deeper one. A rectangle "left top right bottom" crops
    // it to a window, title bar, frame and shadow included.
    private static byte[] ReadScreen(string path, string? rectangle)
    {
        byte[] dump = File.ReadAllBytes(path);
        if (!dump.AsSpan(0, 4).SequenceEqual("SCRN"u8))
        {
            throw new InvalidDataException($"{path} is not a screen the script saved.");
        }

        int width = System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(dump.AsSpan(4));
        int height = System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(dump.AsSpan(6));
        int depth = System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(dump.AsSpan(8));
        int stride = (width * depth + 7) / 8;
        if (depth is not (1 or 2 or 4 or 8) || width == 0 || height == 0
            || dump.Length < 10 + stride * height + (depth > 1 ? 3 << depth : 0))
        {
            throw new InvalidDataException($"{path} holds a {width} by {height} screen of depth {depth} in {dump.Length} bytes.");
        }

        int Pixel(int x, int y)
        {
            int bit = x * depth;
            return (dump[10 + y * stride + (bit >> 3)] >> (8 - depth - (bit & 7))) & ((1 << depth) - 1);
        }

        int left = 0, top = 0, right = width, bottom = height;
        bool topRight = false, bottomLeft = false;
        if (rectangle is not null)
        {
            var parts = rectangle.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(p => int.Parse(p, CultureInfo.InvariantCulture)).ToArray();
            (left, top, right, bottom) = (Math.Max(parts[0], 0), Math.Max(parts[1], 0), Math.Min(parts[2], width), Math.Min(parts[3], height));
            topRight = parts[1] >= 0 && parts[2] <= width;
            bottomLeft = parts[0] >= 0 && parts[3] <= height;
        }

        // The shadow is the frame moved 1 pixel right and down, so the top right and bottom left corners are the
        // desktop's: white (pixel value 0 in every standard table), as ExcelRenderer draws them. A window running off
        // the screen, such as Print Preview's, which fills it, keeps what the screen has there.
        int w = right - left, h = bottom - top;
        bool Corner(int x, int y) => (topRight && x == w - 1 && y == 0) || (bottomLeft && x == 0 && y == h - 1);
        if (depth == 1)
        {
            var bitmap = new MonoBitmap(w, h);
            for (int y = 0; y < h; y++)
            {
                for (int x = 0; x < w; x++)
                {
                    bitmap[x, y] = !Corner(x, y) && Pixel(left + x, top + y) != 0;
                }
            }

            return bitmap.ToPng();
        }

        var pixels = new byte[w * h];
        for (int y = 0; y < h; y++)
        {
            for (int x = 0; x < w; x++)
            {
                pixels[y * w + x] = Corner(x, y) ? (byte)0 : (byte)Pixel(left + x, top + y);
            }
        }

        return IndexedPng.Write(w, h, pixels, dump.AsSpan(10 + stride * height, 3 << depth));
    }
}
