using System.ComponentModel;
using MacExcelReader;
using MacExcelReader.Rendering;
using Spectre.Console;
using Spectre.Console.Cli;

sealed class RenderSettings : FileSettings
{
    [CommandOption("-o|--output <FILE>")]
    [Description("The PNG to write. Defaults to the input's name with .png.")]
    public string? Output { get; init; }

    [CommandOption("-s|--system <FILE>")]
    [Description("Where Excel's fonts come from: an MFS or HFS disk image with a System file (such as Excel 1.00's Data disk), " +
        "or a System file's resource fork (on macOS, SYSTEM/..namedfork/rsrc). Defaults to $MACEXCEL_SYSTEM.")]
    public string? System { get; init; }

    [CommandOption("-w|--window <N>")]
    [Description("Which saved window to draw: 0 (the default) is the front one.")]
    public int Window { get; init; }

    [CommandOption("--no-frame")]
    [Description("Draw only the window's contents, without its title bar and border.")]
    public bool NoFrame { get; init; }

    [CommandOption("--no-selection")]
    [Description("Leave out the selection and active cell.")]
    public bool NoSelection { get; init; }

    [CommandOption("--title <TITLE>")]
    [Description("The title bar's text. Defaults to the file's name.")]
    public string? Title { get; init; }

    [CommandOption("--size <WIDTHxHEIGHT>")]
    [Description("The window's content size in pixels, instead of the size it was saved with.")]
    public string? Size { get; init; }

    [CommandOption("--preview <PAGE>")]
    [Description("Draw the release's Print Preview window for this page (from 1) instead of the sheet's window, " +
        "with --title as the title the header's &f prints. --pages lists the pages.")]
    public int? Preview { get; init; }

    [CommandOption("--screen <WIDTHxHEIGHT>")]
    [Description("With --preview, the Mac's screen: 512x342 (a Mac Plus, the default) or 640x480 (a Mac II).")]
    public string? Screen { get; init; }

    [CommandOption("--pages")]
    [Description("List the pages the sheet prints on, in the order Excel prints them, and draw nothing.")]
    public bool Pages { get; init; }

    [CommandOption("--tty")]
    [Description("Print the sheet as Excel does to a TTY printer, with --title as the title the header's &f prints: " +
        "the lines on the console, or with -o the bytes Excel sends out of the serial port. With --pages, its pages.")]
    public bool Tty { get; init; }

    [CommandOption("--excel <VERSION>")]
    [Description("Draw a sheet or chart as this release does: 1.0 (the default), 1.01, 1.03, 1.04, 1.06 or 1.5.")]
    public string Excel { get; init; } = "1.0";

    [CommandOption("--colour")]
    [Description("Draw a sheet or chart as Excel 1.5 shows it on a colour screen (a Mac II at 256 colours), as an " +
        "indexed PNG of Excel's eight colours. Implies --excel 1.5.")]
    public bool Colour { get; init; }

    [CommandOption("--depth <BITS>")]
    [Description("With --colour, the Mac II screen's depth: 1, 2, 4 or 8 bits a pixel (the default, 256 colours). " +
        "At 4 bits the colours are the 16-colour table's; below it Excel draws in black and white.")]
    public int Depth { get; init; } = MacExcelReader.Rendering.ColourBitmap.DefaultDepth;

    [CommandOption("--rom <ROM>")]
    [Description("The Mac ROM whose Font Manager and QuickDraw draw a font size the System has no bitmap for: 128K " +
        "(the Mac Plus's, the default), 64K (the 512K Mac's) or MacII (the default with --colour or --screen 640x480).")]
    public string? Rom { get; init; }

    [CommandOption("--scale <N>")]
    [Description("Enlarge each pixel to N × N in the PNG (default 1).")]
    public int Scale { get; init; } = 1;
}

sealed class RenderCommand : Command<RenderSettings>
{
    static ExcelVersion Release(RenderSettings settings) => settings.Excel switch
    {
        "1.5" => ExcelVersion.Excel150,
        "1.04" or "1.06" => ExcelVersion.Excel104,
        "1.03" => ExcelVersion.Excel103,
        "1.01" => ExcelVersion.Excel101,
        _ => ExcelVersion.Excel100,
    };

    // The text a TTY printer gets: to a file as sent, or on the console a line at a time, its control characters shown.
    static int PrintTty(RenderSettings settings)
    {
        byte[] text = ExcelTtyPrinter.Print(ExcelDocument.Load(settings.Input), new ExcelPrintPreviewOptions
        {
            Window = settings.Window,
            Title = settings.Title ?? Path.GetFileName(settings.Input),
            Version = Release(settings),
        });

        if (settings.Output is { } output)
        {
            File.WriteAllBytes(output, text);
            AnsiConsole.MarkupLineInterpolated($"Wrote {output} ({text.Length:N0} bytes)");
            return 0;
        }

        var line = new System.Text.StringBuilder();
        foreach (byte b in text)
        {
            switch (b)
            {
                case (byte)'\n':
                    Console.WriteLine(line.ToString());
                    line.Clear();
                    break;
                case (byte)'\r':
                    break;
                case < 0x20 or 0x7F:
                    line.Append($"<{b:X2}>");
                    break;
                default:
                    line.Append((char)b);
                    break;
            }
        }

        if (line.Length > 0)
        {
            Console.WriteLine(line.ToString());
        }

        return 0;
    }

    public override int Execute(CommandContext context, RenderSettings settings, CancellationToken cancellationToken)
    {
        if (settings.Tty && !settings.Pages)
        {
            return PrintTty(settings);
        }

        if (settings.Pages)
        {
            var sheet = ExcelDocument.Load(settings.Input);
            var pages = settings.Tty ? ExcelTtyPrinter.GetPages(sheet, settings.Window) : ExcelPrintPreview.GetPages(sheet, settings.Window);
            foreach (var page in pages)
            {
                AnsiConsole.WriteLine($"Page {page.Number}: rows {page.FirstRow + 1}–{page.LastRow + 1}, columns {page.FirstColumn + 1}–{page.LastColumn + 1}");
            }

            return 0;
        }

        string? system = settings.System ?? Environment.GetEnvironmentVariable("MACEXCEL_SYSTEM");
        if (system is null)
        {
            AnsiConsole.MarkupLine("[red]Excel's fonts are needed: pass --system with Excel 1.00's Data disk image or a System file's resource fork, or set MACEXCEL_SYSTEM.[/]");
            return 1;
        }

        var rom = settings.Rom?.ToUpperInvariant() switch
        {
            "64K" => MacRom.Rom64K,
            "MACII" => MacRom.MacII,
            "128K" => MacRom.Rom128K,
            null => settings.Colour || settings.Screen == "640x480" ? MacRom.MacII : MacRom.Rom128K,
            _ => (MacRom?)null,
        };
        if (rom is null)
        {
            AnsiConsole.MarkupLine("[red]--rom is 128K, 64K or MacII.[/]");
            return 1;
        }

        var fonts = LoadFonts(system, rom.Value);
        MonoBitmap bitmap;
        if (settings.Colour && (settings.Scale > 1 || settings.Preview is not null || settings.Pages || settings.Tty))
        {
            AnsiConsole.MarkupLine("[red]--colour draws a window at its own size: it cannot be combined with --scale, --preview, --pages or --tty.[/]");
            return 1;
        }

        if (settings.Depth is not (1 or 2 or ColourBitmap.ColourDepth or ColourBitmap.DefaultDepth))
        {
            AnsiConsole.MarkupLine("[red]--depth must be 1, 2, 4 or 8.[/]");
            return 1;
        }

        if (Program.IsChart(settings.Input))
        {
            if (settings.Colour)
            {
                return Write(MacExcelReader.Rendering.ChartRenderer.RenderColour(MacExcelReader.Charts.ChartDocument.Load(settings.Input), fonts,
                    !settings.NoFrame, settings.Title ?? Path.GetFileName(settings.Input), settings.Depth), settings);
            }

            // A chart's window, at the size it was saved.
            var release = Release(settings);
            bitmap = MacExcelReader.Rendering.ChartRenderer.Render(MacExcelReader.Charts.ChartDocument.Load(settings.Input), fonts,
                !settings.NoFrame, settings.Title ?? Path.GetFileName(settings.Input), release);
            return Write(bitmap, settings);
        }

        // Measured with the fonts it is drawn with, as Excel measures with its System's: on the 64K ROM a scaled size's
        // rows and widths differ from the metrics the library holds.
        var document = ExcelDocument.Load(settings.Input);
        document.Fonts = fonts;
        if (settings.Preview is { } preview)
        {
            var (screenWidth, screenHeight) = (ExcelPrintPreviewOptions.MacPlusScreenWidth, ExcelPrintPreviewOptions.MacPlusScreenHeight);
            if (settings.Screen is { } screen && screen.Split('x', 'X') is [var across, var down])
            {
                (screenWidth, screenHeight) = (int.Parse(across), int.Parse(down));
            }

            bitmap = ExcelPrintPreview.Render(document, fonts, preview, new ExcelPrintPreviewOptions
            {
                Window = settings.Window,
                Title = settings.Title ?? Path.GetFileName(settings.Input),
                Version = Release(settings),
                ScreenWidth = screenWidth,
                ScreenHeight = screenHeight,
            });
            return Write(bitmap, settings);
        }

        var options = new ExcelRenderOptions
        {
            Window = settings.Window,
            Frame = !settings.NoFrame,
            Selection = !settings.NoSelection,
            Title = settings.Title ?? Path.GetFileName(settings.Input),
            Version = Release(settings),
        };

        if (settings.Size is { } size)
        {
            var parts = size.Split('x', 'X');
            options.Width = int.Parse(parts[0]);
            options.Height = int.Parse(parts[1]);
        }

        if (settings.Colour)
        {
            return Write(ExcelRenderer.RenderColour(document, fonts, options, settings.Depth), settings);
        }

        bitmap = ExcelRenderer.Render(document, fonts, options);
        return Write(bitmap, settings);
    }

    private static int Write(ColourBitmap bitmap, RenderSettings settings)
    {
        string output = settings.Output ?? settings.Input + ".png";
        using (var stream = File.Create(output))
        {
            bitmap.WritePng(stream);
        }

        AnsiConsole.MarkupLine($"Wrote {Program.Escape(output)} ({bitmap.Width} × {bitmap.Height})");
        return 0;
    }

    private static int Write(MonoBitmap bitmap, RenderSettings settings)
    {
        if (settings.Scale > 1)
        {
            bitmap = Enlarge(bitmap, settings.Scale);
        }

        string output = settings.Output ?? settings.Input + ".png";
        using (var stream = File.Create(output))
        {
            bitmap.WritePng(stream);
        }

        AnsiConsole.MarkupLine($"Wrote {Program.Escape(output)} ({bitmap.Width} × {bitmap.Height})");
        return 0;
    }

    // The fonts of a System file: from an MFS or HFS disk image's System file, or from a resource fork on its own.
    internal static MacFontSet LoadFonts(string path, MacRom rom = MacRom.Rom128K)
    {
        byte[] bytes = File.ReadAllBytes(path);
        if (bytes.Length > 1026 && bytes[1024] == 0xD2 && bytes[1025] == 0xD7)
        {
            var (_, files) = MfsImage.Read(bytes);
            var file = files.FirstOrDefault(f => f.Name == "System" && f.Resource.Length > 0)
                ?? throw new InvalidOperationException($"{path} has no System file.");
            return MacFontSet.FromResourceFork(file.Resource, rom);
        }

        // An HFS disk, such as Excel 1.04's, whose System Excel 1.5 runs under.
        if (bytes.Length > 1026 && bytes[1024] == (byte)'B' && bytes[1025] == (byte)'D')
        {
            foreach (var (_, file) in HfsImage.Read(bytes))
            {
                if (file.Type == "ZSYS" && file.Name == "System")
                {
                    return MacFontSet.FromResourceFork(file.Resource, rom);
                }
            }

            throw new InvalidOperationException($"{path} has no System file.");
        }

        return MacFontSet.FromResourceFork(bytes, rom);
    }

    private static MonoBitmap Enlarge(MonoBitmap source, int scale)
    {
        var large = new MonoBitmap(source.Width * scale, source.Height * scale);
        for (int y = 0; y < large.Height; y++)
        {
            for (int x = 0; x < large.Width; x++)
            {
                large[x, y] = source[x / scale, y / scale];
            }
        }

        return large;
    }
}
