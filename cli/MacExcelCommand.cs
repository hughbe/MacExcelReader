using System.Reflection;

namespace MacExcelReader.Cli;

/// <summary>
/// The <c>macexcel</c> command. <c>macexcel convert</c> converts Excel 1.x for Macintosh worksheets, macro sheets and
/// charts to workbooks that Excel opens today, and lists what each conversion could not carry over.
/// </summary>
public static class MacExcelCommand
{
    /// <summary>The exit code when every document was converted.</summary>
    public const int Success = 0;

    /// <summary>The exit code when at least one document could not be converted.</summary>
    public const int SomeFailed = 1;

    /// <summary>The exit code when the command line is wrong.</summary>
    public const int UsageError = 2;

    private const string Help = """
        Usage: macexcel convert [options] <file or folder>...

        Converts Microsoft Excel 1.x for Macintosh documents to workbooks that Excel opens today:
        a worksheet to .xlsx, a macro sheet to .xlsm, and a chart to a workbook of one chart sheet.
        A folder converts every Excel 1.x document in it, and a name with * or ? every one that
        matches. Other files in a folder are skipped.

        Documents can also be inside MacBinary, BinHex or AppleSingle files, Disk Copy 4.2 and
        raw HFS or MFS disk images, and StuffIt archives, one inside another. The workbooks from a
        disk image or archive go in a folder named for it, keeping its folders.

        Options:
          -f, --format <xlsx|xls>  The format to write: xlsx (the default) or Excel 97-2003 xls.
          -o, --output <folder>    Write the workbooks to this folder. By default each goes beside
                                   its document.
          -r, --recursive          Convert the documents in the folders' subfolders too. With
                                   --output, each subfolder is kept.
          --attach-charts          Put each chart into the workbook of the sheet it plots when
                                   that sheet is converted too, instead of a workbook of its own.
          --no-chart-links         Give chart series from other documents only their values. For
                                   LibreOffice and Numbers, which draw nothing for a series whose
                                   cells are in another workbook.
          --overwrite              Replace workbooks that already exist.
          --report <file>          Also write what was converted, and everything each conversion
                                   could not carry over, to this CSV file.
          -h, --help               Show this help.
          --version                Show the version.

        Exit codes: 0 when every document was converted, 1 when one or more could not be, and 2
        when the command line is wrong.

        """;

    /// <summary>Runs the command.</summary>
    /// <param name="args">The command line, without the command's name.</param>
    /// <param name="output">Where the command reports what it converted.</param>
    /// <param name="error">Where the command reports a wrong command line.</param>
    /// <returns>The exit code: <see cref="Success"/>, <see cref="SomeFailed"/> or <see cref="UsageError"/>.</returns>
    public static int Run(string[] args, TextWriter output, TextWriter error)
    {
        ArgumentNullException.ThrowIfNull(args);
        ArgumentNullException.ThrowIfNull(output);
        ArgumentNullException.ThrowIfNull(error);
        switch (args.Length == 0 ? null : args[0])
        {
            case null:
                error.Write(Help);
                return UsageError;
            case "-h" or "--help" or "help":
                output.Write(Help);
                return Success;
            case "--version":
                output.WriteLine(Version);
                return Success;
            case "convert":
                break;
            default:
                error.WriteLine($"macexcel: unknown command '{args[0]}'. Run 'macexcel --help' for help.");
                return UsageError;
        }

        ConvertOptions options;
        try
        {
            options = ConvertOptions.Parse(args[1..]);
        }
        catch (UsageException e)
        {
            error.WriteLine($"macexcel: {e.Message} Run 'macexcel --help' for help.");
            return UsageError;
        }

        if (options.Help)
        {
            output.Write(Help);
            return Success;
        }

        return new Converter(options, output).Run();
    }

    private static string Version
    {
        get
        {
            string version = typeof(MacExcelCommand).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "";
            int metadata = version.IndexOf('+');
            return metadata < 0 ? version : version[..metadata];
        }
    }
}

/// <summary>A command line the command cannot run.</summary>
internal sealed class UsageException(string message) : Exception(message);

/// <summary>The options of <c>macexcel convert</c>.</summary>
internal sealed class ConvertOptions
{
    public List<string> Inputs { get; } = [];

    public bool Xls { get; private set; }

    public string? OutputFolder { get; private set; }

    public bool Recursive { get; private set; }

    public bool AttachCharts { get; private set; }

    public bool LinkChartSeries { get; private set; } = true;

    public bool Overwrite { get; private set; }

    public string? Report { get; private set; }

    public bool Help { get; private set; }

    public static ConvertOptions Parse(string[] args)
    {
        var options = new ConvertOptions();
        bool optionsEnded = false;
        for (int i = 0; i < args.Length; i++)
        {
            string arg = args[i];
            if (optionsEnded || arg.Length < 2 || arg[0] != '-')
            {
                options.Inputs.Add(arg);
                continue;
            }

            // An option's value follows it, or comes after '=' in the same argument (--format=xls).
            string name = arg;
            string? value = null;
            int equals = arg.IndexOf('=');
            if (arg.StartsWith("--", StringComparison.Ordinal) && equals > 0)
            {
                (name, value) = (arg[..equals], arg[(equals + 1)..]);
            }

            string Value()
            {
                if (value is not null)
                {
                    return value;
                }

                if (i + 1 >= args.Length)
                {
                    throw new UsageException($"The option {name} needs a value.");
                }

                return args[++i];
            }

            switch (name)
            {
                case "--":
                    optionsEnded = true;
                    break;
                case "-f" or "--format":
                    options.Xls = Value().ToLowerInvariant() switch
                    {
                        "xlsx" or "xlsm" => false,
                        "xls" => true,
                        var other => throw new UsageException($"Unknown format '{other}': use xlsx or xls."),
                    };
                    break;
                case "-o" or "--output":
                    options.OutputFolder = Value();
                    break;
                case "-r" or "--recursive":
                    options.Recursive = true;
                    break;
                case "--attach-charts":
                    options.AttachCharts = true;
                    break;
                case "--no-chart-links":
                    options.LinkChartSeries = false;
                    break;
                case "--overwrite":
                    options.Overwrite = true;
                    break;
                case "--report":
                    options.Report = Value();
                    break;
                case "-h" or "--help":
                    options.Help = true;
                    break;
                default:
                    throw new UsageException($"Unknown option '{name}'.");
            }

            if (value is not null && name is "-r" or "--recursive" or "--attach-charts" or "--no-chart-links" or "--overwrite" or "--help")
            {
                throw new UsageException($"The option {name} takes no value.");
            }
        }

        if (options.Inputs.Count == 0 && !options.Help)
        {
            throw new UsageException("Name the documents or folders to convert.");
        }

        return options;
    }
}
