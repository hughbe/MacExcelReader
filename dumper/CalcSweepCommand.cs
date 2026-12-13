using System.ComponentModel;
using System.Text;
using Spectre.Console;
using Spectre.Console.Cli;
using MacExcelReader;

sealed class CalcSweepSettings : CommandSettings
{
    [CommandArgument(0, "<output>")]
    [Description("The formula list to write, for the sheet command with --worksheet.")]
    public required string Output { get; init; }

    [CommandOption("--excel <VERSION>")]
    [Description("The functions to sweep: those of Excel 1.0 (1.00–1.03, the default) or of 1.5.")]
    public string Excel { get; init; } = "1.0";

    [CommandOption("--no-operators")]
    [Description("Leave out the operators, swept over every pair of a smaller set of values.")]
    public bool NoOperators { get; init; }

    [CommandOption("--random <SEED>")]
    [Description("Write random formulas from this seed instead: functions nested in one another and in operators, their arguments the sweep's values and working calls. With --macros, random macro commands one after another.")]
    public int? Random { get; init; }

    [CommandOption("--macros")]
    [Description("Sweep the macro commands and macro-sheet functions instead, on a macro sheet whose Go macro opens a new worksheet for them to act on.")]
    public bool Macros { get; init; }

    [CommandOption("--charts")]
    [Description("With --macros, sweep the chart commands instead, with a chart of the new worksheet's J1:L5 in front; each sheet saves the chart as Chart NN saved once its commands have run.")]
    public bool Charts { get; init; }

    [CommandOption("--count <N>")]
    [Description("How many random formulas to write (600).")]
    public int Count { get; init; } = 600;
}

/// <summary>
/// Writes a formula list that sweeps every worksheet function systematically: each argument in turn, and one more
/// than the call needs where the function takes it, is given each of a fixed set of values of every type (numbers
/// at the edges Excel's code tests, text, logical and error values, references to cells of each type, ranges,
/// intersections, unions and arrays, and nothing), the other arguments keeping a call that works. Then each operator
/// over every pair of a smaller set. Excel recalculates the sheets built from it, and CalculatorTests compares every
/// result with ExcelCalculator's (docs/Testing.md, "Sweeping the calculator").
/// </summary>
sealed class CalcSweepCommand : Command<CalcSweepSettings>
{
    // The cells the formulas refer to: a value of every type in D1:D8, numbers and text in E1:E4, a second vector in
    // F1:F3, a database in J1:L5 with its criteria in N1:N2, and a table in P1:R2 for HLOOKUP. H1 is empty.
    private static readonly string[] s_setup =
    [
        "recalc 1",
        "value D1 5", "value D2 -2.5", "value D3 abc", "value D4 TRUE", "value D5 12", "value D6 0", "value D7 1/2/84", "value D8 FALSE",
        "value E1 1", "value E2 2", "value E3 3", "value E4 x",
        "value F1 2", "value F2 4", "value F3 7",
        "value J1 Name", "value K1 Qty", "value L1 Price",
        "value J2 a", "value K2 1", "value L2 2.5",
        "value J3 b", "value K3 3", "value L3 4",
        "value J4 c", "value K4 5", "value L4 -1",
        "value J5 d", "value K5 7", "value L5 10",
        "value N1 Qty", "value N2 >2",
        "value P1 1", "value Q1 2", "value R1 3", "value P2 a", "value Q2 b", "value R2 c",
    ];

    // A call of each function that works, whose arguments the sweep replaces one at a time. Functions of no
    // arguments have nothing to sweep, and RAND and NOW change with every recalculation.
    private static readonly Dictionary<string, string[]> s_calls = new(StringComparer.Ordinal)
    {
        ["COUNT"] = ["D1:D8", "1"],
        ["IF"] = ["TRUE", "1", "2"],
        ["ISNA"] = ["1"],
        ["ISERROR"] = ["1"],
        ["SUM"] = ["1", "2"],
        ["AVERAGE"] = ["1", "2"],
        ["MIN"] = ["1", "2"],
        ["MAX"] = ["1", "2"],
        ["ROW"] = ["D2"],
        ["COLUMN"] = ["E1"],
        ["NPV"] = ["0.1", "1", "2"],
        ["STDEV"] = ["1", "2"],
        ["DOLLAR"] = ["1234.567", "1"],
        ["FIXED"] = ["1234.567", "1"],
        ["SIN"] = ["1"], ["COS"] = ["1"], ["TAN"] = ["1"], ["ATAN"] = ["1"], ["SQRT"] = ["2"], ["EXP"] = ["1"],
        ["LN"] = ["2"], ["LOG10"] = ["2"], ["ABS"] = ["-2"], ["INT"] = ["2.5"], ["SIGN"] = ["-2"],
        ["ROUND"] = ["2.567", "1"],
        ["LOOKUP"] = ["2", "E1:E3", "F1:F3"],
        ["INDEX"] = ["D1:E3", "2", "1", "1"],
        ["REPT"] = ["\"ab\"", "3"],
        ["MID"] = ["\"abcdef\"", "2", "3"],
        ["LEN"] = ["\"abc\""],
        ["VALUE"] = ["\"3\""],
        ["AND"] = ["TRUE", "FALSE"],
        ["OR"] = ["TRUE", "FALSE"],
        ["NOT"] = ["FALSE"],
        ["MOD"] = ["7", "3"],
        ["DCOUNT"] = ["J1:L5", "\"Price\"", "N1:N2"],
        ["DSUM"] = ["J1:L5", "\"Price\"", "N1:N2"],
        ["DAVERAGE"] = ["J1:L5", "\"Price\"", "N1:N2"],
        ["DMIN"] = ["J1:L5", "\"Price\"", "N1:N2"],
        ["DMAX"] = ["J1:L5", "\"Price\"", "N1:N2"],
        ["DSTDEV"] = ["J1:L5", "\"Price\"", "N1:N2"],
        ["VAR"] = ["1", "2"],
        ["DVAR"] = ["J1:L5", "\"Price\"", "N1:N2"],
        ["TEXT"] = ["1234.5", "\"0.00\""],
        ["LINEST"] = ["F1:F3", "E1:E3"],
        ["TREND"] = ["F1:F3", "E1:E3", "4"],
        ["LOGEST"] = ["F1:F3", "E1:E3"],
        ["GROWTH"] = ["F1:F3", "E1:E3", "4"],
        ["PV"] = ["0.1", "10", "100", "0", "0"],
        ["FV"] = ["0.1", "10", "100", "0", "0"],
        ["NPER"] = ["0.1", "-100", "1000", "0", "0"],
        ["PMT"] = ["0.1", "10", "1000", "0", "0"],
        ["RATE"] = ["10", "-100", "1000", "0", "0", "0.1"],
        ["MIRR"] = ["{-100,50,60}", "0.1", "0.12"],
        ["IRR"] = ["{-100,50,60}", "0.1"],
        ["MATCH"] = ["2", "E1:E3", "1"],
        ["DATE"] = ["1984", "1", "2"],
        ["TIME"] = ["12", "30", "15"],
        ["DAY"] = ["30000.75"], ["MONTH"] = ["30000.75"], ["YEAR"] = ["30000.75"], ["WEEKDAY"] = ["30000.75"],
        ["HOUR"] = ["30000.75"], ["MINUTE"] = ["30000.75"], ["SECOND"] = ["30000.75"],
        ["AREAS"] = ["D1:E2"],
        ["ROWS"] = ["D1:E3"],
        ["COLUMNS"] = ["D1:E3"],
        ["SEARCH"] = ["\"b\"", "\"abc\"", "1"],
        ["TRANSPOSE"] = ["{1,2,3}"],
        ["TYPE"] = ["1"],
        ["ATAN2"] = ["1", "2"],
        ["ASIN"] = ["0.5"], ["ACOS"] = ["0.5"],
        ["CHOOSE"] = ["2", "\"a\"", "\"b\""],
        ["HLOOKUP"] = ["2", "P1:R2", "2"],
        ["VLOOKUP"] = ["3", "K2:L5", "2"],
        ["ISREF"] = ["D1"],
        ["SLN"] = ["1000", "100", "5"],
        ["SYD"] = ["1000", "100", "5", "1"],
        ["DDB"] = ["1000", "100", "5", "1"],
        ["IPMT"] = ["0.1", "2", "10", "1000", "0", "0"],
        ["PPMT"] = ["0.1", "2", "10", "1000", "0", "0"],
        ["REPLACE"] = ["\"abcdef\"", "2", "3", "\"x\""],
        ["SUBSTITUTE"] = ["\"abcabc\"", "\"b\"", "\"x\"", "2"],
        ["CODE"] = ["\"a\""],
        ["FIND"] = ["\"b\"", "\"abc\"", "1"],
        ["MDETERM"] = ["{1,2;3,4}"],
        ["MINVERSE"] = ["{1,2;3,4}"],
        ["MMULT"] = ["{1,2;3,4}", "{1;2}"],
        ["LOG"] = ["100", "10"],
        ["CHAR"] = ["65"],
        ["LOWER"] = ["\"AbC\""], ["UPPER"] = ["\"AbC\""], ["PROPER"] = ["\"ab cd\""],
        ["LEFT"] = ["\"abc\"", "2"], ["RIGHT"] = ["\"abc\"", "2"],
        ["EXACT"] = ["\"a\"", "\"a\""],
        ["TRIM"] = ["\" a  b \""],
        ["ISERR"] = ["1"], ["ISTEXT"] = ["1"], ["ISNUMBER"] = ["1"], ["ISBLANK"] = ["1"], ["ISNONTEXT"] = ["1"], ["ISLOGICAL"] = ["1"],
        ["T"] = ["1"], ["N"] = ["1"],
        ["DATEVALUE"] = ["\"1/2/84\""],
        ["TIMEVALUE"] = ["\"12:30\""],
        ["CLEAN"] = ["\"abc\""],
        ["COUNTA"] = ["D1:D8", "1"],
        ["PRODUCT"] = ["2", "3"],
        ["FACT"] = ["5"],
        ["TRUNC"] = ["2.7"],
        ["DPRODUCT"] = ["J1:L5", "\"Price\"", "N1:N2"],
        ["DCOUNTA"] = ["J1:L5", "\"Price\"", "N1:N2"],
        ["STDEVP"] = ["1", "2"],
        ["DSTDEVP"] = ["J1:L5", "\"Price\"", "N1:N2"],
        ["VARP"] = ["1", "2"],
        ["DVARP"] = ["J1:L5", "\"Price\"", "N1:N2"],
        ["INDIRECT"] = ["\"D1\"", "TRUE"],
        ["CELL"] = ["\"type\"", "D1"],
    };

    // A call of each macro command and macro-sheet function that works, for --macros. `!` references are to the new
    // worksheet Go opens, others to the macro sheet's own cells, which hold the same values. Left out: the macro's own
    // flow (GOTO, RETURN, FOR and the like), anything that asks the user, waits, opens, closes, saves, prints or deletes
    // files, changes the menus Driver is run from, switches the active window or sets a global (A1.R1C1, CALCULATION,
    // PRECISION), SET.VALUE, which would change the cells the sweep refers to, PROTECT.DOCUMENT, after which every
    // command fails, and WINDOWS, DOCUMENTS, FILES and DIRECTORY, which depend on the disk the run is on.
    private static readonly Dictionary<string, string[]> s_macroCalls = new(StringComparer.Ordinal)
    {
        ["COLUMN.WIDTH"] = ["10"],
        ["FORMULA"] = ["5"],
        ["OFFSET"] = ["D1", "1", "1"],
        ["ABSREF"] = ["\"R[1]C[1]\"", "D1"],
        ["RELREF"] = ["E2", "D1"],
        ["FORMAT.NUMBER"] = ["\"0.00\""],
        ["ALIGNMENT"] = ["2"],
        ["STYLE"] = ["TRUE", "FALSE"],
        ["BORDER"] = ["1", "0", "0", "0", "0"],
        ["CELL.PROTECTION"] = ["TRUE", "FALSE"],
        ["CLEAR"] = ["2"],
        ["EDIT.DELETE"] = ["1"],
        ["INSERT"] = ["1"],
        ["CUT"] = [],
        ["COPY"] = [],
        ["PASTE"] = [],
        ["FILL.RIGHT"] = [],
        ["FILL.DOWN"] = [],
        ["SELECT"] = ["!D1:E2", "!D1"],
        ["DEFINE.NAME"] = ["\"nm\"", "!D1"],
        ["ECHO"] = ["TRUE"],
        ["DELETE.NAME"] = ["\"nm\""],
        ["SELECT.LAST.CELL"] = [],
        ["SHOW.ACTIVE.CELL"] = [],
        ["DISPLAY"] = ["FALSE", "TRUE", "TRUE"],
        ["FONT"] = ["\"Geneva\"", "10"],
        ["ACTIVATE"] = ["\"Nope\""],
        ["SET.NAME"] = ["\"nm2\"", "1"],
        ["CALLER"] = [],
        ["PASTE.SPECIAL"] = ["1", "1", "FALSE"],
        ["UNDO"] = [],
        ["CREATE.NAMES"] = ["TRUE", "FALSE"],
        ["FORMULA.FIND"] = ["\"abc\"", "1", "2", "1", "1"],
        ["EXTRACT"] = ["FALSE"],
        ["SET.DATABASE"] = [],
        ["SET.CRITERIA"] = [],
        ["SORT"] = ["1", "!D1", "1"],
        ["DATA.SERIES"] = ["2", "1", "1", "1"],
        ["TABLE"] = ["!D1"],
        ["CALCULATE.NOW"] = [],
        ["FORMULA.GOTO"] = ["!D1"],
        ["SET.PRINT.AREA"] = [],
        ["SET.PRINT.TITLES"] = [],
        ["SET.PAGE.BREAK"] = [],
        ["REMOVE.PAGE.BREAK"] = [],
        ["DELETE.FORMAT"] = ["\"0.00\""],
        ["DEREF"] = ["D1"],
        ["MESSAGE"] = ["TRUE", "\"x\""],
        ["HLINE"] = ["1"],
        ["VLINE"] = ["1"],
        ["HPAGE"] = ["1"],
        ["VPAGE"] = ["1"],
        ["VSCROLL"] = ["0.5"],
        ["HSCROLL"] = ["0.5"],
        ["FORMULA.FIND.NEXT"] = [],
        ["FORMULA.FIND.PREV"] = [],
        ["DATA.FIND.NEXT"] = [],
        ["DATA.FIND.PREV"] = [],
        ["GALLERY.AREA"] = ["1"],
        ["GALLERY.LINE"] = ["1"],
        ["GALLERY.SCATTER"] = ["1"],
        ["GALLERY.COLUMN"] = ["1"],
        ["GALLERY.BAR"] = ["1"],
        ["GALLERY.PIE"] = ["1"],
        ["COMBINATION"] = ["1"],
        ["MAIN.CHART.TYPE"] = ["1"],
        ["OVERLAY.CHART.TYPE"] = ["1"],
        ["COPY.CHART"] = ["1"],
        ["COPY.PICTURE"] = [],
        ["LEGEND"] = ["TRUE"],
        ["PREFERRED"] = [],
        ["SELECT.CHART"] = [],
        ["ACTIVE.CELL"] = [],
        ["SELECTION"] = [],
        ["LINKS"] = [],
        ["BEEP"] = [],
        ["GET.FORMULA"] = ["!D1"],
        ["GET.NAME"] = ["\"nm2\""],
        ["FORMULA.ARRAY"] = ["5"],
        ["FORMULA.FILL"] = ["5"],
        ["MOVE"] = ["10", "40"],
        ["SIZE"] = ["300", "200"],
        ["FULL"] = ["FALSE"],
        ["CANCEL.COPY"] = [],
        ["UNLOCKED.NEXT"] = [],
        ["UNLOCKED.PREV"] = [],
        ["GET.CELL"] = ["1", "!D1"],
        ["GET.DOCUMENT"] = ["3"],
        ["GET.WINDOW"] = ["3"],
        ["GET.WORKSPACE"] = ["1"],
        ["GET.DEF"] = ["\"=$D$1\""],
        ["GET.BAR"] = [],
        ["SPLIT"] = ["1", "1"],
        ["FREEZE.PANES"] = ["FALSE"],
        ["REFTEXT"] = ["!D1", "TRUE"],
        ["TEXTREF"] = ["\"D1\"", "TRUE"],
    };

    // Go's first cell, in a column the sweep's cells leave free.
    private const string GoColumn = "T";

    // The values each argument is given in turn: numbers at the edges the functions test (zero, signs, halves,
    // the integer limits of 8, 15, 16 and 31 bits, overflow and underflow), text of each kind, logical and error
    // values, references to a number, text, a logical value, zero and an empty cell, ranges of one and two
    // dimensions, an intersection, a union and arrays of each shape, and a missing argument.
    private static readonly string[] s_values =
    [
        "0", "1", "-1", "0.5", "-0.5", "2", "2.5", "-2.5", "3", "7", "100", "255", "256", "1000", "32767", "32768",
        "65535", "65536", "2147483648", "1E+15", "1E+100", "1E+300", "-1E+300", "1E-300",
        "\"\"", "\"abc\"", "\"3\"", "\" 5 \"", "\"1/2/84\"", "\"TRUE\"", "\"a*\"",
        "TRUE", "FALSE",
        "#N/A", "#DIV/0!", "#VALUE!",
        "D1", "D3", "D4", "D6", "H1", "D1:D8", "E1:E3", "D1:E2", "D1:D2 D2:E2", "(D1,E1)",
        "{1,2,3}", "{1;2;3}", "{1,2;3,4}", "{\"a\",TRUE,3}", "{5}",
        "",
    ];

    // The operators' values, every pair of them.
    private static readonly string[] s_operands =
    [
        "0", "1", "-1", "2.5", "1E+300", "1E-300", "\"\"", "\"abc\"", "\"3\"", "TRUE", "FALSE", "#N/A", "D1", "D3", "H1", "{1,2;3,4}",
    ];

    private static readonly string[] s_binaryOperators = ["+", "-", "*", "/", "^", "&", "=", "<>", "<", ">", "<=", ">="];

    // Formula text longer than this is left out of the random formulas, well inside what Excel's formula bar takes.
    private const int MaxFormulaText = 200;

    // Nested calls go at most this deep.
    private const int MaxDepth = 3;

    // A random expression: a call of a random function whose arguments, each in turn, are another such expression
    // (less often the deeper it is), one of the sweep's values or the working call's own; or an operator over two.
    private static string RandomExpression(Random random, List<(ExcelFunction Function, string[] Call)> functions, int depth)
    {
        if (random.Next(8) == 0)
        {
            string left = RandomOperand(random, functions, depth), right = RandomOperand(random, functions, depth);
            return random.Next(6) == 0 ? $"-{left}" : $"{left}{s_binaryOperators[random.Next(s_binaryOperators.Length)]}{right}";
        }

        var (function, call) = functions[random.Next(functions.Count)];
        int count = Math.Clamp(call.Length + random.Next(-1, 2), function.MinArguments, Math.Min(function.MaxArguments, call.Length + 1));
        var arguments = new string[count];
        for (int i = 0; i < count; i++)
        {
            arguments[i] = random.Next(4) switch
            {
                0 when depth < MaxDepth => RandomExpression(random, functions, depth + 1),
                1 => s_values[random.Next(s_values.Length - 1)],
                _ => i < call.Length ? call[i] : s_values[random.Next(s_values.Length)],
            };
        }

        return $"{function.Name}({string.Join(',', arguments)})";
    }

    private static string RandomOperand(Random random, List<(ExcelFunction Function, string[] Call)> functions, int depth)
        => depth < MaxDepth && random.Next(2) == 0
            ? $"({RandomExpression(random, functions, depth + 1)})"
            : s_operands[random.Next(s_operands.Length)];

    // The commands the chart sweep runs with a chart in front: the chart commands, and the window and selection
    // commands that act on a chart too.
    private static readonly HashSet<string> s_chartCalls =
    [
        "GALLERY.AREA", "GALLERY.BAR", "GALLERY.COLUMN", "GALLERY.LINE", "GALLERY.PIE", "GALLERY.SCATTER", "COMBINATION",
        "MAIN.CHART.TYPE", "OVERLAY.CHART.TYPE", "PREFERRED", "LEGEND", "SELECT.CHART", "COPY.CHART", "COPY.PICTURE",
        "SELECTION", "ACTIVE.CELL", "MOVE", "SIZE", "FULL", "GET.WINDOW", "GET.DOCUMENT", "CALCULATE.DOCUMENT", "CALCULATE.NOW",
    ];

    // Writes the macro sweep: Go (in column T) turns off error checking, opens a new worksheet, notes its title, fills
    // it with the setup's values and goes to column B, where each command or function is called with each argument
    // given each value in turn, after a SELECT that puts the selection back. Each sheet's .commands runs Go and then
    // closes the worksheet, so that Driver saves the macro sheet.
    // The macro-sheet functions a random macro command can take as an argument, for the references and values they give.
    private static readonly string[] s_nestedMacroFunctions =
        ["OFFSET", "ABSREF", "RELREF", "DEREF", "ACTIVE.CELL", "SELECTION", "GET.FORMULA", "GET.NAME", "GET.CELL", "GET.DOCUMENT", "GET.WINDOW"];

    // Left out of the random macro commands: UNDO, which the runner does not carry out, and FORMULA.GOTO and ACTIVATE,
    // which can bring the macro sheet to the front, for the commands after them to edit the running macro.
    private static readonly string[] s_notFuzzed = ["UNDO", "FORMULA.GOTO", "ACTIVATE"];

    // The random macro commands select the same cells again after this many, so each run of them starts alike.
    private const int FuzzReset = 10;

    // Random macro commands one after another, each a command or macro-sheet function from the sweep's calls with as
    // many arguments as its working call, one more or one fewer, each at random the working call's own, one of the
    // values, a random worksheet expression or a macro-sheet function's call. Left out: those s_notFuzzed names, and
    // TABLE with fewer than two arguments, which reads memory in Excel 1.00 and stops Excel 1.5.
    private static void WriteMacroFuzz(Random random, ExcelVersion version, string[] values, StringBuilder text, Func<string, bool> add, int count)
    {
        var commands = new List<(ExcelFunction Function, string[] Call)>();
        var nested = new List<(ExcelFunction Function, string[] Call)>();
        var functions = new List<(ExcelFunction Function, string[] Call)>();
        for (int number = 0; number <= ExcelFunctions.MaxNumber; number++)
        {
            if (ExcelFunctions.Get(number, version) is not { } function)
            {
                continue;
            }

            if (s_macroCalls.TryGetValue(function.Name, out var macroCall) && !s_notFuzzed.Contains(function.Name))
            {
                commands.Add((function, macroCall));
                if (s_nestedMacroFunctions.Contains(function.Name))
                {
                    nested.Add((function, macroCall));
                }
            }
            else if (!function.IsMacroOnly && !function.IsChartOnly && s_calls.TryGetValue(function.Name, out var call))
            {
                functions.Add((function, call));
            }
        }

        string Argument(string[] call, int i) => random.Next(5) switch
        {
            0 => RandomExpression(random, functions, depth: 2),
            1 when nested.Count > 0 => Call(nested[random.Next(nested.Count)], nestedCall: true),
            2 => values[random.Next(values.Length)],
            _ => i < call.Length ? call[i] : values[random.Next(values.Length)],
        };

        string Call((ExcelFunction Function, string[] Call) entry, bool nestedCall)
        {
            var (function, call) = entry;
            int arguments = Math.Clamp(call.Length + random.Next(-1, 2), function.MinArguments, Math.Min(function.MaxArguments, call.Length + 1));
            var parts = new string[arguments];
            for (int i = 0; i < arguments; i++)
            {
                parts[i] = nestedCall ? (i < call.Length && random.Next(2) == 0 ? call[i] : values[random.Next(values.Length)]) : Argument(call, i);
            }

            return $"{function.Name}({string.Join(',', parts)})";
        }

        text.AppendLine("## Random");
        int written = 0;
        while (written < count)
        {
            if (written % FuzzReset == 0)
            {
                text.AppendLine("=SELECT(!D1:E2,!D1)");
            }

            var entry = commands[random.Next(commands.Count)];
            string formula = "=" + Call(entry, nestedCall: false);
            if (formula.Length > MaxFormulaText || entry.Function.Name == "TABLE" && !HasTwoArguments(formula))
            {
                continue;
            }

            if (add(formula))
            {
                written++;
            }
        }

        // Whether a TABLE call has its two arguments, by its commas outside parentheses and braces.
        static bool HasTwoArguments(string formula)
        {
            int depth = 0, commas = 0;
            foreach (char c in formula.AsSpan("=TABLE(".Length, formula.Length - "=TABLE(".Length - 1))
            {
                depth += c is '(' or '{' ? 1 : c is ')' or '}' ? -1 : 0;
                commas += depth == 0 && c == ',' ? 1 : 0;
            }

            return commas == 1;
        }
    }

    private static int WriteMacroSweep(CalcSweepSettings settings, ExcelVersion version)
    {
        var text = new StringBuilder();
        text.AppendLine(settings.Random is { } header
            ? $"# Random macro commands of Excel {settings.Excel} from seed {header}, written by dumper calc-sweep --macros --random (docs/Testing.md)."
            : $"# The macro sweep of Excel {settings.Excel}'s macro commands and macro-sheet functions, written by dumper calc-sweep --macros (docs/Testing.md).");
        text.AppendLine("external !");
        text.AppendLine($"name Go =${GoColumn}$1 command g");
        // Excel 1.00 hangs when a macro runs off the end of its column.
        if (settings.Charts)
        {
            // The chart is saved and closed, leaving the worksheet in front as the macro sweep does.
            text.AppendLine("end =SAVE.AS(\"Chart {part} saved\")");
            text.AppendLine("end =CLOSE()");
        }

        text.AppendLine("end =RETURN()");
        var go = new List<string> { "=ERROR(FALSE)", "=NEW(1)", "=INDEX(WINDOWS(),1)" };
        foreach (string line in s_setup)
        {
            text.AppendLine(line);
            if (line.StartsWith("value ", StringComparison.Ordinal))
            {
                var parts = line.Split(' ', 3);
                go.Add($"=SELECT(!{parts[1]})");
                go.Add($"=FORMULA(\"{parts[2]}\")");
            }
        }

        if (settings.Charts)
        {
            go.Add("=SELECT(!J1:L5)");
            go.Add("=NEW(2)");
        }

        go.Add("=GOTO(B2)");
        for (int i = 0; i < go.Count; i++)
        {
            text.AppendLine($"cell {GoColumn}{i + 1} {go[i]}");
        }

        // The worksheet sweep's values, and references to the new worksheet's cells.
        string[] values = [.. s_values[..^1], "!D1", "!D3", "!H1", "!D1:E2", "(!D1,!E1)", ""];
        var seen = new HashSet<string>(StringComparer.Ordinal);
        int formulas = 0, refused = 0;
        var macros = ExcelDocument.CreateMacroSheet();
        macros.ExternalDocuments.Add(new ExcelExternalDocument("\0"));
        bool Add(string formula)
        {
            if (!seen.Add(formula))
            {
                return false;
            }

            try
            {
                ExcelFormula.Parse(formula, macros, version, language: ExcelLanguage.English);
            }
            catch (ExcelFormulaSyntaxException exception)
            {
                text.AppendLine($"# refused: {formula}: {exception.Message}");
                refused++;
                return false;
            }

            text.AppendLine(formula);
            formulas++;
            return true;
        }

        if (settings.Random is { } seed)
        {
            WriteMacroFuzz(new Random(seed), version, values, text, Add, settings.Count);
            File.WriteAllText(settings.Output, text.ToString());
            AnsiConsole.MarkupLine($"{formulas} formulas written to {Markup.Escape(settings.Output)}; {refused} the compiler refused.");
            return 0;
        }

        for (int number = 0; number <= ExcelFunctions.MaxNumber; number++)
        {
            if (ExcelFunctions.Get(number, version) is not { } function || !s_macroCalls.TryGetValue(function.Name, out var call)
                || settings.Charts && !s_chartCalls.Contains(function.Name))
            {
                continue;
            }

            text.AppendLine($"## {function.Name}");
            if (!settings.Charts)
            {
                text.AppendLine("=SELECT(!D1:E2,!D1)");
            }
            var calls = new List<string> { $"={function.Name}({string.Join(',', call)})" };
            int positions = Math.Min(function.MaxArguments, call.Length + 1);
            for (int position = 0; position < positions; position++)
            {
                foreach (string value in values)
                {
                    var arguments = position < call.Length ? (string[])call.Clone() : [.. call, value];
                    arguments[position] = value;
                    calls.Add($"={function.Name}({string.Join(',', arguments)})");
                }
            }

            foreach (string formula in calls)
            {
                Add(formula);
            }
        }

        File.WriteAllText(settings.Output, text.ToString());
        AnsiConsole.MarkupLine($"{formulas} formulas written to {Markup.Escape(settings.Output)}; {refused} the compiler refused.");
        return 0;
    }

    public override int Execute(CommandContext context, CalcSweepSettings settings, CancellationToken cancellationToken)
    {
        var version = settings.Excel == "1.5" ? ExcelVersion.Excel150 : ExcelVersion.Excel100;
        if (settings.Macros)
        {
            return WriteMacroSweep(settings, version);
        }

        var seen = new HashSet<string>(StringComparer.Ordinal);
        var text = new StringBuilder();
        text.AppendLine(settings.Random is { } header
            ? $"# Random formulas of Excel {settings.Excel}'s worksheet functions from seed {header}, written by dumper calc-sweep --random (docs/Testing.md)."
            : $"# The calculator sweep of Excel {settings.Excel}'s worksheet functions, written by dumper calc-sweep (docs/Testing.md).");
        foreach (string line in s_setup)
        {
            text.AppendLine(line);
        }

        int formulas = 0, refused = 0;
        void Add(string formula)
        {
            if (!seen.Add(formula))
            {
                return;
            }

            try
            {
                ExcelFormula.Parse(formula, null, version, language: ExcelLanguage.English);
            }
            catch (ExcelFormulaSyntaxException exception)
            {
                // Kept as a comment, so the list shows what the compiler refuses.
                text.AppendLine($"# refused: {formula}: {exception.Message}");
                refused++;
                return;
            }

            text.AppendLine(formula);
            formulas++;
        }

        var functions = new List<(ExcelFunction Function, string[] Call)>();
        for (int number = 0; number <= ExcelFunctions.MaxNumber; number++)
        {
            if (ExcelFunctions.Get(number, version) is { } function && !function.IsMacroOnly && !function.IsChartOnly && s_calls.TryGetValue(function.Name, out var call))
            {
                functions.Add((function, call));
            }
        }

        if (settings.Random is { } seed)
        {
            var random = new Random(seed);
            text.AppendLine($"## Seed {seed}");
            while (formulas < settings.Count)
            {
                string formula = "=" + RandomExpression(random, functions, depth: 0);
                if (formula.Length <= MaxFormulaText)
                {
                    Add(formula);
                }
            }
        }

        foreach (var (function, call) in settings.Random is null ? functions : [])
        {
            text.AppendLine($"## {function.Name}");
            int positions = Math.Min(function.MaxArguments, call.Length + 1);
            for (int position = 0; position < positions; position++)
            {
                foreach (string value in s_values)
                {
                    // An argument past the call's own takes the place of the one after its last.
                    var arguments = position < call.Length ? (string[])call.Clone() : [.. call, value];
                    arguments[position] = value;
                    Add($"={function.Name}({string.Join(',', arguments)})");
                }
            }
        }

        if (!settings.NoOperators && settings.Random is null)
        {
            text.AppendLine("## Operators");
            foreach (string left in s_operands)
            {
                Add($"=-{left}");
                Add($"={left}%");
                foreach (string op in s_binaryOperators)
                {
                    foreach (string right in s_operands)
                    {
                        Add($"={left}{op}{right}");
                    }
                }
            }
        }

        File.WriteAllText(settings.Output, text.ToString());
        AnsiConsole.MarkupLine($"{formulas} formulas written to {Markup.Escape(settings.Output)}; {refused} the compiler refused.");

        // Work each one out on the sheet the list builds, so that a formula the calculator cannot take shows before
        // Excel is asked.
        var list = FormulaList.Load(settings.Output);
        var document = list.CreateDocument(worksheet: true, version);
        var calculator = new ExcelCalculator(document, version);
        int failed = 0;
        foreach (var line in list.Lines)
        {
            if (line.Formula is not { } formula)
            {
                continue;
            }

            try
            {
                if (!calculator.TryEvaluate(ExcelFormula.Parse(formula, document, version, language: ExcelLanguage.English), new ExcelCellAddress(1, 1), out _))
                {
                    AnsiConsole.MarkupLine($"[yellow]Not calculated:[/] {Markup.Escape(formula)}");
                    failed++;
                }
            }
            catch (Exception exception)
            {
                AnsiConsole.MarkupLine($"[red]{Markup.Escape(exception.GetType().Name)}:[/] {Markup.Escape(formula)}: {Markup.Escape(exception.Message)}");
                failed++;
            }
        }

        return failed == 0 ? 0 : 1;
    }
}
