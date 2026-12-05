using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>Excel 1.5's built-in menu bars, by the number the menu functions take.</summary>
internal enum BuiltInMenuBar
{
    /// <summary>The bar shown with a worksheet or macro sheet in front.</summary>
    Worksheet = 1,

    /// <summary>The bar shown with a chart in front.</summary>
    Chart,

    /// <summary>The bar shown with no document open.</summary>
    NoDocument,
}

/// <summary>
/// The menu bars of an Excel 1.5 session as the menu functions change them (docs/Calculation.md, "Menu functions"):
/// the three built-in bars with commands added to their menus and menus added to them, and the bars ADD.BAR adds.
/// </summary>
internal sealed class MenuBarSet
{
    // The bars ADD.BAR adds are numbered 7 to 21, the lowest free number first (`Menu Functions`); 4 to 6 name no bar.
    internal const int FirstCustomBar = 7, LastCustomBar = 21;

    private readonly Dictionary<int, List<Menu>> _bars = new()
    {
        // Each built-in menu with how many items it has, separators and items Excel names as it goes among them (the
        // MENU resources 257–276 of Excel 1.5); the Window menu, whose items are the open windows, takes no commands.
        [(int)BuiltInMenuBar.Worksheet] = [new("File", 13), new("Edit", 12), new("Formula", 11), new("Format", 7), new("Data", 10),
            new("Options", 15), new("Macro", 5), Menu.Window()],
        [(int)BuiltInMenuBar.Chart] = [new("File", 13), new("Edit", 7), new("Gallery", 9), new("Chart", 12), new("Format", 7),
            new("Macro", 5), Menu.Window()],
        [(int)BuiltInMenuBar.NoDocument] = [new("File", 6), new("Edit", 5), Menu.Window()],
    };

    /// <summary>The bar SHOW.BAR showed, or null while Excel shows the built-in bar for the document in front.</summary>
    public int? Shown { get; set; }

    public static bool IsBuiltIn(int bar) => bar is >= (int)BuiltInMenuBar.Worksheet and <= (int)BuiltInMenuBar.NoDocument;

    public bool Exists(int bar) => _bars.ContainsKey(bar);

    public List<Menu>? this[int bar] => _bars.GetValueOrDefault(bar);

    /// <summary>Adds a bar with no menus under the lowest free number, or gives null when every number is taken.</summary>
    public int? Add()
    {
        for (int bar = FirstCustomBar; bar <= LastCustomBar; bar++)
        {
            if (_bars.TryAdd(bar, []))
            {
                return bar;
            }
        }

        return null;
    }

    public bool Remove(int bar) => !IsBuiltIn(bar) && Shown != bar && _bars.Remove(bar);

    /// <summary>A menu: its name, how many built-in items come before the commands added to it, and those commands.</summary>
    internal sealed class Menu(string name, int builtInItems, bool isBuiltIn = true, bool takesCommands = true)
    {
        public string Name { get; } = name;

        public int BuiltInItems { get; } = builtInItems;

        public bool IsBuiltIn { get; } = isBuiltIn;

        public bool TakesCommands { get; } = takesCommands;

        public List<MenuCommand> Commands { get; } = [];

        public static Menu Window() => new("Window", 0, takesCommands: false);
    }

    /// <summary>A command a macro added: its name, the macro it runs, and whether it is enabled and checked.</summary>
    internal sealed class MenuCommand(string name, string macro)
    {
        public string Name { get; set; } = name;

        public string Macro { get; } = macro;

        public bool IsEnabled { get; set; } = true;

        public bool IsChecked { get; set; }
    }
}

// The menu functions of Excel 1.5 (docs/Calculation.md, "Menu functions"; `Menu Functions`): ADD.BAR, SHOW.BAR,
// DELETE.BAR and GET.BAR on the bars; ADD.MENU and DELETE.MENU on a bar's menus; ADD.COMMAND, ENABLE.COMMAND,
// CHECK.COMMAND, RENAME.COMMAND and DELETE.COMMAND on a menu's commands. A bar, menu or command that is not there gives
// #VALUE!, and the built-in menus and their items cannot be changed.
internal sealed partial class CommandSession
{
    private Operand Menus(FormulaEvaluator e, FunctionNumber number, ReadOnlySpan<Operand> arguments)
    {
        var bars = Runner.MenuBars;
        var (barArgument, menuArgument, commandArgument, stateArgument) = arguments;
        switch (number)
        {
            case FunctionNumber.AddBar:
                return bars.Add() is { } added ? Operand.Of(added) : Operand.Of(ExcelError.Value);
            case FunctionNumber.GetBar:
                return Operand.Of(bars.Shown ?? (int)(Runner.ActiveChart is not null ? BuiltInMenuBar.Chart
                    : Runner.ActiveDocument is not null ? BuiltInMenuBar.Worksheet : BuiltInMenuBar.NoDocument));
            case FunctionNumber.ShowBar:
            {
                // SHOW.BAR() and SHOW.BAR of a built-in bar go back to the bar of the document in front.
                if (!barArgument.IsGiven())
                {
                    bars.Shown = null;
                    return Operand.Of(true);
                }

                if (!TryBar(e, barArgument, out int bar))
                {
                    return Operand.Of(ExcelError.Value);
                }

                bars.Shown = MenuBarSet.IsBuiltIn(bar) ? null : bar;
                return Operand.Of(true);
            }

            case FunctionNumber.DeleteBar:
                // Neither a built-in bar nor the bar shown can be deleted.
                return TryBar(e, barArgument, out int deleted) && bars.Remove(deleted) ? Operand.Of(true) : Operand.Of(ExcelError.Value);
        }

        if (!TryBar(e, barArgument, out int barNumber) || bars[barNumber] is not { } menus)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (number == FunctionNumber.AddMenu)
        {
            // ADD.MENU(bar, ref): the reference's first row names the menu and each row after it is a command, its name
            // and its macro; #REF! for a reference of one row. It gives the new menu's position on the bar.
            if (menuArgument.Kind != OperandKind.Reference || menuArgument.GetArea(0) is not { Rows: > 1 } area)
            {
                return Operand.Of(ExcelError.Reference);
            }

            var menu = new MenuBarSet.Menu(CellText(e, area, area.FirstRow, area.FirstColumn), 0, isBuiltIn: false);
            menu.Commands.AddRange(ReadCommands(e, area with { FirstRow = area.FirstRow + 1 }));
            menus.Add(menu);
            return Operand.Of(menus.Count);
        }

        int menuIndex = Find(e, menuArgument, menus.Count, i => menus[i].Name);
        if (menuIndex < 0)
        {
            return Operand.Of(ExcelError.Value);
        }

        var found = menus[menuIndex];
        switch (number)
        {
            case FunctionNumber.DeleteMenu:
                if (found.IsBuiltIn)
                {
                    return Operand.Of(ExcelError.Value);
                }

                menus.RemoveAt(menuIndex);
                return Operand.Of(true);
            case FunctionNumber.AddCommand:
            {
                // ADD.COMMAND(bar, menu, ref): each row of the reference a command added at the menu's end; it gives the
                // first one's position, counting the menu's built-in items and separators.
                if (!found.TakesCommands || commandArgument.Kind != OperandKind.Reference)
                {
                    return Operand.Of(ExcelError.Value);
                }

                int position = found.BuiltInItems + found.Commands.Count + 1;
                found.Commands.AddRange(ReadCommands(e, commandArgument.GetArea(0)));
                return Operand.Of(position);
            }
        }

        // A command named or numbered among those a macro added: a number counts the menu's built-in items first, and a
        // name is matched whole as names are, without regard to case or accents ("Thr" does not name "Thr…").
        int commandIndex = Find(e, commandArgument, found.BuiltInItems + found.Commands.Count, i => i < found.BuiltInItems ? null : found.Commands[i - found.BuiltInItems].Name);
        if (commandIndex < found.BuiltInItems)
        {
            return Operand.Of(ExcelError.Value);
        }

        var command = found.Commands[commandIndex - found.BuiltInItems];
        switch (number)
        {
            case FunctionNumber.EnableCommand or FunctionNumber.CheckCommand:
                if (!FormulaEvaluator.TryBoolean(e.ToValue(stateArgument), out bool on, out _))
                {
                    return Operand.Of(ExcelError.Value);
                }

                if (number == FunctionNumber.EnableCommand)
                {
                    command.IsEnabled = on;
                }
                else
                {
                    command.IsChecked = on;
                }

                return Operand.Of(true);
            case FunctionNumber.RenameCommand:
                // The new name must be text: a number or logical value gives #VALUE!.
                if (e.ToValue(stateArgument) is not { Kind: ExcelValueKind.Text } name)
                {
                    return Operand.Of(ExcelError.Value);
                }

                command.Name = name.Text;
                return Operand.Of(true);
            default:
                found.Commands.Remove(command);
                return Operand.Of(true);
        }
    }

    // A bar number: a number taken whole, of a bar that is there.
    private bool TryBar(FormulaEvaluator e, in Operand argument, out int bar)
    {
        bar = 0;
        if (!argument.IsGiven() || !e.TryNumber(e.ToValue(argument), out double number, out _) || number < 1 || number >= MenuBarSet.LastCustomBar + 1)
        {
            return false;
        }

        bar = (int)number;
        return Runner.MenuBars.Exists(bar);
    }

    // The index of the menu or command the argument names: text is a name, matched whole as names are, without regard
    // to case or accents, the first that matches; anything else a position from 1, taken whole. -1 when none is there.
    private static int Find(FormulaEvaluator e, in Operand argument, int count, Func<int, string?> nameAt)
    {
        var value = e.ToValue(argument);
        if (value.Kind == ExcelValueKind.Text)
        {
            for (int i = 0; i < count; i++)
            {
                if (nameAt(i) is { } name && ExcelText.Equal(name, value.Text))
                {
                    return i;
                }
            }

            return -1;
        }

        return e.TryNumber(value, out double number, out _) && number >= 1 && number < count + 1 ? (int)number - 1 : -1;
    }

    private static List<MenuBarSet.MenuCommand> ReadCommands(FormulaEvaluator e, CellArea area)
    {
        var commands = new List<MenuBarSet.MenuCommand>(area.Rows);
        for (int row = area.FirstRow; row <= area.LastRow; row++)
        {
            commands.Add(new(CellText(e, area, row, area.FirstColumn), area.Columns > 1 ? CellText(e, area, row, area.FirstColumn + 1) : ""));
        }

        return commands;
    }

    private static string CellText(FormulaEvaluator e, in CellArea area, int row, int column)
        => FormulaEvaluator.TryText(e.CellValue(area, row, column), out string text, out _) ? text : "";
}
