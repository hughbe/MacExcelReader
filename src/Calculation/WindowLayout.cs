namespace MacExcelReader;

/// <summary>A window's content rectangle in screen pixels (spec §13).</summary>
internal readonly record struct WindowRect(short Top, short Left, short Bottom, short Right)
{
    public int Height => Bottom - Top;

    public int Width => Right - Left;

    public static WindowRect Of(ExcelWindow window) => new(window.Top, window.Left, window.Bottom, window.Right);

    public static WindowRect Of(Charts.ChartDocument chart)
        => new(chart.WindowTop, chart.WindowLeft, (short)(chart.WindowTop + chart.WindowHeight), (short)(chart.WindowLeft + chart.WindowWidth));
}

/// <summary>
/// Where Excel 1.00 puts a new sheet window and a zoomed one (docs/Calculation.md, "Window commands"; `Window
/// Commands`): the standard window that NEW and NEW.WINDOW open (17.16 in 1.00), stepped past windows already there,
/// and the screen FULL zooms a window to (17.0c). Both start below the workspace's top, which MESSAGE's line moves down.
/// </summary>
internal static class WindowLayout
{
    // The menu bar, and the formula bar below it, a line of the system font (Chicago 12's 16 pixels); MESSAGE's line
    // takes a line of it and a pixel more below them (61.0c in 1.00, 68.11 in 1.5). The workspace starts a pixel below
    // them, a zoomed window's contents a title bar further (17.0c in 1.00, 0f.14 in 1.5): GET.WORKSPACE(14) is the
    // screen's height less the bars, 305 of the Mac Plus's 342 pixels (`Window Message 1.5`).
    private const int MenuBarHeight = 20, FormulaBarHeight = 16, BarsHeight = MenuBarHeight + FormulaBarHeight + 1;

    /// <summary>The height MESSAGE's line takes from the workspace (`Window Message 1.5`: 305 pixels, then 288).</summary>
    public const int MessageLineHeight = FormulaBarHeight + 1;

    // A window's title bar and the line above it.
    private const int TitleBarHeight = 18;

    /// <summary>Where a zoomed window's contents start: below the bars and MESSAGE's line, if it shows, and a title bar.</summary>
    public static int WorkspaceTop(bool message) => BarsHeight + TitleBarHeight + (message ? MessageLineHeight : 0);

    /// <summary>The workspace's height as GET.WORKSPACE(14) reports it, less MESSAGE's line if it shows.</summary>
    public static int WorkspaceHeight(int workspaceHeight, bool message) => workspaceHeight - (message ? MessageLineHeight : 0);

    /// <summary>
    /// The tallest content Excel 1.00 and 1.01 size a window to: the workspace's height, less MESSAGE's line if it shows,
    /// less a formula bar's (17.06 in 1.00; `Move And Size`: 289 on a Mac Plus).
    /// </summary>
    public static int MaxWindowHeight(int workspaceHeight, bool message) => WorkspaceHeight(workspaceHeight, message) - FormulaBarHeight;

    /// <summary>The screen's last pixel row, from the workspace's height without MESSAGE's line.</summary>
    public static int ScreenBottom(int workspaceHeight) => workspaceHeight + BarsHeight;

    // The standard window's height is a whole number of rows and this much more: the heading row's line and the
    // horizontal scroll bar; and it leaves this much of the screen below the rows it counts.
    private const int HeightBeyondRows = 14, RowsMargin = 19;

    // A new window sits this far below and right of one already where it would go, until it reaches the middle of the
    // screen (`New Window`: W's second window 12 lower and 8 further right).
    private const int StepDown = 12, StepRight = 8;

    // The room the standard window leaves either side of its columns, besides the row headings and scroll bar: twice
    // the headings' margin beside their digits.
    private const int ColumnsMargin = 4;

    /// <summary>
    /// The standard window for a sheet, given the screen's width and the workspace's height as GET.WORKSPACE reports
    /// them without MESSAGE's line, and the workspace's top: as many rows as fit below the pixel above that top, and
    /// the sheet's columns from A that fit the screen, the last that overruns it left out but for the first; centred
    /// between that pixel and the screen's bottom. Also the rows and columns it is made with, which the lower and right
    /// panes keep (spec §13).
    /// </summary>
    public static (WindowRect Rect, int Rows, int Columns) Standard(ExcelSheetState state, int headingWidth, int screenWidth, int workspaceHeight, int workspaceTop)
    {
        int screenHeight = ScreenBottom(workspaceHeight), above = workspaceTop - 1;
        int rowHeight = state.CachedRowHeight;
        int rows = (screenHeight - above - RowsMargin) / rowHeight;
        int height = rows * rowHeight + HeightBeyondRows;
        int frame = headingWidth + WindowGeometry.ScrollBar;
        int room = screenWidth - frame - ColumnsMargin, widths = 0, columns = 0;
        while (widths <= room && columns < ExcelCellGrid.MaxColumns)
        {
            widths += state.GetColumnWidth(columns++);
        }

        int width = columns > 1 ? frame + widths - state.GetColumnWidth(columns - 1) - 1 : room;
        int left = (screenWidth - (width + 1)) >> 1, top = (screenHeight + above - height) >> 1;
        return (new WindowRect((short)top, (short)left, (short)(top + height), (short)(left + width)), rows, columns);
    }

    /// <summary>
    /// The standard rectangle stepped down and right past windows that already start where it does, its bottom right
    /// corner kept.
    /// </summary>
    public static WindowRect Place(WindowRect standard, IReadOnlyCollection<WindowRect> open, int screenWidth, int workspaceHeight)
    {
        int screenHeight = ScreenBottom(workspaceHeight);
        int top = standard.Top, left = standard.Left;
        while (left < screenWidth / 2 && top < screenHeight / 2 && Starts(open, top, left))
        {
            top += StepDown;
            left += StepRight;
        }

        return standard with { Top = (short)top, Left = (short)left };
    }

    /// <summary>
    /// Where a new chart's window starts (30.01 in 1.00): the standard window's top left, stepped down and right past
    /// windows that already start there while the chart's window still fits on the screen (`New Chart Windows`: eight
    /// charts at 61, 9 stepping to 145, 65 and staying there).
    /// </summary>
    public static (short Top, short Left) PlaceChart(WindowRect standard, IReadOnlyCollection<WindowRect> open, int screenWidth, int workspaceHeight)
    {
        int screenHeight = ScreenBottom(workspaceHeight);
        int top = standard.Top, left = standard.Left;
        while (left < screenWidth - Charts.NewChart.WindowWidth && top < screenHeight - Charts.NewChart.WindowHeight
            && Starts(open, top, left))
        {
            top += StepDown;
            left += StepRight;
        }

        return ((short)top, (short)left);
    }

    private static bool Starts(IReadOnlyCollection<WindowRect> open, int top, int left)
    {
        foreach (var rect in open)
        {
            if (rect.Top == top && rect.Left == left)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// The screen a zoomed window fills: from the workspace's top to a pixel past the screen's bottom, the whole width
    /// (17.0c in 1.00).
    /// </summary>
    public static WindowRect Zoomed(int screenWidth, int workspaceHeight, int workspaceTop)
        => new((short)workspaceTop, 0, (short)(ScreenBottom(workspaceHeight) + 1), (short)screenWidth);
}
