namespace MacExcelReader;

/// <summary>A window's content rectangle in screen pixels (spec §13).</summary>
internal readonly record struct WindowRect(short Top, short Left, short Bottom, short Right)
{
    public int Height => Bottom - Top;

    public int Width => Right - Left;

    public static WindowRect Of(ExcelWindow window) => new(window.Top, window.Left, window.Bottom, window.Right);
}

/// <summary>
/// Where Excel 1.00 puts a new sheet window and a zoomed one (docs/Calculation.md, "Window commands"; `Window
/// Commands`): the standard window that NEW and NEW.WINDOW open (17.16 in 1.00), stepped past windows already there,
/// and the screen FULL zooms a window to (17.0c).
/// </summary>
internal static class WindowLayout
{
    // Below this the screen is free for windows, past the menu bar and formula bar **(inferred)**: the standard window's
    // contents start at 61 in Geneva 10 on a 342-pixel screen, and a zoomed window, a pixel lower, shows 20 whole rows.
    private const int WindowsTop = 55;

    // The menu bar, and the formula bar below it, a line of the system font (Chicago 12's 16 pixels): a zoomed window's
    // title bar starts a pixel below them (17.0c in 1.00), where the workspace GET.WORKSPACE(14) reports starts
    // **(inferred)**: 305 of the Mac Plus's 342 pixels.
    private const int MenuBarHeight = 20, FormulaBarHeight = 16, BarsHeight = MenuBarHeight + FormulaBarHeight + 1;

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
    /// them: as many rows as fit below <see cref="WindowsTop"/>, and the sheet's columns
    /// from A that fit the screen, the last that overruns it left out but for the first; centred on the screen. Also
    /// the rows and columns it is made with, which the lower and right panes keep (spec §13).
    /// </summary>
    public static (WindowRect Rect, int Rows, int Columns) Standard(ExcelSheetState state, int headingWidth, int screenWidth, int workspaceHeight)
    {
        int screenHeight = workspaceHeight + BarsHeight;
        int rowHeight = state.CachedRowHeight;
        int rows = (screenHeight - WindowsTop - RowsMargin) / rowHeight;
        int height = rows * rowHeight + HeightBeyondRows;
        int frame = headingWidth + WindowGeometry.ScrollBar;
        int room = screenWidth - frame - ColumnsMargin, widths = 0, columns = 0;
        while (widths <= room && columns < ExcelCellGrid.MaxColumns)
        {
            widths += state.GetColumnWidth(columns++);
        }

        int width = columns > 1 ? frame + widths - state.GetColumnWidth(columns - 1) - 1 : room;
        int left = (screenWidth - (width + 1)) >> 1, top = (screenHeight + WindowsTop - (height + 1)) >> 1;
        return (new WindowRect((short)top, (short)left, (short)(top + height), (short)(left + width)), rows, columns);
    }

    /// <summary>
    /// The standard rectangle stepped down and right past windows that already start where it does, its bottom right
    /// corner kept.
    /// </summary>
    public static WindowRect Place(WindowRect standard, IReadOnlyCollection<WindowRect> open, int screenWidth, int workspaceHeight)
    {
        int screenHeight = workspaceHeight + BarsHeight;
        int top = standard.Top, left = standard.Left;
        while (left < screenWidth / 2 && top < screenHeight / 2 && Starts(open, top, left))
        {
            top += StepDown;
            left += StepRight;
        }

        return standard with { Top = (short)top, Left = (short)left };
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
    /// The screen a zoomed window fills: from a pixel below <see cref="WindowsTop"/> to the bottom, the whole width
    /// (the left edge and width **(inferred)**: five columns of Window V Input showed whole).
    /// </summary>
    public static WindowRect Zoomed(int screenWidth, int workspaceHeight)
        => new(WindowsTop, 0, (short)(workspaceHeight + BarsHeight + 1), (short)screenWidth);
}
