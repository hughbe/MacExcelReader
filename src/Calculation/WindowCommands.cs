namespace MacExcelReader;

// The window commands (docs/Calculation.md, "Window commands", `Window Commands`): ACTIVATE, ACTIVATE.NEXT,
// ACTIVATE.PREV and SHOW.CLIPBOARD, which bring a window to the front, and VLINE, HLINE, VPAGE, HPAGE, VSCROLL, HSCROLL,
// SHOW.ACTIVE.CELL and SELECT.LAST.CELL, which scroll the active document's window.
internal sealed partial class CommandSession
{
    // The most lines or pages VLINE and VPAGE take either way, and HLINE and HPAGE (`Macro Sweep`: HLINE(1000)).
    private const int MaxScrollCount = ExcelCellGrid.MaxRows, MaxScrollAcross = ExcelCellGrid.MaxColumns;

    // What separates a document's name from its window's number in ACTIVATE's text.
    private const char WindowNumberSeparator = ':';

    /// <summary>
    /// ACTIVATE(text): brings a window of the named document to the front. The text is the name, then optionally a colon
    /// and the window's number, 1 without one; the name ends at the first colon, so in Excel 1.00 a title with a volume
    /// (<c>Test:W</c>) never names a document (`Window Commands`). A document with fewer windows than the number shows its
    /// first; 0, a number that is not digits, and a name no window has give #VALUE!.
    /// </summary>
    private Operand Activate(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (textArgument, paneArgument) = arguments;
        if (paneArgument.IsGiven())
        {
            return ActivatePane(e, textArgument, paneArgument);
        }

        if (!textArgument.IsGiven() || Runner.Windows.Count == 0)
        {
            return Operand.Missing;
        }

        if (!e.TryText(e.ToValue(textArgument), out string text, out var error))
        {
            return Operand.Of(error);
        }

        string name = text;
        int number = 1;
        int colon = text.IndexOf(WindowNumberSeparator, StringComparison.Ordinal);
        if (colon >= 0)
        {
            name = text[..colon];
            if (!TryWindowNumber(text.AsSpan(colon + 1), out number))
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        if (Runner.WindowNumbered(name, number) is not { } title)
        {
            return Operand.Of(ExcelError.Value);
        }

        return BringToFront(Runner.Windows.IndexOf(title)) ? Operand.Of(true) : Operand.Missing;
    }

    /// <summary>
    /// ACTIVATE(text, pane) (Excel 1.5, 0f.23): makes a pane of a sheet's window active, 1 to 4 for upper left, upper
    /// right, lower left and lower right, bringing the window the text names to the front, or the front window's with
    /// none. A pane the window's splits do not make, or a number outside 1 to 4, gives #VALUE!; with frozen panes the
    /// lower right one stays active (`Split Panes` SP30, FZ07–FZ09, FZ26–FZ28).
    /// </summary>
    private Operand ActivatePane(FormulaEvaluator e, in Operand textArgument, in Operand paneArgument)
    {
        const int FirstPane = 1, LastPane = 4;
        ExcelWindow? window;
        int index = -1;
        if (textArgument.IsGiven())
        {
            if (!e.TryText(e.ToValue(textArgument), out string text, out var error))
            {
                return Operand.Of(error);
            }

            string name = text;
            int number = 1;
            int colon = text.IndexOf(WindowNumberSeparator, StringComparison.Ordinal);
            if (colon >= 0 && !TryWindowNumber(text.AsSpan(colon + 1), out number))
            {
                return Operand.Of(ExcelError.Value);
            }

            if (Runner.WindowNumbered(colon >= 0 ? text[..colon] : name, number) is not { } title)
            {
                return Operand.Of(ExcelError.Value);
            }

            index = Runner.Windows.IndexOf(title);
            window = Runner.WindowTitled(title);
        }
        else
        {
            window = Runner.ClipboardShown ? null : Runner.ActiveDocument?.Windows.FirstOrDefault();
        }

        if (window is null)
        {
            return Operand.Missing;
        }

        if (!e.TryNumber(e.ToValue(paneArgument), out double paneNumber, out var paneError))
        {
            return Operand.Of(paneError);
        }

        if (Math.Truncate(paneNumber) is < FirstPane or > LastPane)
        {
            return Operand.Of(ExcelError.Value);
        }

        int pane = (int)Math.Truncate(paneNumber) - FirstPane;
        if ((pane & PaneRight) != 0 && window.VerticalSplit == 0 || (pane & PaneLower) != 0 && window.HorizontalSplit == 0)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (index >= 0 && !BringToFront(index))
        {
            return Operand.Missing;
        }

        window.ActivePane = (byte)(window.PanesFrozen ? (window.HorizontalSplit != 0 ? PaneLower : 0) | (window.VerticalSplit != 0 ? PaneRight : 0) : pane);
        Runner.Changed.Add(Runner.ActiveDocument!);
        return Operand.Of(true);
    }

    // The pane bits, as spec §13 numbers the panes.
    private const int PaneRight = 1, PaneLower = 2;

    /// <summary>
    /// SPLIT(columns, rows) (Excel 1.5): splits the active sheet's window after as many columns and rows (PaneSplits.Split).
    /// </summary>
    private Operand Split(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (columnsArgument, rowsArgument) = arguments;
        if (Runner.ClipboardShown || Runner.ActiveDocument is not { Windows: [var window, ..] } document || document.State.CachedRowHeight == 0)
        {
            return Operand.Missing;
        }

        double? columns = null, rows = null;
        if (columnsArgument.IsGiven())
        {
            if (!e.TryNumber(e.ToValue(columnsArgument), out double value, out _))
            {
                return Operand.Of(ExcelError.Value);
            }

            columns = value;
        }

        if (rowsArgument.IsGiven())
        {
            if (!e.TryNumber(e.ToValue(rowsArgument), out double value, out _))
            {
                return Operand.Of(ExcelError.Value);
            }

            rows = value;
        }

        Runner.Changed.Add(document);
        var screen = Runner.ScreenRect(window) ?? WindowRect.Of(window);
        return PaneSplits.Split(window, document.State, screen, columns, rows) ? Operand.Of(true) : Operand.Of(ExcelError.Value);
    }

    /// <summary>
    /// FREEZE.PANES(freeze) (Excel 1.5): freezes the active sheet's window's panes at its splits, or unfreezes them; with
    /// none, the other of the two (PaneSplits.Freeze).
    /// </summary>
    private Operand FreezePanes(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (freezeArgument, _) = arguments;
        if (Runner.ClipboardShown || Runner.ActiveDocument is not { Windows: [var window, ..] } document || document.State.CachedRowHeight == 0)
        {
            return Operand.Missing;
        }

        if (!PaneSplits.CanFreeze(window, document.State))
        {
            return Operand.Of(ExcelError.Value);
        }

        bool frozen = !window.PanesFrozen;
        if (freezeArgument.IsGiven())
        {
            if (Logical(e, freezeArgument) is not { } given)
            {
                return Operand.Of(ExcelError.Value);
            }

            frozen = given;
        }

        if (frozen != window.PanesFrozen)
        {
            PaneSplits.Freeze(window, document.State, Runner.ScreenRect(window) ?? WindowRect.Of(window), frozen);
            if (frozen && document.Version < ExcelFormatVersion.Version18)
            {
                // Excel 1.5 saves a document with frozen panes as version 18 (spec §2.1).
                document.Version = ExcelFormatVersion.Version18;
            }

            Runner.Changed.Add(document);
        }

        return Operand.Of(true);
    }

    // Places the frozen lines of a document's windows again after the cells they follow changed (Excel 1.5).
    private void Refreeze(ExcelDocument document)
    {
        foreach (var window in document.Windows)
        {
            PaneSplits.Refreeze(window, document.State, Runner.ScreenRect(window) ?? WindowRect.Of(window));
        }
    }

    // A window number: one or more digits, kept in a 16-bit word as Excel does.
    private static bool TryWindowNumber(ReadOnlySpan<char> digits, out int number)
    {
        number = 0;
        if (digits.IsEmpty)
        {
            return false;
        }

        short value = 0;
        foreach (char digit in digits)
        {
            if (!char.IsAsciiDigit(digit))
            {
                return false;
            }

            value = unchecked((short)(value * 10 + (digit - '0')));
        }

        number = value;
        return true;
    }

    /// <summary>
    /// ACTIVATE.NEXT: the next window comes to the front and the front one goes behind the rest; ACTIVATE.PREV: the
    /// last window comes to the front. NEXT does nothing while the Clipboard is in front (`Window Commands`).
    /// </summary>
    private Operand ActivateNext(bool next)
    {
        if (Runner.ClipboardShown)
        {
            return next ? Operand.Of(true) : Operand.Missing;
        }

        int count = Runner.Windows.Count;
        if (count == 0)
        {
            return Operand.Missing;
        }

        if (count == 1)
        {
            return Operand.Of(true);
        }

        if (!next)
        {
            return BringToFront(count - 1) ? Operand.Of(true) : Operand.Missing;
        }

        string front = Runner.Windows[0];
        if (!BringToFront(1))
        {
            return Operand.Missing;
        }

        // The old front window, now second, goes to the back, behind its sheet's other windows too (`Window Commands`,
        // N06).
        Runner.Windows.RemoveAt(1);
        Runner.Windows.Add(front);
        if (Runner.DocumentTitled(front) is { Windows.Count: > 1 } behind && Runner.WindowTitled(front) is { } sent)
        {
            behind.Windows.Remove(sent);
            behind.Windows.Add(sent);
        }

        return Operand.Of(true);
    }

    // Brings the window at an index in Runner.Windows to the front, active: false when the runner does not know the
    // document it shows.
    private bool BringToFront(int index)
    {
        string title = Runner.Windows[index];
        if (Runner.ChartTitled(title) is { } chart)
        {
            StoreSelection();
            Runner.ShowChart(title, chart);
            return true;
        }

        if (Runner.DocumentTitled(title) is not { } document)
        {
            return false;
        }

        var window = Runner.WindowTitled(title);
        StoreSelection();
        Runner.RememberFront();
        Runner.Windows.RemoveAt(index);
        Runner.Windows.Insert(0, title);
        ShowInFront(document, window);
        return true;
    }

    // Makes a document active with one of its windows in front of its others, which then show without scroll bars.
    private void ShowInFront(ExcelDocument document, ExcelWindow? window)
    {
        if (window is not null && document.Windows.IndexOf(window) > 0)
        {
            document.Windows.Remove(window);
            document.Windows.Insert(0, window);
        }

        Activate(document);
        if (document.Windows.Count > 1)
        {
            for (int i = 0; i < document.Windows.Count; i++)
            {
                var each = document.Windows[i];
                WindowPane.Refresh(each, document.State, Runner.ScreenRect(each), active: i == 0);
            }
        }
    }

    /// <summary>
    /// NEW.WINDOW: a new window on the active sheet, in front of the rest: the standard window for the sheet's column
    /// widths, stepped past windows already where it would go, showing A1 with A1 selected (`Window Commands`, N). The
    /// sheet's windows are numbered from the oldest. It shows formulas on a macro sheet only, gridlines and headings
    /// always, whatever the front window shows (`Window Commands`, P).
    /// </summary>
    private Operand NewWindow()
    {
        if (Runner.ClipboardShown || Runner.ActiveDocument is not { Windows: [var front, ..] } document || Runner.Windows.Count == 0
            || document.State.CachedRowHeight == 0 || !TryNewWindow(document, front.RowHeadingWidth, front.BottomRow, out var window))
        {
            return Operand.Missing;
        }

        StoreSelection();
        Runner.AddWindow(document, window);
        ShowInFront(document, window);
        return Operand.Of(true);
    }

    // The window NEW and NEW.WINDOW open on a sheet (17.16 in 1.00): placed by WindowLayout, its lower and right panes
    // keeping the rows and columns the standard window is made with, the upper left worked out for where it is. Its row
    // headings are as wide as three digits need, worked out from a window's headings and the last row it shows.
    private bool TryNewWindow(ExcelDocument document, byte headingWidth, int bottomRow, out ExcelWindow window)
    {
        window = null!;
        var state = document.State;
        if (Runner.Mac is not { ScreenWidth: int screenWidth, ScreenHeight: int workspaceHeight })
        {
            return false;
        }

        byte width = WindowPane.HeadingWidth(headingWidth, bottomRow, 0);
        var (standard, rows, columns) = WindowLayout.Standard(state, width, screenWidth, workspaceHeight, Runner.WorkspaceTop);
        var rect = WindowLayout.Place(standard, OpenWindows(), screenWidth, workspaceHeight);
        window = ExcelWindow.CreateDefault(macroSheet: document.Kind == ExcelDocumentKind.MacroSheet);
        (window.Top, window.Left, window.Bottom, window.Right) = (rect.Top, rect.Left, rect.Bottom, rect.Right);
        window.RowHeadingWidth = width;
        (window.BottomRow, window.BottomRowLowerPanes) = ((ushort)(rows - 2), (ushort)(rows - 2));
        (window.RightColumn, window.RightColumnRightPanes) = ((byte)(columns - 1), (byte)(columns - 1));
        (window.LastWholeColumn, window.LastWholeColumnRightPanes) = ((ushort)(columns - 1), (ushort)(columns - 1));
        WindowPane.Refresh(window, state);
        return true;
    }

    // Where NEW(2) puts a chart's window: the standard window of a new worksheet, in the standard font with standard
    // column widths, stepped past windows already there (30.01 in 1.00).
    private void PlaceNewChart(Charts.ChartDocument chart)
    {
        if (Runner.Mac is not { ScreenWidth: int screenWidth, ScreenHeight: int workspaceHeight }
            || ExcelDocument.CreateWorksheet() is not { Windows: [var window] } sheet)
        {
            return;
        }

        byte width = WindowPane.HeadingWidth(window.RowHeadingWidth, window.BottomRow, 0);
        var (standard, _, _) = WindowLayout.Standard(sheet.State, width, screenWidth, workspaceHeight, Runner.WorkspaceTop);
        (chart.WindowTop, chart.WindowLeft) = WindowLayout.PlaceChart(standard, OpenWindows(), screenWidth, workspaceHeight);
    }

    // Where the windows the runner knows are on the screen.
    private List<WindowRect> OpenWindows()
    {
        var rects = new List<WindowRect>(Runner.Windows.Count);
        foreach (string title in Runner.Windows)
        {
            if (Runner.ChartTitled(title) is { } chart)
            {
                rects.Add(new WindowRect(chart.WindowTop, chart.WindowLeft, (short)(chart.WindowTop + chart.WindowHeight), (short)(chart.WindowLeft + chart.WindowWidth)));
            }
            else if (Runner.WindowTitled(title) is { } window)
            {
                rects.Add(Runner.ScreenRect(window) ?? WindowRect.Of(window));
            }
        }

        return rects;
    }

    /// <summary>
    /// FULL(full): zooms the front window to fill the screen, TRUE, or back to its own size, FALSE; left out, it does
    /// the opposite of what it last did. Excel keeps one flag for all windows, so FULL(TRUE) after zooming one window
    /// does nothing in another, while FULL() zooms it. A zoomed window scrolls by what the screen shows, and saves as it
    /// is unzoomed, with the rows and columns its own rectangle shows (`Window Commands`, F and Z).
    /// </summary>
    private Operand Full(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (fullArgument, _) = arguments;

        // A chart's window zooms as a sheet's does, sharing the flag, and its file keeps the window's own size (`Gallery
        // Probe`: FULL(FALSE), FULL("TRUE") and FULL() are TRUE and FULL("x") #VALUE! with a chart in front, in 1.00
        // and 1.5; `Zoom Probe`: GET.WINDOW reads the screen while it is zoomed).
        var chart = Runner.ClipboardShown ? null : Runner.ActiveChart;
        ExcelDocument? document = null;
        object window;
        if (chart is not null)
        {
            window = chart;
        }
        else if (!Runner.ClipboardShown && Runner.ActiveDocument is { Windows: [var front, ..] } active)
        {
            (window, document) = (front, active);
        }
        else
        {
            return Operand.Missing;
        }

        if (Runner.Mac.ScreenWidth is null || Runner.Mac.ScreenHeight is null)
        {
            return chart is not null && fullArgument.IsGiven() && Logical(e, fullArgument) is null ? Operand.Of(ExcelError.Value)
                : chart is not null ? Operand.Of(true) : Operand.Missing;
        }

        bool full = !Runner.Zoomed;
        if (fullArgument.IsGiven())
        {
            if (Logical(e, fullArgument) is not { } given)
            {
                return Operand.Of(ExcelError.Value);
            }

            full = given;
        }

        if (full == Runner.Zoomed)
        {
            return Operand.Of(true);
        }

        if (Runner.Zoomed && Runner.ZoomedWindow == window)
        {
            Runner.Zoomed = false;
            Runner.ZoomedWindows.Remove(window);
        }
        else
        {
            Runner.Zoomed = true;
            Runner.ZoomedWindow = window;
            Runner.ZoomedWindows.Add(window);
        }

        if (window is ExcelWindow sheetWindow)
        {
            PaneSplits.Fit(sheetWindow, Runner.ScreenRect(sheetWindow) ?? WindowRect.Of(sheetWindow));
            WindowPane.Refresh(sheetWindow, document!.State, Runner.ScreenRect(sheetWindow));
        }

        return Operand.Of(true);
    }

    /// <summary>
    /// MESSAGE(show, text): shows the text on a line below the formula bar, or with FALSE takes the line away
    /// (61.0c in 1.00). The line takes its height from the workspace: showing it moves every window that starts above
    /// the workspace's new top down to it and shortens one too tall to fit below it, a zoomed window's own rectangle
    /// too; taking it away zooms the zoomed window again to the larger workspace and leaves the others where they are
    /// (`Window Message`, `Window Message 1.5`).
    /// </summary>
    private Operand Message(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        // A show left out is FALSE, as 15.0d reads it (61.0e in 1.00; `Macro Sweep`: MESSAGE(,"x") is TRUE).
        var (showArgument, _) = arguments;
        if ((showArgument.IsGiven() ? Logical(e, showArgument) : false) is not { } show)
        {
            return Operand.Of(ExcelError.Value);
        }

        Runner.MessageShown = show;
        if (Runner.Mac.ScreenHeight is not { } workspaceHeight)
        {
            return Operand.Of(true);
        }

        int top = Runner.WorkspaceTop, room = WindowLayout.ScreenBottom(workspaceHeight) - top + 1;
        foreach (var document in Runner.OpenDocuments)
        {
            for (int i = 0; i < document.Windows.Count; i++)
            {
                var window = document.Windows[i];
                bool active = document == Runner.ActiveDocument && i == 0;
                bool zoomed = Runner.ZoomedWindows.Contains(window);
                if (show)
                {
                    int height = window.Bottom - window.Top;
                    if (window.Top < top)
                    {
                        (window.Top, window.Bottom) = ((short)top, (short)(top + height));
                    }

                    bool shortened = height > room;
                    if (shortened)
                    {
                        window.Bottom = (short)(window.Top + room);
                    }

                    if (shortened || zoomed)
                    {
                        WindowPane.Refresh(window, document.State, Runner.ScreenRect(window), active);
                    }
                }
                else if (zoomed && Runner.Zoomed && Runner.ZoomedWindow == window)
                {
                    WindowPane.Refresh(window, document.State, Runner.ScreenRect(window), active);
                }
            }
        }

        return Operand.Of(true);
    }

    /// <summary>
    /// SHOW.CLIPBOARD: the Clipboard's window comes to the front. It is not a document, so WINDOWS leaves it out, and the
    /// next CLOSE closes it (`Window Commands`).
    /// </summary>
    private Operand ShowClipboard()
    {
        Runner.ClipboardShown = true;
        return Operand.Of(true);
    }

    /// <summary>
    /// VLINE(rows), HLINE(columns), VPAGE(pages) and HPAGE(pages): scroll the active pane by lines or pages, down or right
    /// for a positive count, up or left for a negative; a count beyond ±16,384 down or ±256 across is #VALUE!, and a fraction is cut off
    /// (`Window Commands`). Each page is a scroll of its own: down or up by the rows the pane shows whole, right by the
    /// columns it shows whole (at least one), left by the columns that fill it before the left column (see
    /// <see cref="PageLeft"/>).
    /// </summary>
    private Operand ScrollBy(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, bool vertical, bool pages)
    {
        var (countArgument, _) = arguments;
        if (!countArgument.IsGiven() || !ScrollingPane(out var window, out var state, out _, frozen: true))
        {
            return Operand.Missing;
        }

        if (!e.TryNumber(e.ToValue(countArgument), out double count, out var error))
        {
            return Operand.Of(error);
        }

        count = ToWord(count);
        if (Math.Abs(count) > (vertical ? MaxScrollCount : MaxScrollAcross))
        {
            return Operand.Of(ExcelError.Value);
        }

        int times = pages ? (int)Math.Abs(count) : 1;
        for (int i = 0; i < times; i++)
        {
            WindowPane.TryGet(window, state, out var pane, Runner.ScreenRect(window));
            int lines = !pages ? (int)count
                : vertical ? Math.Sign(count) * pane.PageRows
                : count > 0 ? Math.Max(1, pane.LastWholeColumn - pane.Left + 1)
                : PageLeft(pane, window);
            if (!ScrollPane(pane, vertical ? lines : 0, vertical ? 0 : lines))
            {
                break;
            }
        }

        Runner.Changed.Add(Runner.ActiveDocument!);
        return Operand.Of(true);
    }

    // A page left: back past the columns before the left one that fill the pane's width, less the heading strip and its
    // line in a left pane, at least one column; a last column overrunning the width by more than two pixels is left out,
    // and so stays in view (18.05 in 1.00).
    private static int PageLeft(WindowPane pane, ExcelWindow window)
    {
        const int Overrun = 2;
        int room = pane.RightEdge - pane.PaneLeft - (pane.RowHeadings ? window.RowHeadingWidth + WindowGeometry.Frame : 0);
        int column = pane.Left - 1, filled = 0;
        while (filled < room && column >= 0)
        {
            filled += pane.Widths(column, column);
            column--;
        }

        return Math.Min(column - pane.Left + (filled > room + Overrun ? 1 : 0) + 1, -1);
    }

    /// <summary>
    /// VSCROLL(position) and HSCROLL(position): scroll the active pane to a place along its scroll bar, 0 the first row
    /// or column and 1 the last (row 16384, column IV); a position outside 0 to 1 is #VALUE! (`Window Commands`). Excel
    /// 1.5's second argument, TRUE, makes the position the number of the row or column to scroll to, one that is not on
    /// the sheet giving #VALUE! (`Macro Sweep`: VSCROLL(0.5,TRUE)).
    /// </summary>
    private Operand ScrollTo(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, bool vertical)
    {
        // A position left out gives #VALUE! (`Macro Fuzz`: VSCROLL(,100) in 1.5).
        var (positionArgument, byNumberArgument) = arguments;
        if (!positionArgument.IsGiven())
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!ScrollingPane(out _, out _, out var pane, frozen: true))
        {
            return Operand.Missing;
        }

        bool byNumber = false;
        if (e.Version >= ExcelVersion.Excel150 && byNumberArgument.IsGiven())
        {
            if (Logical(e, byNumberArgument) is not { } given)
            {
                return Operand.Of(ExcelError.Value);
            }

            byNumber = given;
        }

        if (!e.TryNumber(e.ToValue(positionArgument), out double position, out var error))
        {
            return Operand.Of(error);
        }

        int last = vertical ? ExcelCellGrid.MaxRows - 1 : ExcelCellGrid.MaxColumns - 1;
        int target;
        if (byNumber)
        {
            if (!TryWord(e, positionArgument, 1, 1, last + 1, out int number))
            {
                return Operand.Of(ExcelError.Value);
            }

            target = number - 1;
        }
        else if (position is < 0 or > 1)
        {
            return Operand.Of(ExcelError.Value);
        }
        else
        {
            target = (int)(position * last);
        }

        ScrollPane(pane, vertical ? target - pane.Top : 0, vertical ? 0 : target - pane.Left);
        Runner.Changed.Add(Runner.ActiveDocument!);
        return Operand.Of(true);
    }

    /// <summary>
    /// SHOW.ACTIVE.CELL: scrolls the active cell into view as SELECT does (see <see cref="Reveal"/>, `Window Commands`).
    /// </summary>
    private Operand ShowActiveCell()
    {
        if (!ScrollingPane(out _, out _, out _))
        {
            return Operand.Missing;
        }

        Reveal(Runner.ActiveCell);
        Runner.Changed.Add(Runner.ActiveDocument!);
        return Operand.Of(true);
    }

    // Scrolls the active document's window's active pane to bring a cell into view as SELECT and SHOW.ACTIVE.CELL do
    // (1e.10 in 1.00, WindowPane.Reveal).
    private void Reveal(ExcelCellAddress cell)
    {
        if (ScrollingPane(out _, out _, out var pane))
        {
            var (top, left) = pane.Reveal(cell.Row, cell.Column);
            ScrollPane(pane, top - pane.Top, left - pane.Left);
        }
    }

    /// <summary>
    /// SELECT.LAST.CELL: selects the last row and column the cell table uses (spec §6.1), the cell at their corner
    /// whether or not it holds anything, and scrolls to it as SHOW.ACTIVE.CELL does (`Window Commands`).
    /// </summary>
    private Operand SelectLastCell()
    {
        if (!ScrollingPane(out var window, out var state, out _))
        {
            return Operand.Missing;
        }

        var document = Runner.ActiveDocument!;
        document.UpdateExtent();
        var cell = new ExcelCellAddress(Math.Max(state.GridRows - 1, 0), Math.Max(state.GridColumns - 1, 0));
        if (!Scroll(window, state, new CellArea(cell.Row, cell.Row, cell.Column, cell.Column), Runner.ScreenRect(window)))
        {
            return Operand.Missing;
        }

        Runner.SetSelection(new ExcelRange(cell.Row, cell.Column, cell.Row, cell.Column));
        Runner.ActiveCell = cell;
        Runner.Changed.Add(document);
        return Operand.Of(true);
    }

    // The active document's window and its active pane, when it is one the scroll commands are carried out on: a sheet's
    // window in front, split or not, and with frozen panes its lower-right one for the scroll commands themselves
    // (`Macro Fuzz`: VLINE(3) is TRUE), though not for what scrolls a cell into view, which no experiment has frozen.
    private bool ScrollingPane(out ExcelWindow window, out ExcelSheetState state, out WindowPane pane, bool frozen = false)
    {
        (window, state, pane) = (null!, null!, default);
        if (Runner.ClipboardShown || Runner.ActiveDocument is not { Windows: [var first, ..] } document)
        {
            return false;
        }

        (window, state) = (first, document.State);
        return WindowPane.TryGet(window, state, out pane, Runner.ScreenRect(first)) && (frozen || !pane.Frozen);
    }

    // Scrolls a pane by rows and columns, each kept to the sheet: false when that leaves it where it is.
    private static bool ScrollPane(WindowPane pane, int rows, int columns)
    {
        rows = Math.Clamp(rows, -pane.Top, ExcelCellGrid.MaxRows - 1 - pane.Top);
        columns = Math.Clamp(columns, -pane.Left, ExcelCellGrid.MaxColumns - 1 - pane.Left);
        if (rows == 0 && columns == 0)
        {
            return false;
        }

        pane.Show(pane.Top + rows, pane.Left + columns);
        return true;
    }

    // WINDOWS(): the windows' titles front to back; DOCUMENTS(): the documents' names, each once, in name order.
    private Operand WindowList(bool sorted)
    {
        var titles = Runner.Windows;
        if (titles.Count == 0)
        {
            return Operand.Missing;
        }

        string[] names;
        if (sorted)
        {
            var documents = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string title in titles)
            {
                documents.Add(Runner.DocumentNameOf(title));
            }

            names = [.. documents];
            Array.Sort(names, ExcelText.Compare);
        }
        else
        {
            names = [.. titles];
        }

        return Operand.Of(Row(names));
    }

    // LINKS(document): the documents a document links to, in its external-document table's order, its entries for
    // itself and the active sheet left out; the active document's with none given. #N/A for none, or a document that
    // is not open.
    private Operand Links(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (documentArgument, _) = arguments;

        ExcelDocument? document;
        if (arguments.Length == 0 || documentArgument.Kind == OperandKind.Missing)
        {
            document = active?.Document;
        }
        else if (e.TryText(e.ToValue(documentArgument), out string text, out _))
        {
            document = Runner.Windows.Count > 0 && ExcelText.Equal(text, Runner.Windows[0]) ? Runner.ActiveDocument : Runner.Resolve(text);
        }
        else
        {
            return Operand.Missing;
        }

        var names = new List<string>();
        foreach (var link in document?.ExternalDocuments ?? [])
        {
            if (link.Name is not ("" or "\0"))
            {
                names.Add(link.Name);
            }
        }

        return names.Count == 0 ? Operand.Of(ExcelError.NotAvailable) : Operand.Of(Row(names.ToArray()));
    }

    private static ExcelValue[,] Row(string[] names)
    {
        var row = new ExcelValue[1, names.Length];
        for (int i = 0; i < names.Length; i++)
        {
            row[0, i] = names[i];
        }

        return row;
    }

    // MOVE(x, y) and SIZE(width, height) on the front window, a sheet's or a chart's (docs/Calculation.md, "Window
    // commands"; `Move And Size`): its content rectangle, as the file saves it and GET.WINDOW reads it, goes to left =
    // x − 1 and top = y + 17, or takes width and height − 18 for the title bar, an argument left out keeping what the
    // window has. Excel 1.00 and 1.01 keep the window on the screen and within the workspace (17.10 and 17.08 in
    // 1.00), Excel 1.03 on only below the bars and within a size of its own (15.11 and 15.09 in 1.03, 0f.16 and 0f.0e
    // in 1.5). A sheet then shows the rows and columns its rectangle holds (`Window Commands`: SIZE(300,200) shows A1:C12), a chart a drawing the size of its
    // contents less the scroll bars. Another window named as the third argument is not carried out.
    private Operand MoveOrSize(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active, bool move)
    {
        var (xOrWidth, yOrHeight, windowArgument) = arguments;
        var chart = Runner.ActiveChart;
        var window = chart is null && active is { Document.Windows: [var front, ..] } ? front : null;
        if (windowArgument.IsGiven())
        {
            // A window named that is not open gives #VALUE! (`Macro Sweep`: MOVE(10,40,0)); another that is, is not
            // carried out.
            return e.TryText(e.ToValue(windowArgument), out string title, out _) && Runner.WindowNumbered(title, 1) is not null
                ? Operand.Missing
                : Operand.Of(ExcelError.Value);
        }

        if (chart is null && window is null)
        {
            return Operand.Missing;
        }

        // A zoomed window moves and sizes from where it shows, and is no longer zoomed.
        object shown = chart is not null ? chart : window!;
        var rect = Runner.ScreenRect(shown) ?? (chart is not null ? WindowRect.Of(chart) : WindowRect.Of(window!));
        bool onScreen = e.Version < ExcelVersion.Excel103;
        int? screenWidth = Runner.Mac.ScreenWidth, screenHeight = Runner.Mac.ScreenHeight is { } workspace ? WindowLayout.ScreenBottom(workspace) : null;
        int left = rect.Left, top = rect.Top, width = rect.Width, height = rect.Height;
        if (move)
        {
            // x and y count from the frame's corner: 1 more than the content's left, 18 less than its top. Excel 1.00
            // takes x from −screen width to screen width and y from 0 to the screen's height, Excel 1.03 on any x
            // within a word and any y from 0.
            if (!TryWhole(e, xOrWidth, left + 1, onScreen ? -screenWidth : MinCoordinate15, onScreen ? screenWidth : MaxCoordinate15, out int x)
                || !TryWhole(e, yOrHeight, top - WindowGeometry.TitleBar + 1, 0, onScreen ? screenHeight : MaxCoordinate15, out int y))
            {
                return Operand.Of(ExcelError.Value);
            }

            left = x - 1;
            if (onScreen && screenWidth is { } right)
            {
                // Excel 1.00 and 1.01 keep the right edge on the screen or past its left, and the left edge on it.
                if (left + width < 0)
                {
                    left = -width;
                }

                left = Math.Min(left, right);
            }

            // The title bar stays below the formula bar and MESSAGE's line.
            top = Math.Max(y - 1, Runner.WorkspaceTop - WindowGeometry.TitleBar) + WindowGeometry.TitleBar;
        }
        else
        {
            if (!TryWhole(e, xOrWidth, width, 0, onScreen ? screenWidth : MaxSize15, out int newWidth)
                || !TryWhole(e, yOrHeight, height + WindowGeometry.TitleBar, 0, onScreen ? screenHeight : MaxSize15, out int newHeight))
            {
                return Operand.Of(ExcelError.Value);
            }

            var (minWidth, minHeight, maxWidth, maxHeight) = SizeLimits(chart is not null, active?.Document.State, onScreen);
            if (onScreen && screenWidth is { } most && Runner.Mac.ScreenHeight is { } workspaceHeight)
            {
                // Excel 1.00 and 1.01 keep a window within the screen's width and the workspace's height less a formula
                // bar's.
                maxWidth = most;
                maxHeight = WindowLayout.MaxWindowHeight(workspaceHeight, Runner.MessageShown);
            }

            width = Math.Min(Math.Max(newWidth, minWidth), maxWidth);
            height = Math.Min(Math.Max(newHeight - WindowGeometry.TitleBar, minHeight), maxHeight);
        }

        if (Runner.ZoomedWindows.Remove(shown) && Runner.ZoomedWindow == shown)
        {
            Runner.Zoomed = false;
        }

        if (chart is not null)
        {
            (chart.WindowTop, chart.WindowLeft, chart.WindowHeight, chart.WindowWidth) = ((short)top, (short)left, (short)height, (short)width);
            if (!move)
            {
                (chart.ChartWidth, chart.ChartHeight) = (Charts.NewChart.DrawingSize(width), Charts.NewChart.DrawingSize(height));
            }

            return Operand.Of(true);
        }

        (window!.Top, window.Left, window.Bottom, window.Right) = ((short)top, (short)left, (short)(top + height), (short)(left + width));
        PaneSplits.Fit(window, WindowRect.Of(window));
        WindowPane.Refresh(window, active!.Document.State, Runner.ScreenRect(window));
        return Operand.Of(true);
    }

    // The range Excel 1.03 on takes MOVE's coordinates in, x − 1 and y − 1 within a word less one either end, and SIZE's
    // width and height up to.
    private const int MinCoordinate15 = -32765, MaxCoordinate15 = 32767, MaxSize15 = 32766;

    // A coordinate as MOVE and SIZE take it: the default when left out, else a number taken as a word, which must lie in
    // the range given (where known).
    private static bool TryWhole(FormulaEvaluator e, in Operand argument, int missing, int? min, int? max, out int value)
    {
        value = missing;
        if (!argument.IsGiven())
        {
            return true;
        }

        if (!e.TryNumber(e.ToValue(argument), out double number, out _))
        {
            return false;
        }

        int whole = ToWord(number);
        if (whole < (min ?? MinCoordinate15) || whole > (max ?? MaxCoordinate15))
        {
            return false;
        }

        value = whole;
        return true;
    }

    // The smallest and largest content a window can be sized to (17.06 in 1.00, 15.07 in 1.03, 0f.0b in 1.5): a chart
    // 40 by 40; a sheet the row headings of five-digit rows in bold digits and a scroll bar wide, and a row, a heading's
    // margin and a scroll bar high. From Excel 1.03 a sheet grows to 10000 by 10000 and a chart to 640 wide and 819
    // high; Excel 1.00 bounds both by the screen.
    private static (int MinWidth, int MinHeight, int MaxWidth, int MaxHeight) SizeLimits(bool chart, ExcelSheetState? state, bool onScreen)
    {
        const int ChartMinimum = 40, ChartMaxWidth15 = 640, ChartMaxHeight15 = 819, SheetMaximum15 = 10000;
        const int HeadingDigits = 5, HeadingRoom = 13, RowRoom = 8, Least = 10;
        if (chart)
        {
            return (ChartMinimum, ChartMinimum, onScreen ? int.MaxValue : ChartMaxWidth15, onScreen ? int.MaxValue : ChartMaxHeight15);
        }

        int minWidth = Math.Max(HeadingDigits * state!.BoldDigitWidth + HeadingRoom, Least) + WindowGeometry.ScrollBar;
        int minHeight = Math.Max(state.CachedRowHeight + RowRoom, Least) + WindowGeometry.ScrollBar;
        return (minWidth, minHeight, onScreen ? int.MaxValue : SheetMaximum15, onScreen ? int.MaxValue : SheetMaximum15);
    }
}
