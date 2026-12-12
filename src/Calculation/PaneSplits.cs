namespace MacExcelReader;

/// <summary>
/// Where a sheet window's splits go (spec §13; docs/Calculation.md, "Window commands"; `Split Panes`): SPLIT's columns and
/// rows turned into pixels, FREEZE.PANES's split cell (Excel 1.5), the frozen lines placed again when the cells they
/// follow change, and splits hidden when the window grows too small for them. A split past the window's edge is stored
/// negated: hidden, it makes no pane, and it shows again when the window grows large enough.
/// </summary>
internal static class PaneSplits
{
    // The panes, as spec §13 numbers them: bit 0 right, bit 1 lower.
    private const int RightPanes = 1, LowerPanes = 2;

    // The first row and column a lower or right pane can start at.
    private const int MaxRow = ExcelCellGrid.MaxRows - 1, MaxColumn = ExcelCellGrid.MaxColumns - 1;

    // The pixels as many rows take (0f.44 in 1.5): the size of the product cut to a whole number no larger than a long
    // holds, given the product's sign. More than a word holds is refused (-1, which gives #VALUE!), and otherwise only
    // the low word is kept, so a product past −32768 wraps round: SPLIT(1,2185) of 15-pixel rows gives #VALUE!, and
    // SPLIT(1,-1E+300) a split of one pixel (`Macro Sweep`; Excel bugs).
    private static int RowPixels(int rowHeight, double rows)
    {
        double product = rowHeight * rows;
        long pixels = Math.Sign(product) * (long)Math.Min(Math.Floor(Math.Abs(product)), int.MaxValue);
        return pixels > short.MaxValue ? -1 : (short)pixels;
    }

    /// <summary>
    /// SPLIT(columns, rows) (0f.47 in 1.5): splits the window after as many columns and rows from the upper-left pane's
    /// first, a fraction taking that part of the next column's width or of a row's height; 0 removes a split and one
    /// left out keeps it. A window that was not split starts its new pane at the first column or row past the whole
    /// ones. False, for #VALUE!, while the panes are frozen or for a negative count, the column count already carried
    /// out when only the rows are negative (`Split Panes` SP04, SP05, SP18).
    /// </summary>
    public static bool Split(ExcelWindow window, ExcelSheetState state, WindowRect screen, double? columns, double? rows)
    {
        if (window.PanesFrozen)
        {
            return false;
        }

        int down = Math.Abs(Signed(window.VerticalSplit)), across = Math.Abs(Signed(window.HorizontalSplit));
        if (columns is { } columnCount)
        {
            if (columnCount < 0)
            {
                return false;
            }

            down = Math.Max(ColumnPixels(window, state, columnCount) - 1, 0);
            if (window.VerticalSplit == 0)
            {
                window.LeftColumnRightPanes = (byte)Math.Min(Whole(columnCount) + window.LeftColumn, MaxColumn);
            }
        }

        if (rows is { } rowCount)
        {
            int pixels = RowPixels(state.CachedRowHeight, rowCount);
            if (pixels > 0 && window.DisplayHeadings)
            {
                pixels = (short)(pixels + state.CachedRowHeight);
            }

            if (pixels < 0)
            {
                return false;
            }

            across = Math.Max(pixels - 1, 0);
            if (window.HorizontalSplit == 0)
            {
                window.TopRowLowerPanes = (ushort)Math.Min(Whole(rowCount) + window.TopRow, MaxRow);
            }
        }

        // A split that leaves the right or lower pane less than its bar and scroll bar is hidden.
        int room = WindowGeometry.SplitBar + WindowGeometry.ScrollBar;
        window.VerticalSplit = Store(down >= screen.Width - room ? -down : down);
        window.HorizontalSplit = Store(across >= screen.Height - room ? -across : across);
        WindowPane.Refresh(window, state, screen);
        window.ActivePane = (byte)(window.ActivePane & (Signed(window.VerticalSplit) > 0 ? ~0 : ~RightPanes) & (Signed(window.HorizontalSplit) > 0 ? ~0 : ~LowerPanes));
        return true;
    }

    /// <summary>
    /// Whether FREEZE.PANES can freeze or unfreeze the window (0e.16 in 1.5): frozen already, or split below the heading
    /// row with rows left under it or right of the row headings with columns left right of it (both, when split both
    /// ways; a hidden split counts). Otherwise FREEZE.PANES gives #VALUE! (`Split Panes` SP17, FZ18, FZ19).
    /// </summary>
    public static bool CanFreeze(ExcelWindow window, ExcelSheetState state)
    {
        int lastColumn = MaxColumn;
        while (lastColumn >= 0 && state.GetColumnWidth(lastColumn) == 0)
        {
            lastColumn--;
        }

        int down = Math.Abs(Signed(window.VerticalSplit)), across = Math.Abs(Signed(window.HorizontalSplit));
        int headingWidth = window.DisplayHeadings ? window.RowHeadingWidth - 1 : 0;
        int headingHeight = window.DisplayHeadings ? state.CachedRowHeight - 1 : 0;
        bool rows = across > headingHeight && window.BottomRow < MaxRow;
        bool columns = down > headingWidth && window.RightColumn < lastColumn;
        return down != 0 && across == 0 && columns
            || rows && across != 0 && columns
            || rows && across != 0 && down == 0
            || window.PanesFrozen;
    }

    /// <summary>
    /// FREEZE.PANES(freeze) (0f.3e in 1.5): freezes the panes at the cell nearest the splits, the row and column whose
    /// edge is nearer, at least one past the upper-left pane's first, and moves each split onto it; or unfreezes them,
    /// leaving the splits where they are (`Split Panes` SP15, SP16, FZ12, FZ13).
    /// </summary>
    public static void Freeze(ExcelWindow window, ExcelSheetState state, WindowRect screen, bool frozen)
    {
        int rowHeight = state.CachedRowHeight;
        int across = Math.Abs(Signed(window.HorizontalSplit)) + 1, down = Math.Abs(Signed(window.VerticalSplit)) + 1;
        int rows = across / rowHeight - (window.DisplayHeadings ? 1 : 0);
        if (across % rowHeight > rowHeight / 2)
        {
            rows++;
        }

        int x = window.DisplayHeadings ? window.RowHeadingWidth : 0, columns = 0, last = 0;
        for (int column = window.LeftColumn; x < down && column <= MaxColumn; column++, columns++)
        {
            last = Width(window, state, column);
            x += last;
        }

        if (x - down > last / 2)
        {
            columns--;
        }

        int row = window.HorizontalSplit != 0 ? Math.Max(1, rows) + window.TopRow : 0;
        int frozenColumn = window.VerticalSplit != 0 ? Math.Max(1, columns) + window.LeftColumn : 0;
        Place(window, state, screen, row, frozenColumn, frozen);
    }

    /// <summary>
    /// Places the frozen lines again after the cells they follow changed (09.15 in 1.5): column widths, the font, rows
    /// or columns inserted or deleted, or what DISPLAY shows (`Split Panes` SP22, SP23, FZ01–FZ03).
    /// </summary>
    public static void Refreeze(ExcelWindow window, ExcelSheetState state, WindowRect screen)
    {
        if (window.PanesFrozen && window.FrozenRow is { } row && window.FrozenColumn is { } column)
        {
            Place(window, state, screen, row, column, frozen: true);
        }
    }

    /// <summary>
    /// Hides each split a window's new size leaves no room past, and shows a hidden one there is room for again (17.0a in
    /// 1.00, 0f.10 in 1.5); the active pane loses a side whose split it hides (`Split Panes` FZ23).
    /// </summary>
    public static void Fit(ExcelWindow window, WindowRect screen)
    {
        int pane = window.ActivePane;
        window.VerticalSplit = Store(Fit(window, Signed(window.VerticalSplit), screen.Width, RightPanes, ref pane));
        window.HorizontalSplit = Store(Fit(window, Signed(window.HorizontalSplit), screen.Height, LowerPanes, ref pane));
        window.ActivePane = (byte)pane;
    }

    private static int Fit(ExcelWindow window, int split, int size, int side, ref int pane)
    {
        int bar = window.PanesFrozen ? (split > 0 ? 1 : 0) : WindowGeometry.SplitBar;
        int limit = size - bar - WindowGeometry.ScrollBar;
        if (split > 0 && split + bar >= limit)
        {
            pane &= ~side;
            return -split;
        }

        return split < 0 && -split + bar < limit ? -split : split;
    }

    // Sets the frozen row and column and, frozen, moves the splits onto their edges (0f.40 in 1.5): the lower panes start
    // at the row at least, the right ones at the column, and the frozen panes make the lower right one active.
    private static void Place(ExcelWindow window, ExcelSheetState state, WindowRect screen, int row, int column, bool frozen)
    {
        if (frozen)
        {
            int across = 0;
            if (row != 0)
            {
                window.TopRowLowerPanes = (ushort)Math.Max(row, window.TopRowLowerPanes);
                across = (row - window.TopRow + (window.DisplayHeadings ? 1 : 0)) * state.CachedRowHeight - 1;
                across = across >= screen.Height - WindowGeometry.ScrollBar ? -across : across;
            }

            int down = 0;
            if (column != 0)
            {
                window.LeftColumnRightPanes = (byte)Math.Max(column, window.LeftColumnRightPanes);
                int x = window.DisplayHeadings ? window.RowHeadingWidth : 0;
                for (int each = window.LeftColumn; each < column; each++)
                {
                    x += Width(window, state, each);
                }

                down = x - 1;
                down = down >= screen.Width - WindowGeometry.ScrollBar ? -down : down;
            }

            window.HorizontalSplit = Store(across);
            window.VerticalSplit = Store(down);
        }

        window.PanesFrozen = frozen;
        WindowPane.Refresh(window, state, screen);
        window.FrozenRow = (ushort)row;
        window.FrozenColumn = (ushort)column;
        if (frozen)
        {
            window.ActivePane = (byte)((window.HorizontalSplit != 0 ? LowerPanes : 0) | (window.VerticalSplit != 0 ? RightPanes : 0));
        }
    }

    // The pixels from the window's left to after as many columns from the upper-left pane's first, the row headings
    // first: the whole columns, then the fraction of the next one's width (0f.45 in 1.5).
    private static int ColumnPixels(ExcelWindow window, ExcelSheetState state, double count)
    {
        if (count == 0)
        {
            return 0;
        }

        int whole = Whole(count), x = window.DisplayHeadings ? window.RowHeadingWidth : 0, column = window.LeftColumn;
        for (int i = 0; i < whole && column <= MaxColumn; i++)
        {
            x += Width(window, state, column++);
        }

        return column <= MaxColumn ? x + (int)Math.Truncate(Width(window, state, column) * (count - whole)) : x;
    }

    // A count's whole part, kept to what the sheet can hold.
    private static int Whole(double count) => (int)Math.Min(Math.Truncate(count), ExcelCellGrid.MaxRows);

    // A column's width as the window shows it: twice the sheet's with formulas shown (spec §13).
    private static int Width(ExcelWindow window, ExcelSheetState state, int column)
        => window.DisplayFormulas ? 2 * state.GetColumnWidth(column) : state.GetColumnWidth(column);

    private static int Signed(ushort split) => (short)split;

    private static ushort Store(int split) => unchecked((ushort)(short)split);
}
