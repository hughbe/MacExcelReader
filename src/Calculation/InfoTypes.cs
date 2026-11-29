namespace MacExcelReader;

// The type numbers Excel 1.5's GET.CELL, GET.DOCUMENT, GET.WINDOW and GET.WORKSPACE take (docs/Calculation.md, 4e.01 in
// 1.5), named for what each reports.

/// <summary>GET.CELL's types.</summary>
internal enum CellInfo
{
    Reference = 1,
    Row,
    Column,
    Type,
    Contents,
    Formula,
    NumberFormat,
    Alignment,
    LeftBorder,
    RightBorder,
    TopBorder,
    BottomBorder,
    Shaded,
    Locked,
    Hidden,
    ColumnWidth,
    RowHeight,
    FontName,
    FontSize,
    Bold,
    Italic,
    Underline,
    StrikeThrough,
}

/// <summary>GET.DOCUMENT's types.</summary>
internal enum DocumentInfo
{
    Name = 1,
    Folder,
    Kind,
    Changed,
    ReadOnly,
    Password,
    ContentsProtected,
    WindowsProtected,
    FirstRow,
    LastRow,
    FirstColumn,
    LastColumn,
    Windows,
    CalculationMode,
    Iteration,
    MaxIterations,
    MaxChange,
    UpdatesRemoteReferences,
    PrecisionAsDisplayed,
    Date1904,
    FontName,
    FontSize,
    Bold,
    Italic,
    Underline,
    StrikeThrough,
}

/// <summary>GET.WINDOW's types.</summary>
internal enum WindowInfo
{
    Title = 1,
    Number,
    X,
    Y,
    Width,
    Height,
    Hidden,
    Formulas,
    Gridlines,
    Headings,
    Zeros,
    GridlineColor,
    FirstColumn,
    FirstRow,
    LastColumn,
    LastRow,
    ActivePane,
    SplitLeftAndRight,
    SplitUpperAndLower,
}

/// <summary>GET.WORKSPACE's types.</summary>
internal enum WorkspaceInfo
{
    Environment = 1,
    Version,
    FixedDecimals,
    R1C1,
    ScrollBars,
    StatusBar,
    FormulaBar,
    RemoteRequests,
    MenuKey,
    Mode,
    X,
    Y,
    ScreenWidth,
    ScreenHeight,
    WindowState,
    FreeMemory,
    TotalMemory,
    Coprocessor,
    Mouse,
}
