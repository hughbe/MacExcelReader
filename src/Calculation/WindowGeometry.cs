namespace MacExcelReader;

/// <summary>
/// The parts of a document window Excel 1.5 counts when GET.WINDOW, MOVE and SIZE turn the window's content rectangle
/// (spec §13) into its place, size and panes (docs/Calculation.md, `Macro Get`, `Split Windows`).
/// </summary>
internal static class WindowGeometry
{
    /// <summary>The frame's width: the window's x is its content's left plus this.</summary>
    public const int Frame = 1;

    /// <summary>The title bar's height, which the window's y and height take in.</summary>
    public const int TitleBar = 18;

    /// <summary>The width of a scroll bar, across the right and along the bottom of the content.</summary>
    public const int ScrollBar = 15;

    /// <summary>The width of a split bar: the right and lower panes start this far past their split.</summary>
    public const int SplitBar = 4;
}
