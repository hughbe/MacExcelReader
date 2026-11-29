namespace MacExcelReader;

// The type numbers Excel's commands take, named for what each does.

/// <summary>CLEAR's types: what it clears from the selection.</summary>
internal enum ClearType
{
    All = 1,
    Formats,
    Formulas,
}

/// <summary>INSERT's and EDIT.DELETE's shift: which cells move to make room or close the gap.</summary>
internal enum ShiftDirection
{
    /// <summary>The cells beside the selection move sideways.</summary>
    Sideways = 1,

    /// <summary>The cells below the selection move up or down.</summary>
    Vertically,
}
