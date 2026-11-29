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

/// <summary>PASTE.SPECIAL's first argument: what of the copied cells it pastes.</summary>
internal enum PastePart
{
    All = 1,
    Formulas,
    Values,
    Formats,
}

/// <summary>PASTE.SPECIAL's second argument: how a pasted value combines with the one it lands on.</summary>
internal enum PasteOperation
{
    None = 1,
    Add,
    Subtract,
    Multiply,
    Divide,
}

/// <summary>DATA.SERIES's first argument: whether each series runs along a row or down a column.</summary>
internal enum SeriesIn
{
    Rows = 1,
    Columns,
}

/// <summary>DATA.SERIES's second argument: how each value follows from the one before.</summary>
internal enum SeriesType
{
    /// <summary>Adds the step.</summary>
    Linear = 1,

    /// <summary>Multiplies by the step.</summary>
    Growth,

    /// <summary>Adds the step in days, weekdays, months or years.</summary>
    Date,
}

/// <summary>DATA.SERIES's third argument: the unit a date series steps in.</summary>
internal enum DateUnit
{
    Day = 1,
    Weekday,
    Month,
    Year,
}
