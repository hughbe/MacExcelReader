namespace MacExcelReader;

/// <summary>The kind of box ALERT(message, type) shows: its type.</summary>
public enum ExcelAlertType
{
    /// <summary>A question with OK and Cancel (1): ALERT gives whether OK was clicked.</summary>
    Confirmation = 1,

    /// <summary>A note with only OK (2).</summary>
    Note = 2,

    /// <summary>A caution with only OK (3).</summary>
    Caution = 3,
}
