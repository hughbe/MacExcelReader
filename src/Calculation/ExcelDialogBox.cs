namespace MacExcelReader;

/// <summary>The kind of an item in a DIALOG.BOX table (Excel 1.5): the number in its first column.</summary>
public enum ExcelDialogItemType
{
    /// <summary>An OK button that Return presses (1).</summary>
    DefaultOkButton = 1,

    /// <summary>A Cancel button (2).</summary>
    CancelButton = 2,

    /// <summary>An OK button that Return does not press (3).</summary>
    OkButton = 3,

    /// <summary>A Cancel button that Return presses (4).</summary>
    DefaultCancelButton = 4,

    /// <summary>Text (5).</summary>
    Text = 5,

    /// <summary>An edit box whose answer is text (6).</summary>
    TextEdit = 6,

    /// <summary>An edit box whose answer is a whole number (7).</summary>
    IntegerEdit = 7,

    /// <summary>An edit box whose answer is a number (8).</summary>
    NumberEdit = 8,

    /// <summary>An edit box whose answer is a formula, kept as R1C1 text (9).</summary>
    FormulaEdit = 9,

    /// <summary>An edit box whose answer is a reference, kept as R1C1 text (10).</summary>
    ReferenceEdit = 10,

    /// <summary>A group of the option buttons that follow it (11).</summary>
    OptionGroup = 11,

    /// <summary>An option button of the group before it (12).</summary>
    OptionButton = 12,

    /// <summary>A check box (13).</summary>
    CheckBox = 13,

    /// <summary>A box drawn round other items (14).</summary>
    GroupBox = 14,

    /// <summary>A list of the cells its text names (15).</summary>
    ListBox = 15,

    /// <summary>A list that puts its choice into the edit box before it (16).</summary>
    LinkedListBox = 16,

    /// <summary>One of the System's icons, its text 1 to 3 (17).</summary>
    Icon = 17,

    /// <summary>
    /// A list meant for the files in a folder (18), which Excel 1.5 for the Macintosh makes a list box (15) of the cells
    /// its text names.
    /// </summary>
    LinkedFileListBox = 18,

    /// <summary>
    /// A list meant for the folders on a disk (19), which Excel 1.5 for the Macintosh makes a list box (15) of the cells
    /// its text names.
    /// </summary>
    LinkedDriveDirectoryBox = 19,

    /// <summary>Text meant for the folder shown (20), which Excel 1.5 for the Macintosh shows as text (5).</summary>
    DirectoryText = 20,
}

/// <summary>
/// A dialog box a macro shows with DIALOG.BOX (Excel 1.5), as the runner hands it to
/// <see cref="ExcelMacroRunner.DialogBox"/>: its place, size and title, and its items with what they start with. The
/// host changes the items as someone at the dialog would and gives back the button chosen.
/// </summary>
public sealed class ExcelDialogBox
{
    internal ExcelDialogBox(string title, int? x, int? y, int? width, int? height, IReadOnlyList<ExcelDialogItem> items, ExcelDialogItem? focus)
    {
        Title = title;
        X = x;
        Y = y;
        Width = width;
        Height = height;
        Items = items;
        Focus = focus;
    }

    /// <summary>Gets the dialog's title: the text of the table's first row, empty for none.</summary>
    public string Title { get; }

    /// <summary>Gets the left of the dialog, in pixels, from the first row's second column; null where Excel places it (blank or 0).</summary>
    public int? X { get; }

    /// <summary>Gets the top of the dialog, in pixels.</summary>
    public int? Y { get; }

    /// <summary>Gets the dialog's width, in pixels.</summary>
    public int? Width { get; }

    /// <summary>Gets the dialog's height, in pixels.</summary>
    public int? Height { get; }

    /// <summary>Gets the dialog's items, one for each row of the table after the first.</summary>
    public IReadOnlyList<ExcelDialogItem> Items { get; }

    /// <summary>
    /// Gets the item that has the focus as the dialog comes up: the one whose row the first row's last column names, or
    /// the first edit box.
    /// </summary>
    public ExcelDialogItem? Focus { get; }
}

/// <summary>
/// An item of an <see cref="ExcelDialogBox"/>: a row of the DIALOG.BOX table. Its type, place, size and text come from
/// the row; <see cref="EditText"/>, <see cref="IsChecked"/> and <see cref="Selected"/> start as the row's last column
/// sets them and are what the host changes.
/// </summary>
public sealed class ExcelDialogItem
{
    internal ExcelDialogItem(int position, ExcelDialogItemType type, int? x, int? y, int? width, int? height, string text)
    {
        Position = position;
        Type = type;
        X = x;
        Y = y;
        Width = width;
        Height = height;
        Text = text;
    }

    /// <summary>Gets the item's row in the table, counting the first row as 0: what DIALOG.BOX gives for a button.</summary>
    public int Position { get; }

    /// <summary>Gets the item's type.</summary>
    public ExcelDialogItemType Type { get; }

    /// <summary>Gets the left of the item, in pixels from the dialog's; null where Excel places it (blank or 0).</summary>
    public int? X { get; }

    /// <summary>Gets the top of the item, in pixels from the dialog's.</summary>
    public int? Y { get; }

    /// <summary>Gets the item's width, in pixels.</summary>
    public int? Width { get; }

    /// <summary>Gets the item's height, in pixels.</summary>
    public int? Height { get; }

    /// <summary>Gets the item's text: a button's, check box's or group's title, or the reference a list box shows.</summary>
    public string Text { get; }

    /// <summary>Gets whether the item is a button that closes the dialog.</summary>
    public bool IsButton => Type is >= ExcelDialogItemType.DefaultOkButton and <= ExcelDialogItemType.DefaultCancelButton;

    /// <summary>Gets whether the item is a Cancel button, which closes the dialog with FALSE and keeps the table as it was.</summary>
    public bool IsCancel => Type is ExcelDialogItemType.CancelButton or ExcelDialogItemType.DefaultCancelButton;

    /// <summary>Gets whether the item is an edit box.</summary>
    public bool IsEdit => Type is >= ExcelDialogItemType.TextEdit and <= ExcelDialogItemType.ReferenceEdit;

    /// <summary>
    /// Gets or sets an edit box's text: what is typed into it. It starts as the row's last column shows, a formula or
    /// reference in the sheet's style.
    /// </summary>
    public string EditText { get; set; } = "";

    /// <summary>
    /// Gets or sets whether a check box is ticked; null for one that is grey, as one whose last column is neither a
    /// number nor a logical value starts, which DIALOG.BOX gives as #N/A.
    /// </summary>
    public bool? IsChecked { get; set; }

    /// <summary>
    /// Gets or sets the choice of an option group (its option buttons numbered from 1) or a list box (its cells
    /// numbered from 1); 0 for none, which DIALOG.BOX gives as #N/A.
    /// </summary>
    public int Selected { get; set; }

    /// <summary>Gets the option group an option button belongs to, whose <see cref="Selected"/> numbers its buttons; null for other items.</summary>
    public ExcelDialogItem? Group { get; internal set; }

    /// <summary>Gets the lines a list box shows: its cells' values as text, empty for one whose text names no cells.</summary>
    public IReadOnlyList<string> ListItems { get; internal set; } = [];
}
