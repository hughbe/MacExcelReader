using MacExcelReader.Internal;

namespace MacExcelReader;

// DIALOG.BOX(table) of Excel 1.5 (docs/Calculation.md, "DIALOG.BOX"; `Dialog Box`): a dialog built from a table of seven
// columns, its first row the dialog and each row after it an item. The runner hands it to the host's DialogBox, and on
// an OK button writes what the items hold into the table's last column, as Excel does.
internal sealed partial class CommandSession
{
    // The table's columns, in order.
    private enum DialogColumn
    {
        Type,
        X,
        Y,
        Width,
        Height,
        Text,
        Value,
    }

    private const int DialogColumns = (int)DialogColumn.Value + 1;

    // Excel 1.5 makes at most 64 items, a titled option group and a group box each taking a second for its frame, and at
    // most four lists (`49.00` in 1.5).
    private const int MaxDialogItems = 64, MaxDialogLists = 4;

    // The icons an icon item's text numbers: stop, note and caution.
    private const int FirstIcon = 1, LastIcon = 3;

    private Operand DialogBox(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        if (Runner.DialogBox is null || active is null || arguments.IsEmpty)
        {
            return Operand.Missing;
        }

        var tableArgument = arguments[0];
        if (tableArgument.Kind != OperandKind.Reference)
        {
            return Operand.Of(ExcelError.Value);
        }

        var table = tableArgument.GetArea(0);
        if (table.Columns < DialogColumns || table.Rows < 2 || !TryReadDialog(e, table, active, out var dialog))
        {
            return Operand.Of(ExcelError.Value);
        }

        // The host answers until an OK button closes the dialog with every edit box's text one its type takes, as Excel
        // keeps the dialog up after "Number is invalid".
        Span<Operand> answers = new Operand[dialog.Items.Count];
        for (int asked = 0; asked < 100; asked++)
        {
            int? chosen = Runner.DialogBox(dialog);
            var button = chosen is { } position ? Button(dialog, position) : null;
            if (chosen is null || button is { IsCancel: true })
            {
                return Operand.Of(false);
            }

            if (button is null || !TryReadEdits(e, dialog, active, answers))
            {
                continue;
            }

            WriteDialog(e, table, dialog, answers);
            return Operand.Of(button.Position);
        }

        return Operand.Missing;
    }

    private static ExcelDialogItem? Button(ExcelDialogBox dialog, int position)
    {
        foreach (var item in dialog.Items)
        {
            if (item.Position == position && item.IsButton)
            {
                return item;
            }
        }

        return null;
    }

    // The dialog the table describes, or false for one Excel refuses: an item type that is not 1 to 20, a place or size
    // that is not a number, an option button outside a group, a fifth list, an icon other than 1 to 3, too many items,
    // or an edit box whose last column its type cannot take.
    private bool TryReadDialog(FormulaEvaluator e, CellArea table, ExcelCalculator active, out ExcelDialogBox dialog)
    {
        dialog = null!;
        int top = table.FirstRow, left = table.FirstColumn;
        if (!TryPlace(e, table, top, out int? dialogX, out int? dialogY, out int? dialogWidth, out int? dialogHeight)
            || !TryCellNumber(e.CellValue(table, top, left + (int)DialogColumn.Value), out int? focusRow))
        {
            return false;
        }

        var items = new List<ExcelDialogItem>(table.Rows - 1);
        int count = 0, lists = 0, options = 0;
        ExcelDialogItem? group = null;
        for (int row = top + 1; row <= table.LastRow; row++)
        {
            if (!TryCellNumber(e.CellValue(table, row, left), out int? typeNumber)
                || typeNumber is not { } number || number < (int)ExcelDialogItemType.DefaultOkButton || number > (int)ExcelDialogItemType.DirectoryText
                || !TryPlace(e, table, row, out int? x, out int? y, out int? width, out int? height))
            {
                return false;
            }

            var type = (ExcelDialogItemType)number;
            var cell = e.CellValue(table, row, left + (int)DialogColumn.Text);
            string text = cell.IsEmpty || !e.TryText(cell, out string t, out _) ? "" : t;

            // A group takes the option buttons that follow it, up to an item of another type.
            if (type != ExcelDialogItemType.OptionButton)
            {
                FinishGroup();
            }
            else if (group is null)
            {
                return false;
            }

            var item = new ExcelDialogItem(row - top, type, x, y, width, height, text);
            switch (type)
            {
                case ExcelDialogItemType.OptionGroup:
                    group = item;
                    options = 0;
                    count += text.Length > 0 ? 2 : 1;
                    break;
                case ExcelDialogItemType.GroupBox:
                    count += 2;
                    break;
                case ExcelDialogItemType.OptionButton:
                    item.Group = group;
                    options++;
                    count++;
                    break;
                case ExcelDialogItemType.ListBox or ExcelDialogItemType.LinkedListBox or ExcelDialogItemType.LinkedFileListBox
                    or ExcelDialogItemType.LinkedDriveDirectoryBox:
                    if (++lists > MaxDialogLists)
                    {
                        return false;
                    }

                    count++;
                    break;
                case ExcelDialogItemType.Icon:
                    if (!TryCellNumber(cell, out int? icon) || icon is not (>= FirstIcon and <= LastIcon))
                    {
                        return false;
                    }

                    count++;
                    break;
                default:
                    count++;
                    break;
            }

            if (!TryStart(e, item, table, row, active))
            {
                return false;
            }

            items.Add(item);
        }

        FinishGroup();
        if (count > MaxDialogItems)
        {
            return false;
        }

        string title = e.CellValue(table, top, left + (int)DialogColumn.Text) is { IsEmpty: false } titleCell && e.TryText(titleCell, out string titleText, out _) ? titleText : "";
        ExcelDialogItem? focus = null;
        foreach (var item in items)
        {
            if (focusRow is { } focused ? item.Position == focused : item.IsEdit)
            {
                focus = item;
                break;
            }
        }

        dialog = new ExcelDialogBox(title, dialogX, dialogY, dialogWidth, dialogHeight, items, focus);
        return true;

        // The group's choice from its last column: a number cut to a whole one, 1 when it is empty or below 1, and none
        // when it is past the group's options or not a number.
        void FinishGroup()
        {
            if (group is not null)
            {
                group.Selected = Choice(e.CellValue(table, top + group.Position, left + (int)DialogColumn.Value), options);
                group = null;
            }
        }
    }

    // An item's or the dialog's place and size: each a number cut to a whole one, or null where it is blank or 0, which
    // Excel places itself.
    private static bool TryPlace(FormulaEvaluator e, in CellArea table, int row, out int? x, out int? y, out int? width, out int? height)
    {
        int left = table.FirstColumn;
        x = y = width = height = null;
        return TryPosition(e.CellValue(table, row, left + (int)DialogColumn.X), out x)
            && TryPosition(e.CellValue(table, row, left + (int)DialogColumn.Y), out y)
            && TryPosition(e.CellValue(table, row, left + (int)DialogColumn.Width), out width)
            && TryPosition(e.CellValue(table, row, left + (int)DialogColumn.Height), out height);

        static bool TryPosition(ExcelValue value, out int? position)
        {
            bool read = TryCellNumber(value, out position);
            position = position == 0 ? null : position;
            return read;
        }
    }

    // A group's or list's choice from its last column, of so many options: a number cut to a whole one, 1 when it is
    // empty or below 1, and 0 (none) past the options or for anything but a number.
    private static int Choice(ExcelValue value, int options)
        => options == 0 || !TryCellNumber(value, out int? chosen) ? 0
            : chosen is not { } n || n < 1 ? 1
            : n <= options ? n : 0;

    // A number in the table, cut toward zero to a whole one (2.5 is 2, -2.5 is -2); null for an empty cell. Text, a
    // logical value and an error are not numbers.
    private static bool TryCellNumber(ExcelValue value, out int? number)
    {
        number = null;
        switch (value.Kind)
        {
            case ExcelValueKind.Empty:
                return true;
            case ExcelValueKind.Number:
                number = (int)Math.Clamp(Math.Truncate(value.Number), int.MinValue, int.MaxValue);
                return true;
            default:
                return false;
        }
    }

    // What an item starts with, from its last column (`49.01` in 1.5): an edit box the value as its cell shows it, a
    // formula or a reference in A1 style; a check box ticked by TRUE, clear when empty and grey for anything else; a list the
    // cells its text names, R1C1 style, on the table's document or after "!" the active one, or a name, its choice a
    // number cut to a whole one, 1 when empty or below 1, none past its cells or for text. False for an edit box whose
    // text its type cannot take.
    private bool TryStart(FormulaEvaluator e, ExcelDialogItem item, in CellArea table, int row, ExcelCalculator active)
    {
        var value = e.CellValue(table, row, table.FirstColumn + (int)DialogColumn.Value);
        if (item.IsEdit)
        {
            // The box starts from the value as its cell shows it in its column (`49.0d` in 1.5): 3.7 formatted 0 is 4, and
            // General in the macro sheet's standard column 10 characters, so 2147483648.9 is 2147483649 (`Dialog Box`).
            var document = (table.Source ?? e.Calculator).Document;
            int column = table.FirstColumn + (int)DialogColumn.Value;
            string text = value.IsEmpty ? "" : ExcelValueFormatter.FormatInColumn(value, document.Cells.Find(row, column), document, column, Runner.Version, Runner.Language);
            if (item.Type == ExcelDialogItemType.FormulaEdit && text.StartsWith('=') && R1C1Formula.TryToA1(text, Runner.ActiveCell, out string a1, out _, language: Runner.Language))
            {
                text = a1;
            }
            else if (item.Type == ExcelDialogItemType.ReferenceEdit && text.Length > 0 && WorksheetFunctions.TryReadReference(e, text, a1: false, out var area))
            {
                text = WorksheetFunctions.AbsoluteA1(area);
            }

            item.EditText = text;
            return text.Length == 0 || ReadAnswer(e, text, EditType(item.Type), active).Kind != OperandKind.Missing;
        }

        switch (item.Type)
        {
            case ExcelDialogItemType.CheckBox:
                item.IsChecked = value.Kind == ExcelValueKind.Boolean ? value.Boolean : value.IsEmpty ? false : null;
                break;
            case ExcelDialogItemType.ListBox or ExcelDialogItemType.LinkedListBox or ExcelDialogItemType.LinkedFileListBox
                or ExcelDialogItemType.LinkedDriveDirectoryBox:
            {
                item.ListItems = ListItems(e, item.Text, active);
                item.Selected = Choice(value, item.ListItems.Count);
                break;
            }
        }

        return true;
    }

    // The type INPUT reads an edit box's answer as: text, a number, a formula or a reference.
    private static ExcelValueTypes EditType(ExcelDialogItemType type) => type switch
    {
        ExcelDialogItemType.TextEdit => ExcelValueTypes.Text,
        ExcelDialogItemType.IntegerEdit or ExcelDialogItemType.NumberEdit => ExcelValueTypes.Number,
        ExcelDialogItemType.ReferenceEdit => ExcelValueTypes.Reference,
        _ => ExcelValueTypes.None,
    };

    // A list's lines: the values of the cells its text names, as text.
    private static List<string> ListItems(FormulaEvaluator e, string text, ExcelCalculator active)
    {
        var lines = new List<string>();
        if (!TryListArea(e, text, active, out var area))
        {
            return lines;
        }

        for (int row = area.FirstRow; row <= area.LastRow; row++)
        {
            for (int column = area.FirstColumn; column <= area.LastColumn; column++)
            {
                var value = e.CellValue(area, row, column);
                lines.Add(!value.IsEmpty && e.TryText(value, out string line, out _) ? line : "");
            }
        }

        return lines;
    }

    private static bool TryListArea(FormulaEvaluator e, string text, ExcelCalculator active, out CellArea area)
    {
        area = default;
        if (text.Length == 0)
        {
            return false;
        }

        if (text[0] == '!')
        {
            if (!WorksheetFunctions.TryReadReference(e, text[1..], a1: false, out area))
            {
                return false;
            }

            area = area with { Source = active };
            return true;
        }

        if (WorksheetFunctions.TryReadReference(e, text, a1: false, out area))
        {
            return true;
        }

        // A name of the table's document, defined as one area.
        return e.Calculator.Document.FindName(text) is { } name
            && WorksheetFunctions.TryReadReference(e, name.GetDefinitionText(e.Calculator.Document), a1: true, out area);
    }

    // Every edit box's text read as its type, as Excel checks them all before it writes any; false when one cannot be.
    private bool TryReadEdits(FormulaEvaluator e, ExcelDialogBox dialog, ExcelCalculator active, Span<Operand> answers)
    {
        for (int i = 0; i < dialog.Items.Count; i++)
        {
            var item = dialog.Items[i];
            answers[i] = Operand.Missing;
            if (item.IsEdit && item.EditText.Length > 0)
            {
                answers[i] = ReadAnswer(e, item.EditText, EditType(item.Type), active);
                if (answers[i].Kind == OperandKind.Missing)
                {
                    return false;
                }
            }
        }

        return true;
    }

    // Writes each item's answer into its row's last column as a constant (`49.0b`, `49.09` in 1.5): an empty edit box
    // clears the cell; an integer box's number cut toward zero; a formula as R1C1 text; a reference as its document's
    // name and R1C1 text; a group's or list's choice, #N/A for none; a check box TRUE or FALSE, #N/A when grey. A locked
    // cell of a protected document is left as it is.
    private void WriteDialog(FormulaEvaluator e, in CellArea table, ExcelDialogBox dialog, ReadOnlySpan<Operand> answers)
    {
        var calculator = table.Source ?? e.Calculator;
        var document = calculator.Document;
        int column = table.FirstColumn + (int)DialogColumn.Value;
        for (int i = 0; i < dialog.Items.Count; i++)
        {
            var item = dialog.Items[i];
            ExcelValue? value = item.Type switch
            {
                _ when item.IsEdit => item.EditText.Length == 0 ? ExcelValue.Empty : EditValue(e, item.Type, answers[i]),
                ExcelDialogItemType.CheckBox => item.IsChecked is { } ticked ? ExcelValue.FromBoolean(ticked) : ExcelValue.FromError(ExcelError.NotAvailable),
                ExcelDialogItemType.OptionGroup or ExcelDialogItemType.ListBox or ExcelDialogItemType.LinkedListBox
                    or ExcelDialogItemType.LinkedFileListBox or ExcelDialogItemType.LinkedDriveDirectoryBox
                    => item.Selected > 0 ? ExcelValue.FromNumber(item.Selected) : ExcelValue.FromError(ExcelError.NotAvailable),
                _ => (ExcelValue?)null,
            };
            if (value is not { } written)
            {
                continue;
            }

            var address = new ExcelCellAddress(table.FirstRow + item.Position, column);
            if (document.State.IsProtected && (document.Cells.Find(address.Row, address.Column)?.IsLocked ?? true))
            {
                continue;
            }

            if (written.IsEmpty)
            {
                document.Cells.Find(address.Row, address.Column)?.Clear();
            }
            else
            {
                document.Cells[address].SetValue(written);
            }

            if (document.Kind == ExcelDocumentKind.MacroSheet)
            {
                calculator.SetMacroValue(address.Row, address.Column, written);
            }

            Runner.Entered(document, address);
        }

        // A macro sheet is not recalculated: its formulas are worked out as macros run them.
        if (document.Kind == ExcelDocumentKind.MacroSheet)
        {
            Runner.Changed.Add(document);
        }
        else
        {
            Recalculate(calculator);
        }
    }

    private static ExcelValue EditValue(FormulaEvaluator e, ExcelDialogItemType type, in Operand answer)
    {
        if (type == ExcelDialogItemType.ReferenceEdit && answer.Kind == OperandKind.Reference)
        {
            var area = answer.GetArea(0);
            string text = WorksheetFunctions.AbsoluteR1C1(area);
            return WorksheetFunctions.DocumentName(e, area.Source ?? e.Calculator) is { } name ? WorksheetFunctions.QuotedDocument(name) + "!" + text : text;
        }

        var value = e.ToValue(answer);
        return type == ExcelDialogItemType.IntegerEdit && value.Kind == ExcelValueKind.Number ? Math.Truncate(value.Number) : value;
    }
}
