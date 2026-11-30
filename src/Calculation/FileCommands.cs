using System.Buffers;

namespace MacExcelReader;

/// <summary>SAVE.AS's second argument: the kind of file it writes.</summary>
internal enum SaveFileType
{
    Normal = 1,
    Sylk,
}

/// <summary>NEW's argument: the kind of document it makes.</summary>
internal enum NewDocumentType
{
    Worksheet = 1,
    Chart,
    MacroSheet,
}

// The file commands (docs/Calculation.md, `File Commands`): NEW, OPEN, OPEN.LINKS, SAVE, SAVE.AS, CLOSE and FILE.DELETE.
// Excel keeps its windows front to back; the runner keeps them in ExcelMacroRunner.Windows, the active document's first,
// with each title's document in DocumentsByTitle.
internal sealed partial class CommandSession
{
    // NEW(type): a new worksheet (1) or macro sheet (3) in front, named Worksheet2, Worksheet3 … or Macro1 … from a
    // count that closing does not lower. A chart, which needs data selected, is not carried out.
    private Operand New(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (typeArgument, _) = arguments;
        var type = NewDocumentType.Worksheet;
        if (typeArgument.IsGiven() && !TryCode(e, typeArgument, NewDocumentType.Worksheet, NewDocumentType.MacroSheet, out type) || type == NewDocumentType.Chart)
        {
            return Operand.Missing;
        }

        bool macro = type == NewDocumentType.MacroSheet;
        var document = macro ? ExcelDocument.CreateMacroSheet() : ExcelDocument.CreateWorksheet();
        string title = macro ? MacroSheetTitle + ++Runner.MacroSheetsCreated : WorksheetTitle + ++Runner.WorksheetsCreated;
        Bring(title, document);
        return Operand.Of(true);
    }

    // The names Excel gives new documents, before their number.
    private const string WorksheetTitle = "Worksheet", MacroSheetTitle = "Macro";

    // OPEN(name, update links): the document of that name, from the runner's DocumentResolver, in front under the name
    // as given. A name already open, or one the resolver does not know, is not carried out.
    private Operand Open(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (nameArgument, _) = arguments;
        if (!FormulaEvaluator.TryText(e.ToValue(nameArgument), out string name, out _))
        {
            return Operand.Missing;
        }

        return OpenNamed(name) ? Operand.Of(true) : Operand.Missing;
    }

    // OPEN.LINKS(name, …): each document named opened as OPEN opens it.
    private Operand OpenLinks(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        if (arguments.Length == 0)
        {
            return Operand.Missing;
        }

        foreach (var argument in arguments)
        {
            if (!FormulaEvaluator.TryText(e.ToValue(argument), out string name, out _) || !OpenNamed(name))
            {
                return Operand.Missing;
            }
        }

        return Operand.Of(true);
    }

    private bool OpenNamed(string name)
    {
        if (Runner.Windows.Exists(title => ExcelText.Equal(title, name)) || Runner.Resolve(name) is not { } document)
        {
            return false;
        }

        Bring(name, document);
        return true;
    }

    // SAVE(): the active document written under its window's title through the runner's WriteFile.
    private Operand Save()
    {
        if (Runner.ActiveDocument is not { } document || Runner.Windows.Count == 0 || !Write(Runner.Windows[0], document, SaveFileType.Normal))
        {
            return Operand.Missing;
        }

        return Operand.Of(true);
    }

    // SAVE.AS(name, type): the active document written under the name, as a normal file (1) or SYLK (2), its window
    // taking the name (`File Commands`: Worksheet2 saved as Test:N1 is titled Test:N1).
    private Operand SaveAs(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (nameArgument, typeArgument) = arguments;
        var type = SaveFileType.Normal;
        if (Runner.ActiveDocument is not { } document || Runner.Windows.Count == 0
            || !FormulaEvaluator.TryText(e.ToValue(nameArgument), out string name, out _)
            || typeArgument.IsGiven() && !TryCode(e, typeArgument, SaveFileType.Normal, SaveFileType.Sylk, out type)
            || !Write(name, document, type))
        {
            return Operand.Missing;
        }

        Runner.Rename(Runner.Windows[0], name);
        return Operand.Of(true);
    }

    private bool Write(string name, ExcelDocument document, SaveFileType type)
    {
        if (Runner.WriteFile is not { } write)
        {
            return false;
        }

        StoreSelection();
        byte[] bytes;
        if (type == SaveFileType.Sylk)
        {
            var buffer = new ArrayBufferWriter<byte>();
            document.ExportSylk(buffer, Runner.Version);
            bytes = buffer.WrittenSpan.ToArray();
        }
        else
        {
            bytes = document.ToArray();
        }

        if (!write(name, bytes))
        {
            return false;
        }

        Runner.Changed.Remove(document);
        return true;
    }

    // CLOSE(save): closes the front window, the next coming to the front (`File Commands`). Excel 1.5's save TRUE saves
    // it first. A document changed since it was last saved, with no save argument, asks whether to save it, which is
    // not carried out.
    private Operand Close(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (saveArgument, _) = arguments;
        if (Runner.ActiveDocument is not { } document || Runner.Windows.Count == 0)
        {
            return Operand.Missing;
        }

        bool? save = Logical(e, saveArgument);
        if (save is true && !Write(Runner.Windows[0], document, SaveFileType.Normal) || save is null && Runner.Changed.Contains(document))
        {
            return Operand.Missing;
        }

        StoreSelection();
        Runner.Forget(Runner.Windows[0]);
        Runner.Windows.RemoveAt(0);
        Runner.Changed.Remove(document);
        Runner.FindMode = false;
        if (Runner.Windows.Count > 0 && Runner.DocumentTitled(Runner.Windows[0]) is { } next)
        {
            Activate(next);
        }
        else
        {
            Runner.ActiveDocument = null;
        }

        return Operand.Of(true);
    }

    // FILE.DELETE(name): the file deleted through the runner's DeleteFile.
    private Operand FileDelete(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (nameArgument, _) = arguments;
        if (Runner.DeleteFile is not { } delete || !FormulaEvaluator.TryText(e.ToValue(nameArgument), out string name, out _))
        {
            return Operand.Missing;
        }

        return delete(name) ? Operand.Of(true) : Operand.Missing;
    }

    // A document brought to the front under a title, active with its window's saved selection.
    private void Bring(string title, ExcelDocument document)
    {
        StoreSelection();
        Runner.Windows.Insert(0, title);
        Runner.Remember(title, document);
        Activate(document);
    }

    // Makes a document active, with the selection and active cell its window holds.
    private void Activate(ExcelDocument document)
    {
        Runner.ActiveDocument = document;
        if (document.Windows is [var window, ..] && window.Selection.Count > 0)
        {
            Runner.Selection = [.. window.Selection];
            Runner.ActiveCell = new ExcelCellAddress(window.ActiveRow, window.ActiveColumn);
        }
    }

    // Keeps the active document's selection in its window, as Excel's window holds it, before another comes to the
    // front or it is saved.
    private void StoreSelection()
    {
        if (Runner.ActiveDocument is not { Windows: [var window, ..] })
        {
            return;
        }

        window.Selection.Clear();
        window.Selection.AddRange(Runner.Selection);
        window.ActiveRow = (ushort)Runner.ActiveCell.Row;
        window.ActiveColumn = (byte)Runner.ActiveCell.Column;
        int area = 0;
        for (int i = 0; i < Runner.Selection.Count; i++)
        {
            var range = Runner.Selection[i];
            if (range.FirstRow <= Runner.ActiveCell.Row && Runner.ActiveCell.Row <= range.LastRow && range.FirstColumn <= Runner.ActiveCell.Column && Runner.ActiveCell.Column <= range.LastColumn)
            {
                area = i;
            }
        }

        window.ActiveArea = (ushort)area;
    }
}
