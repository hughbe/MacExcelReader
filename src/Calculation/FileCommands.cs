using System.Buffers;

namespace MacExcelReader;

/// <summary>SAVE.AS's second argument: the kind of file it writes.</summary>
internal enum SaveFileType
{
    Normal = 1,
    Sylk,
    Text,
    Wks,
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
    // count that closing does not lower; or a chart (2) of the active area of the selection, Chart1, Chart2 … (`New
    // Charts`).
    private Operand New(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (typeArgument, _) = arguments;
        var type = NewDocumentType.Worksheet;
        // A type out of range gives #VALUE! (17.23 in 1.00; `Command Arguments`).
        if (typeArgument.IsGiven() && !TryCode(e, typeArgument, NewDocumentType.Worksheet, NewDocumentType.MacroSheet, out type))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (type == NewDocumentType.Chart)
        {
            return NewChart();
        }

        bool macro = type == NewDocumentType.MacroSheet;
        var document = macro ? ExcelDocument.CreateMacroSheet(Runner.Language) : ExcelDocument.CreateWorksheet(Runner.Language);
        if (document.Windows is [var created] && TryNewWindow(document, created.RowHeadingWidth, created.BottomRow, out var placed))
        {
            // Its window goes where NEW.WINDOW's would (`New Worksheet`: stepped past Worksheet1 to 73, 17).
            document.Windows[0] = placed;
        }

        string title = macro ? MacroSheetTitle + ++Runner.MacroSheetsCreated : WorksheetTitle + ++Runner.WorksheetsCreated;
        Runner.Unsaved.Add(document);
        Bring(title, document);
        return Operand.Of(true);
    }

    // The names Excel gives new documents, before their number.
    private const string WorksheetTitle = "Worksheet", MacroSheetTitle = "Macro", ChartTitle = "Chart";

    // NEW(2): a chart of the selection's active area, in front. Whole rows and columns, which Excel cuts to the cells
    // in use, are not carried out.
    private Operand NewChart()
    {
        if (Runner.ActiveDocument is not { } document || Runner.Windows.Count == 0)
        {
            return Operand.Missing;
        }

        var area = Runner.Selection[ActiveArea()];
        if (area.RowCount == ExcelCellGrid.MaxRows || area.ColumnCount == ExcelCellGrid.MaxColumns)
        {
            return Operand.Missing;
        }

        var chart = Charts.ChartDocument.CreateFromRange(document, area, Runner.Windows[0], Runner.Version, Runner.Language);
        PlaceNewChart(chart);
        StoreSelection();
        Runner.ShowChart(ChartTitle + ++Runner.ChartsCreated, chart);
        return Operand.Of(true);
    }

    // OPEN(name, update links): the document of that name, from the runner's DocumentResolver, in front under the name
    // as given; one already open comes to the front. For a name the resolver does not know Excel puts up its Open
    // dialog to find the file, and the runner, with no one to ask, answers Cancel: #VALUE! (`Open Missing`, `Typed
    // Entries Driver`).
    private Operand Open(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (nameArgument, _) = arguments;
        if (!e.TryText(e.ToValue(nameArgument), out string name, out _))
        {
            return Operand.Missing;
        }

        return OpenNamed(name) ? Operand.Of(true) : Operand.Of(ExcelError.Value);
    }

    // OPEN.LINKS(name, …): each document named opened as OPEN opens it. An argument left out or #N/A names none, and with
    // no other the command opens nothing and gives TRUE (46.09 in 1.00; `Error Arguments`).
    private Operand OpenLinks(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        if (arguments.Length == 0)
        {
            return Operand.Missing;
        }

        foreach (var argument in arguments)
        {
            if (!argument.IsGiven() || e.ToValue(argument) is { Kind: ExcelValueKind.Error, Error: ExcelError.NotAvailable })
            {
                continue;
            }

            if (!e.TryText(e.ToValue(argument), out string name, out _))
            {
                return Operand.Missing;
            }

            if (!OpenNamed(name))
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        return Operand.Of(true);
    }

    private bool OpenNamed(string name)
    {
        int open = Runner.Windows.FindIndex(title => ExcelText.Equal(title, name));
        if (open >= 0)
        {
            // Already open: its window comes to the front (`File Commands`: OPEN of Test:D, in front, changed nothing).
            string title = Runner.Windows[open];
            if (Runner.ChartTitled(title) is { } chart)
            {
                StoreSelection();
                Runner.ShowChart(title, chart);
                return true;
            }

            if (Runner.DocumentTitled(title) is not { } shown)
            {
                return false;
            }

            StoreSelection();
            Runner.RememberFront();
            Runner.Windows.RemoveAt(open);
            Runner.Windows.Insert(0, title);
            Activate(shown);
            return true;
        }

        // A worksheet whose formulas need a cell table larger than the Mac's memory Excel refuses (`Open Refused`: OPEN of the
        // formula list's first part, with =IV16384, gave an error).
        if (Runner.Resolve(name) is not { } document || !document.CellTableFitsInMemory)
        {
            return false;
        }

        Bring(name, document);
        return true;
    }

    // SAVE(): the active document written under its window's title through the runner's WriteFile, as the type it was
    // last saved as (`WKS Formats Saved`: Driver's SAVE after SAVE.AS as WKS wrote WKS again).
    private Operand Save()
    {
        if (Runner.ActiveChart is { } chart)
        {
            return WriteChart(Runner.Windows[0], chart) ? Operand.Of(true) : Operand.Missing;
        }

        if (Runner.ActiveDocument is not { } document || Runner.Windows.Count == 0 || !Write(Runner.Windows[0], document, SavedType(document)))
        {
            return Operand.Missing;
        }

        return Operand.Of(true);
    }

    // SAVE.AS(name, type): the active document written under the name, as a normal file (1), SYLK (2), text (3) or WKS
    // (4), its window taking the name (`File Commands`: Worksheet2 saved as Test:N1 is titled Test:N1). What WKS cannot
    // hold Excel reports once, in an alert whose default button goes on, so a macro's SAVE.AS still gives TRUE.
    private Operand SaveAs(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (nameArgument, typeArgument) = arguments;
        // A type out of range gives #VALUE! (47.07 in 1.00).
        var type = SaveFileType.Normal;
        if (typeArgument.IsGiven() && !TryCode(e, typeArgument, SaveFileType.Normal, SaveFileType.Wks, out type))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (Runner.ActiveChart is { } chart)
        {
            // A chart saves only as a chart.
            if (!e.TryText(e.ToValue(nameArgument), out string chartName, out _)
                || type != SaveFileType.Normal
                || !WriteChart(chartName, chart))
            {
                return Operand.Missing;
            }

            Runner.Rename(Runner.Windows[0], chartName);
            return Operand.Of(true);
        }

        if (Runner.ActiveDocument is not { } document || Runner.Windows.Count == 0
            || !e.TryText(e.ToValue(nameArgument), out string name, out _)
            || !Write(name, document, type))
        {
            return Operand.Missing;
        }

        Runner.Rename(Runner.Windows[0], name);
        Runner.SavedTypes[document] = type;
        return Operand.Of(true);
    }

    // The type a document was last saved as with SAVE.AS; normal for the rest.
    private SaveFileType SavedType(ExcelDocument document) => Runner.SavedTypes.GetValueOrDefault(document, SaveFileType.Normal);

    private bool Write(string name, ExcelDocument document, SaveFileType type)
    {
        if (Runner.WriteFile is not { } write)
        {
            return false;
        }

        StoreSelection();

        // With calculation manual, saving a sheet changed since it was last recalculated recalculates every formula
        // first; one unchanged it saves as it is (`Recalculation` PSa, PVa).
        if (document.Kind == ExcelDocumentKind.Worksheet && document.State.CalculationMode == ExcelCalculationMode.Manual
            && Runner.HasChanges(document))
        {
            Runner.RecalculateAll(document);
            Runner.RecalculateChanges(Runner.CalculatorFor(document));
        }

        // A zoomed window saves as it is unzoomed: its own rectangle and what that shows (`Window Commands`, Z).
        ShowZoomed(document, zoomed: false);
        byte[] bytes;
        if (type == SaveFileType.Normal)
        {
            // A name DELETE.NAME left undefined that nothing uses any more is not saved, but one never used is
            // (`Name Removal`, `Name Removal 2`).
            document.RemoveUnusedNames(Runner.UnusedNamesKept(document), Runner.Language);
            bytes = document.ToArray();
        }
        else
        {
            var buffer = new ArrayBufferWriter<byte>();
            switch (type)
            {
                case SaveFileType.Sylk:
                    document.ExportSylk(buffer, Runner.Version);
                    break;
                case SaveFileType.Text:
                    document.ExportText(buffer, Runner.Version, Runner.Language);
                    break;
                default:
                    document.ExportWks(buffer, Runner.Version, Runner.Language);
                    break;
            }

            bytes = buffer.WrittenSpan.ToArray();
        }

        ShowZoomed(document, zoomed: true);

        if (!write(name, bytes))
        {
            return false;
        }

        Runner.Changed.Remove(document);
        return true;
    }

    // Works out the rows and columns of a document's zoomed windows for the screen, or for their own rectangles.
    private void ShowZoomed(ExcelDocument document, bool zoomed)
    {
        for (int i = 0; i < document.Windows.Count; i++)
        {
            var window = document.Windows[i];
            if (Runner.ZoomedWindows.Contains(window))
            {
                WindowPane.Refresh(window, document.State, zoomed ? Runner.ScreenRect(window) : null, active: i == 0);
            }
        }
    }

    private bool WriteChart(string name, Charts.ChartDocument chart) => Runner.WriteFile is { } write && write(name, chart.ToArray());

    // CLOSE(save): closes the front window, the next coming to the front (`File Commands`), or the Clipboard's. Excel 1.5's save TRUE saves
    // it first. In a macro Excel 1.00 does not ask whether to save a changed document: it closes it unsaved (`File
    // Commands`: a new sheet given 1 and closed was not saved, and CLOSE gave TRUE).
    private Operand Close(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (saveArgument, _) = arguments;
        if (Runner.ClipboardShown)
        {
            // The Clipboard's window closes, the document behind it in front again (`Window Commands`).
            Runner.ClipboardShown = false;
            return Operand.Of(true);
        }

        if (Runner.Windows.Count == 0 || Runner.ActiveDocument is null && Runner.ActiveChart is null)
        {
            return Operand.Missing;
        }

        bool? save = Logical(e, saveArgument);
        if (save is true && !(Runner.ActiveChart is { } chart ? WriteChart(Runner.Windows[0], chart) : Write(Runner.Windows[0], Runner.ActiveDocument!, SavedType(Runner.ActiveDocument!))))
        {
            return Operand.Missing;
        }

        StoreSelection();
        if (Runner.ActiveDocument is { Windows: [var closing, _, ..] } shown && Runner.RemoveWindow(shown, closing))
        {
            // One of the document's windows closes; the rest are numbered again (`Window Commands`).
            Runner.ZoomedWindows.Remove(closing);
        }
        else
        {
            if (Runner.ActiveChart is { } closingChart)
            {
                Runner.ZoomedWindows.Remove(closingChart);
            }

            if (Runner.ActiveDocument is { } document)
            {
                Runner.Changed.Remove(document);
                foreach (var window in document.Windows)
                {
                    Runner.ZoomedWindows.Remove(window);
                }
            }

            Runner.Forget(Runner.Windows[0]);
            Runner.Windows.RemoveAt(0);
        }

        Runner.ActiveDocument = null;
        Runner.ActiveChart = null;
        Runner.FindMode = false;
        if (Runner.Windows.Count > 0)
        {
            string front = Runner.Windows[0];
            if (Runner.ChartTitled(front) is { } nextChart)
            {
                Runner.ShowChart(front, nextChart);
            }
            else if (Runner.DocumentTitled(front) is { } next)
            {
                ShowInFront(next, Runner.WindowTitled(front));
            }
        }

        return Operand.Of(true);
    }

    // FILE.DELETE(name): the file deleted through the runner's DeleteFile.
    private Operand FileDelete(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (nameArgument, _) = arguments;
        if (Runner.DeleteFile is not { } delete || !e.TryText(e.ToValue(nameArgument), out string name, out _))
        {
            return Operand.Missing;
        }

        // A file that cannot be deleted gives #VALUE!, as Excel's "Can't find" cancelled does (`Macro Errors 1`).
        return delete(name) ? Operand.Of(true) : Operand.Of(ExcelError.Value);
    }

    // A document brought to the front under a title, active with its window's saved selection.
    private void Bring(string title, ExcelDocument document)
    {
        StoreSelection();
        Runner.RememberFront();
        Runner.Windows.Insert(0, title);
        Runner.Remember(title, document);
        Activate(document);
    }

    // Makes a document active, with the selection and active cell its window holds.
    private void Activate(ExcelDocument document) => Runner.ActiveDocument = document;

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
        window.ActiveArea = (ushort)ActiveArea();
    }

    // The selected area that holds the active cell (the last, where areas overlap).
    private int ActiveArea()
    {
        int area = 0;
        for (int i = 0; i < Runner.Selection.Count; i++)
        {
            if (Runner.Selection[i].Contains(Runner.ActiveCell))
            {
                area = i;
            }
        }

        return area;
    }
}
