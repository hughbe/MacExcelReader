using System.Buffers.Binary;
using System.Runtime.InteropServices;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// Runs command macros on documents held in memory, as Excel 1.x runs them (docs/Calculation.md): a macro sheet's
/// formulas are worked out down the column from the macro's first cell, and its commands change the documents: SELECT
/// picks cells on the active document, FORMULA enters R1C1 formula text or a typed value in the active cell,
/// DEFINE.NAME and DELETE.NAME change its names, CLEAR clears the selection, and each change recalculates what it touches, as Excel does.
/// </summary>
/// <remarks>
/// The documents a macro names (its <c>!A1</c> references are to <see cref="ActiveDocument"/>, the rest through
/// <see cref="DocumentResolver"/>) are changed in place. Commands the runner does not carry out make
/// <see cref="Run(string)"/> return false.
/// </remarks>
public sealed class ExcelMacroRunner
{
    private readonly ExcelCalculator _macros;
    private readonly Dictionary<ExcelDocument, ExcelCalculator> _calculators = [];
    private ExcelDocument? _active;

    /// <summary>Creates a runner for the macros on a macro sheet.</summary>
    /// <param name="macroSheet">The macro sheet whose macros run.</param>
    /// <param name="version">The release whose rules to follow.</param>
    /// <param name="language">The language macros read and write formulas in; null for the release's own
    /// (<see cref="ExcelLanguage.For"/>).</param>
    public ExcelMacroRunner(ExcelDocument macroSheet, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(macroSheet);
        MacroSheet = macroSheet;
        Version = version;
        Language = language ?? ExcelLanguage.For(version);
        _macros = new ExcelCalculator(macroSheet, version, Language) { DocumentResolver = Resolve };
        MeetNames(macroSheet);
    }

    /// <summary>Gets the macro sheet whose macros run.</summary>
    public ExcelDocument MacroSheet { get; }

    /// <summary>Gets the release whose rules the runner follows.</summary>
    public ExcelVersion Version { get; }

    /// <summary>Gets the language macros read and write formulas in.</summary>
    public ExcelLanguage Language { get; }

    /// <summary>
    /// Gets or sets how the runner finds the other documents macros name, by their names in the external-document
    /// table (a file name, or a path); see <see cref="ExcelCalculator.DocumentResolver"/>.
    /// </summary>
    public Func<string, ExcelDocument?>? DocumentResolver { get; set; }

    /// <summary>
    /// Gets or sets the clock the macros and the documents they change read: NOW, and the year of a date FORMULA enters
    /// with none (<c>31 Jan</c>). The system clock unless set; see <see cref="ExcelCalculator.TimeProvider"/>.
    /// </summary>
    public TimeProvider TimeProvider
    {
        get => _macros.TimeProvider;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            _macros.TimeProvider = value;
            foreach (var calculator in _calculators.Values)
            {
                calculator.TimeProvider = value;
            }
        }
    }

    /// <summary>
    /// Gets or sets the active document, which <c>!A1</c> references and SELECT, FORMULA and the rest work on. Setting it
    /// takes the selection and active cell its window holds, or A1.
    /// </summary>
    public ExcelDocument? ActiveDocument
    {
        get => _active;
        set
        {
            _active = value;
            if (value is not null)
            {
                ActiveChart = null;
            }

            if (value is { Windows: [var front, ..] })
            {
                HandZoomTo(front);
            }

            if (value is { Windows: [{ Selection.Count: > 0 } window, ..] })
            {
                SetSelection(CollectionsMarshal.AsSpan(window.Selection));
                ActiveCell = new ExcelCellAddress(window.ActiveRow, window.ActiveColumn);
            }
            else
            {
                ActiveCell = default;
                SetSelection(new ExcelRange(0, 0, 0, 0));
            }
        }
    }

    /// <summary>Gets the active cell of the active document.</summary>
    public ExcelCellAddress ActiveCell { get; internal set; }

    private readonly List<ExcelRange> _selection = [new ExcelRange(0, 0, 0, 0)];

    /// <summary>
    /// Gets the selected areas of the active document. The list is the runner's own and changes as commands select;
    /// copy it to keep a selection.
    /// </summary>
    public IReadOnlyList<ExcelRange> Selection => _selection;

    internal void SetSelection(ExcelRange range)
    {
        _selection.Clear();
        _selection.Add(range);
    }

    internal void SetSelection(ReadOnlySpan<ExcelRange> ranges)
    {
        CollectionsMarshal.SetCount(_selection, ranges.Length);
        ranges.CopyTo(CollectionsMarshal.AsSpan(_selection));
    }

    /// <summary>
    /// Gets the titles of Excel's windows, front to back, the active document's first, as Excel names documents
    /// (<c>Test:Budget</c> in Excel 1.00, with the volume): what WINDOWS gives, and DOCUMENTS in name order. Left empty,
    /// those functions are not carried out, and SET.NAME cannot name a reference on the active document.
    /// </summary>
    public List<string> Windows { get; } = [];

    /// <summary>
    /// Gets the documents the runner knows by their window titles: those NEW and OPEN brought up (Worksheet2, the name
    /// OPEN was given), and those whose titles SAVE.AS changed. A title in <see cref="Windows"/> missing here is looked up
    /// through <see cref="DocumentResolver"/>.
    /// </summary>
    public IReadOnlyDictionary<string, ExcelDocument> DocumentsByTitle => _byTitle;

    private readonly Dictionary<string, ExcelDocument> _byTitle = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Gets or sets what writes the files SAVE, SAVE.AS and CLOSE save: given the name and the file's bytes (a document
    /// as <see cref="ExcelDocument.ToArray"/> writes it, or SYLK for SAVE.AS's type 2), true when written. Without it
    /// those commands are not carried out.
    /// </summary>
    public Func<string, byte[], bool>? WriteFile { get; set; }

    /// <summary>
    /// Gets or sets what deletes the file FILE.DELETE names, true when deleted; false gives #VALUE!, as Excel gives when
    /// the file cannot be found. Without it FILE.DELETE is not carried out.
    /// </summary>
    public Func<string, bool>? DeleteFile { get; set; }

    /// <summary>
    /// Gets or sets how many worksheets NEW has made, which numbers the next (Worksheet2 after 1); Excel starts with
    /// Worksheet1.
    /// </summary>
    public int WorksheetsCreated { get; set; } = 1;

    /// <summary>Gets or sets how many macro sheets NEW has made, which numbers the next (Macro1 after 0).</summary>
    public int MacroSheetsCreated { get; set; }

    /// <summary>Gets or sets how many charts NEW has made, which numbers the next (Chart1 after 0).</summary>
    public int ChartsCreated { get; set; }

    /// <summary>
    /// Gets the charts NEW made, by their window titles (Chart1, or the name SAVE.AS gave). While one is in front it is
    /// <see cref="ActiveChart"/> and <see cref="ActiveDocument"/> is null.
    /// </summary>
    public IReadOnlyDictionary<string, Charts.ChartDocument> ChartsByTitle => _charts;

    private readonly Dictionary<string, Charts.ChartDocument> _charts = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Gets the chart in the front window, or null when a sheet is in front.</summary>
    public Charts.ChartDocument? ActiveChart { get; internal set; }

    // The menu bars as Excel 1.5's menu functions have changed them in this session.
    internal MenuBarSet MenuBars { get; } = new();

    // Brings a chart's window to the front, active.
    internal void ShowChart(string title, Charts.ChartDocument chart)
    {
        RememberFront();
        int open = Windows.FindIndex(window => ExcelText.Equal(window, title));
        if (open >= 0)
        {
            Windows.RemoveAt(open);
        }

        Windows.Insert(0, title);
        _charts[title] = chart;
        ActiveDocument = null;
        ActiveChart = chart;
        HandZoomTo(chart);
    }

    internal Charts.ChartDocument? ChartTitled(string title) => _charts.GetValueOrDefault(title);

    internal void Remember(string title, ExcelDocument document) => _byTitle[title] = document;

    // The type each document was last saved as with SAVE.AS, which SAVE goes on using.
    internal Dictionary<ExcelDocument, SaveFileType> SavedTypes { get; } = [];

    // Remembers that the front window shows the active document, before another window comes in front of it.
    internal void RememberFront()
    {
        ClipboardShown = false;
        if (Windows.Count > 0 && ActiveDocument is { } active)
        {
            _byTitle.TryAdd(Windows[0], active);
        }
    }

    internal void Forget(string title)
    {
        if (_byTitle.Remove(title, out var document) && _windowSets.Remove(document, out var set))
        {
            foreach (var window in set.Created)
            {
                _windowTitles.Remove(window);
            }
        }

        _charts.Remove(title);
    }

    internal void Rename(string from, string to)
    {
        if (_byTitle.TryGetValue(from, out var named) && _windowSets.TryGetValue(named, out var set))
        {
            set.Name = to;
            Retitle(named, set);
            return;
        }

        int index = Windows.FindIndex(title => ExcelText.Equal(title, from));
        if (index >= 0)
        {
            Windows[index] = to;
        }

        if (_charts.Remove(from, out var chart))
        {
            _charts[to] = chart;
            return;
        }

        if (_byTitle.Remove(from, out var document) || (document = ActiveDocument) is not null)
        {
            _byTitle[to] = document;
        }
    }

    // Entering a formula grows each other open worksheet it refers to, to take the cells in as that sheet's own formulas
    // would (spec §6.1), unions' areas included; a volatile formula's references do not count (`Other Sheet` samples).
    internal void GrowReferencedSheets(ExcelDocument document, ExcelFormula formula)
    {
        if (document.ExternalDocuments.Count == 0 || ExcelDocument.IsVolatile(formula.Expression))
        {
            return;
        }

        GrowSheets(document, formula);
    }

    private void GrowSheets(ExcelDocument document, ExcelFormula formula)
    {
        ExcelDocument.VisitExternalReferences(formula, (external, range) =>
        {
            string name = document.ExternalDocuments[external - 1].Name;
            if (name is not ("" or "\0") && DocumentTitled(name) is { Kind: ExcelDocumentKind.Worksheet } sheet && sheet != document)
            {
                sheet.GrowCellsInUse([range]);
            }
        });
    }

    // The document a window title shows: one the runner brought up, the active document for the front window, or what
    // the resolver finds.
    internal ExcelDocument? DocumentTitled(string title)
        => _byTitle.TryGetValue(title, out var document) ? document
            : Windows.Count > 0 && ExcelText.Equal(title, Windows[0]) && ActiveDocument is { } active ? active
            : Resolve(title);

    /// <summary>
    /// Gets or sets what answers ALERT(message, type): given the message and type, true for OK. Without it ALERT is not
    /// carried out.
    /// </summary>
    public Func<string, ExcelAlertType, bool>? Alert { get; set; }

    /// <summary>
    /// Gets or sets what answers INPUT(prompt, type, title): given the prompt, type and title, the text typed, or null
    /// for Cancel. Without it INPUT is not carried out.
    /// </summary>
    public Func<string, ExcelValueTypes, string, string?>? Input { get; set; }

    /// <summary>
    /// Gets or sets what prints a macro's PRINT: given the job, the pages Excel prints and their pictures, or with
    /// Excel 1.5's preview argument the pages it shows in Print Preview. Without it PRINT prints nothing and gives TRUE.
    /// </summary>
    public Action<ExcelPrintJob>? Print { get; set; }

    // Whether the paper is fed by hand: the last PRINT's feed, which the next one takes when it leaves its feed out.
    internal bool ManualFeed { get; set; }

    /// <summary>
    /// Gets or sets what answers Excel 1.5's DIALOG.BOX(table): given the dialog, whose items the host changes as someone
    /// at it would, the <see cref="ExcelDialogItem.Position"/> of the button that closes it, or null to close it as
    /// Cancel does. Without it DIALOG.BOX is not carried out.
    /// </summary>
    public Func<ExcelDialogBox, int?>? DialogBox { get; set; }

    /// <summary>
    /// Gets or sets what answers the alert Excel brings up when a command fails with error checking on, as it is when a
    /// macro starts and after <c>ERROR(TRUE)</c>: true for Continue, which leaves the cell #VALUE! (#REF! for an illegal
    /// reference) and carries on, false for Halt, which ends the run. Excel's Step, which runs the macro a cell at a time,
    /// is not offered. Without it such a failure is not carried out.
    /// </summary>
    public Func<ExcelMacroError, bool>? MacroError { get; set; }

    /// <summary>
    /// Gets what Excel knows of the Macintosh it runs on, for GET.WORKSPACE and GET.DOCUMENT: the screen, memory, a
    /// coprocessor and documents' folders. Each fact left null is not carried out.
    /// </summary>
    public ExcelMacintosh Mac { get; } = new();

    /// <summary>
    /// Gets or sets the printer PRINTER.SETUP chose, which Excel keeps in the workspace (spec Appendix B): set it from
    /// a workspace's <see cref="ExcelWorkspace.Printer"/> to run as Excel opened with it.
    /// </summary>
    public ExcelPrinterSetup Printer { get; set; } = ExcelPrinterSetup.Default;

    // What COPY (or CUT) took, for PASTE.
    internal (ExcelDocument Document, ExcelRange Range, bool Cut)? Clipboard { get; set; }

    // What UNDO takes back: the last undoable command's record, null when there is nothing to undo.
    internal UndoRecord? Undo { get; set; }

    // The windows of each document NEW.WINDOW gave a second window, newest first, and the document's name, which their
    // titles number from the oldest: Test:N:3, Test:N:2, Test:N:1, and Test:N again when one is left. A document's
    // window in front of its others is first in its ExcelDocument.Windows (`Window Commands`).
    private readonly Dictionary<ExcelDocument, WindowSet> _windowSets = [];
    private readonly Dictionary<ExcelWindow, string> _windowTitles = [];

    private sealed class WindowSet(string name)
    {
        public string Name { get; set; } = name;

        public List<ExcelWindow> Created { get; } = [];
    }

    // The name of the document a window title shows: the title less its window number.
    internal string DocumentNameOf(string title)
        => _byTitle.TryGetValue(title, out var document) && _windowSets.TryGetValue(document, out var set) ? set.Name : title;

    // The window a title shows: one of a document's numbered windows, or the document's first.
    internal ExcelWindow? WindowTitled(string title)
    {
        if (DocumentTitled(title) is not { } document)
        {
            return null;
        }

        if (_windowSets.TryGetValue(document, out var set))
        {
            foreach (var window in set.Created)
            {
                if (ExcelText.Equal(_windowTitles[window], title))
                {
                    return window;
                }
            }
        }

        return document.Windows.Count > 0 ? document.Windows[0] : null;
    }

    // The title of a document's window number (1 the oldest) as ACTIVATE names it: a number beyond its windows names
    // the newest; null for a document that is not open or a number below 1.
    internal string? WindowNumbered(string name, int number)
    {
        foreach (string title in Windows)
        {
            if (!ExcelText.Equal(DocumentNameOf(title), name))
            {
                continue;
            }

            if (number < 1)
            {
                return null;
            }

            if (DocumentTitled(title) is not { } document || !_windowSets.TryGetValue(document, out var set))
            {
                return title;
            }

            return _windowTitles[set.Created[set.Created.Count - Math.Min(number, set.Created.Count)]];
        }

        return null;
    }

    // Adds a window in front of the active document's others, titled as Excel numbers it, and gives its title.
    internal string AddWindow(ExcelDocument document, ExcelWindow window)
    {
        RememberFront();
        if (!_windowSets.TryGetValue(document, out var set))
        {
            set = new WindowSet(Windows[0]);
            set.Created.AddRange(document.Windows);
            foreach (var existing in set.Created)
            {
                _windowTitles[existing] = Windows[0];
            }

            _windowSets[document] = set;
        }

        set.Created.Insert(0, window);
        document.Windows.Insert(0, window);
        Windows.Insert(0, string.Empty);
        _windowTitles[window] = string.Empty;
        Retitle(document, set);
        return Windows[0];
    }

    // Takes a window away from a document with several, the rest numbered again; false for a document with one.
    internal bool RemoveWindow(ExcelDocument document, ExcelWindow window)
    {
        if (!_windowSets.TryGetValue(document, out var set) || set.Created.Count < 2)
        {
            return false;
        }

        string title = _windowTitles[window];
        Windows.Remove(title);
        _byTitle.Remove(title);
        _windowTitles.Remove(window);
        set.Created.Remove(window);
        document.Windows.Remove(window);
        Retitle(document, set);
        return true;
    }

    // Gives a document's windows their titles: the name alone for one window, else the name and its number.
    private void Retitle(ExcelDocument document, WindowSet set)
    {
        Span<int> places = stackalloc int[set.Created.Count];
        for (int i = 0; i < places.Length; i++)
        {
            string old = _windowTitles[set.Created[i]];
            places[i] = Windows.IndexOf(old);
            _byTitle.Remove(old);
        }

        for (int i = 0; i < places.Length; i++)
        {
            var window = set.Created[i];
            string title = places.Length == 1 ? set.Name : $"{set.Name}:{places.Length - i}";
            _windowTitles[window] = title;
            _byTitle[title] = document;
            if (places[i] >= 0)
            {
                Windows[places[i]] = title;
            }
        }
    }

    // FULL's state (17.0c in 1.00): whether it last zoomed a window, which window that was, and the windows it has left
    // zoomed on the screen, which may be more than one, as FULL on another window zooms that one too. A window is a
    // sheet's ExcelWindow or a chart's ChartDocument.
    internal bool Zoomed { get; set; }

    // The Gallery format last chosen, which the Gallery dialogs come up with: Excel keeps one for the session, starting
    // at the first.
    internal int LastGalleryFormat { get; set; } = 1;

    internal object? ZoomedWindow { get; set; }

    internal HashSet<object> ZoomedWindows { get; } = [];

    // Hands the zoom to a window coming to the front (17.32 in 1.00, which NEW, OPEN, CLOSE, ACTIVATE and the rest bring
    // a window forward with): while FULL has the flag set, that window is zoomed to the screen and becomes the one FULL
    // last zoomed, and the one before goes back to its own rectangle (`Zoom Probe`: a sheet or chart made after FULL(TRUE)
    // fills the screen, and FULL(FALSE) puts it back to its own size).
    private void HandZoomTo(object front)
    {
        if (!Zoomed || ReferenceEquals(ZoomedWindow, front))
        {
            return;
        }

        if (ZoomedWindow is { } before && ZoomedWindows.Remove(before) && before is ExcelWindow unzoomed && DocumentShowing(unzoomed) is { } document)
        {
            PaneSplits.Fit(unzoomed, WindowRect.Of(unzoomed));
            WindowPane.Refresh(unzoomed, document.State);
        }

        ZoomedWindow = front;
        ZoomedWindows.Add(front);
        if (front is ExcelWindow zoomed && DocumentShowing(zoomed) is { } shown && ScreenRect(zoomed) is { } screen)
        {
            PaneSplits.Fit(zoomed, screen);
            WindowPane.Refresh(zoomed, shown.State, screen);
        }
    }

    // The document a window shows, of those open.
    private ExcelDocument? DocumentShowing(ExcelWindow window)
    {
        if (_active is { } active && active.Windows.Contains(window))
        {
            return active;
        }

        foreach (var document in _byTitle.Values)
        {
            if (document.Windows.Contains(window))
            {
                return document;
            }
        }

        return null;
    }

    // Where a window shows on the screen: the screen FULL zoomed it to, or null for its own rectangle.
    internal WindowRect? ScreenRect(object window)
        => ZoomedWindows.Contains(window) && Mac is { ScreenWidth: int width, ScreenHeight: int height } ? WindowLayout.Zoomed(width, height, WorkspaceTop) : null;

    // Whether MESSAGE(TRUE) shows its line below the formula bar, taking it from the workspace (61.0c in 1.00).
    internal bool MessageShown { get; set; }

    // Where the workspace's windows start: a zoomed window's contents, and the standard window's pixel above.
    internal int WorkspaceTop => WindowLayout.WorkspaceTop(MessageShown);

    // Whether SHOW.CLIPBOARD put the Clipboard's window in front of the documents' (`Window Commands`).
    internal bool ClipboardShown { get; set; }

    // Whether DATA.FIND has the active document in find mode.
    internal bool FindMode { get; set; }

    // What FORMULA.FIND last looked for, which its arguments left out and FORMULA.FIND.NEXT and .PREV repeat.
    internal FormulaSearch LastSearch { get; set; } = new(string.Empty, Values: false, Part: false, ByColumns: false, Backward: false);

    // The documents the runner's commands have edited, which GET.DOCUMENT(4) reports as changed.
    internal HashSet<ExcelDocument> Changed { get; } = [];

    // The window name GET.WINDOW was last given, which a call with its name left empty reads again.
    internal string? LastWindowName { get; set; }

    // The documents NEW made, never saved, so in no folder.
    internal HashSet<ExcelDocument> Unsaved { get; } = [];

    /// <summary>Runs the macro a name on the macro sheet points at.</summary>
    /// <returns>False when the macro uses something the runner does not carry out; what it did before stays done.</returns>
    public bool Run(string macroName)
    {
        ArgumentNullException.ThrowIfNull(macroName);
        foreach (var name in MacroSheet.Names)
        {
            if (ExcelText.Equal(name.Name, macroName) && name.Definition.Length >= 4 && FormulaTokens.Normalize(name.Definition.Span[0]) is 0x24 or 0x2C)
            {
                var definition = name.Definition.Span;
                return Run(new ExcelCellAddress(RowWord.Row((ushort)(definition[1] << 8 | definition[2])), definition[3]));
            }
        }

        throw new ArgumentException($"The macro sheet has no macro named '{macroName}'.", nameof(macroName));
    }

    /// <summary>
    /// The cell of the macro sheet whose formula the last run stopped at, a command or function the runner does not carry
    /// out; null when it ran to the end. The cell keeps the value it had.
    /// </summary>
    public ExcelCellAddress? StoppedAt { get; internal set; }

    /// <summary>Runs the macro that starts at a cell of the macro sheet.</summary>
    public bool Run(ExcelCellAddress start)
    {
        StoppedAt = null;
        var session = new CommandSession(this);
        return _macros.TryRunFunctionMacro(start, [], caller: null, session, errorHandling: null, out _, out _);
    }

    /// <summary>
    /// Gets the value a cell of the macro sheet holds now: what its formula last gave, or what SET.VALUE put there, as
    /// Excel keeps them in its cells.
    /// </summary>
    public ExcelValue GetMacroValue(ExcelCellAddress cell) => _macros.GetCellValue(cell.Row, cell.Column);

    // The calculator for a document the runner works on; one per document, so their state is kept.
    internal ExcelCalculator CalculatorFor(ExcelDocument document)
    {
        if (document == MacroSheet)
        {
            return _macros;
        }

        if (!_calculators.TryGetValue(document, out var calculator))
        {
            calculator = new ExcelCalculator(document, Version, Language) { DocumentResolver = Resolve, TimeProvider = TimeProvider };
            _calculators[document] = calculator;
            MeetNames(document);
        }

        return calculator;
    }

    // Each document's undefined names that nothing has used, nor defined, since the runner met it. Excel drops a name
    // when its last use goes or DELETE.NAME leaves it unused, and keeps one that never had a use (`Name Removal`,
    // `Name Removal 2`: Orphan kept, Orphan2 used and cleared dropped). Only compiling a formula or definition gives such
    // a name a use, which the scan after each command sees.
    private readonly Dictionary<ExcelDocument, HashSet<ExcelDefinedName>> _unusedNames = [];

    private void MeetNames(ExcelDocument document)
    {
        if (document.FindUnusedUndefinedNames(Language) is { Count: > 0 } unused)
        {
            _unusedNames[document] = unused;
        }
    }

    // Takes off each document's list the names a command has since used or defined.
    internal void UpdateUnusedNames()
    {
        foreach (var (document, unused) in _unusedNames)
        {
            if (unused.Count > 0)
            {
                unused.IntersectWith(document.FindUnusedUndefinedNames(Language));
            }
        }
    }

    // The names to keep when the document is saved, though nothing uses them.
    internal IReadOnlySet<ExcelDefinedName>? UnusedNamesKept(ExcelDocument document)
        => _unusedNames.GetValueOrDefault(document);

    internal ExcelDocument? Resolve(string name) => DocumentResolver?.Invoke(name);

    // The journal of what a document's cells held before commands changed them, which the runner keeps from the first
    // command that changes the document, so that the next recalculation knows which cells changed.
    private CellJournal? JournalOf(ExcelDocument document) => document.Cells.Journal is { } journal && journal.Owner == this ? journal : null;

    // Starts noting what a document's cells hold before a command changes them, unless already noting.
    internal void Remember(ExcelDocument document)
    {
        if (JournalOf(document) is null)
        {
            document.Cells.Journal = new CellJournal(this);
            _names[document] = NameFingerprints(document);
        }
    }

    // Makes the document's next recalculation recalculate every formula, as after PRECISION.
    internal void RecalculateAll(ExcelDocument document)
    {
        if (JournalOf(document) is not null)
        {
            document.Cells.Journal = null;
        }

        _names.Remove(document);
    }

    // Whether a document's cells or names changed since it was last recalculated.
    internal bool HasChanges(ExcelDocument document)
    {
        if (JournalOf(document) is not { } journal)
        {
            return false;
        }

        return _entered.TryGetValue(document, out var entered) && entered.Count > 0
            || journal.HasChanges(document.Cells)
            || _names.TryGetValue(document, out var names) && !SameNames(document, names);
    }

    // Cells a command entered since the last recalculation: entering a cell changes it even when it holds what it held
    // (`Recalculation` U3).
    private readonly Dictionary<ExcelDocument, HashSet<int>> _entered = [];

    // The formulas an edit moved that keep their results when the document is next recalculated.
    private readonly Dictionary<ExcelDocument, HashSet<int>> _kept = [];

    internal void Kept(ExcelDocument document, ExcelRange range)
    {
        if (!_kept.TryGetValue(document, out var cells))
        {
            _kept[document] = cells = [];
        }

        for (int row = range.FirstRow; row <= range.LastRow; row++)
        {
            for (int column = range.FirstColumn; column <= range.LastColumn; column++)
            {
                cells.Add(CellKey.Of(row, column));
            }
        }
    }

    // Cells entered, which are recalculated even when they hold what they held.
    internal void Entered(ExcelDocument document, ExcelRange range)
    {
        for (int row = range.FirstRow; row <= range.LastRow; row++)
        {
            for (int column = range.FirstColumn; column <= range.LastColumn; column++)
            {
                Entered(document, new ExcelCellAddress(row, column));
            }
        }
    }

    internal void Entered(ExcelDocument document, ExcelCellAddress cell)
    {
        if (!_entered.TryGetValue(document, out var cells))
        {
            _entered[document] = cells = [];
        }

        cells.Add(CellKey.Of(cell));
    }

    // Works out the formulas a command entered on a macro sheet and nothing else, since Excel never recalculates a
    // macro sheet (`Macro Sheet Recalculation`: =2+3 entered in A1 is 5, and =A1*2+1 stays 0).
    internal void CalculateEntered(ExcelCalculator calculator)
    {
        var document = calculator.Document;
        if (_entered.TryGetValue(document, out var entered) && entered.Count > 0)
        {
            calculator.RecalculateOnly(entered);
            entered.Clear();
        }

        _kept.Remove(document);
    }

    // Recalculates what the changes since the document's cells were last noted touch, as Excel does; the whole
    // document when they were never noted or the document is marked as needing recalculation.
    internal void RecalculateChanges(ExcelCalculator calculator)
    {
        var document = calculator.Document;
        var journal = JournalOf(document);
        if (journal is null || document.State.RecalculationState != ExcelRecalculationState.Clean)
        {
            calculator.Recalculate();
        }
        else
        {
            var changed = _changed;
            changed.Clear();
            journal.AddChanged(document.Cells, changed);
            if (_entered.TryGetValue(document, out var entered))
            {
                foreach (int key in entered)
                {
                    changed.Add(CellKey.Address(key));
                }
            }

            // A name defined, changed or deleted changes the formulas that use it, directly or through another name,
            // and no others (`Recalculation` N1a, N2a).
            if (_names.TryGetValue(document, out var oldNames) && !SameNames(document, oldNames))
            {
                var users = new NameUsers { Changed = [], Cells = changed };
                for (int i = 0; i < document.Names.Count; i++)
                {
                    if (i >= oldNames.Length || NameFingerprint(document.Names[i]) != oldNames[i])
                    {
                        users.Changed.Add(i + 1);
                    }
                }

                if (users.Changed.Count > 0)
                {
                    document.VisitReferences(ref users);
                }
            }

            calculator.Recalculate(CollectionsMarshal.AsSpan(changed), _kept.GetValueOrDefault(document));
        }

        // The sets are kept for the next command, as a macro enters cell after cell.
        if (_entered.TryGetValue(document, out var done))
        {
            done.Clear();
        }

        _kept.Remove(document);
        if (journal is null)
        {
            document.Cells.Journal = new CellJournal(this);
        }
        else
        {
            journal.Clear();
        }

        if (!_names.TryGetValue(document, out var stored) || !SameNames(document, stored))
        {
            _names[document] = NameFingerprints(document);
        }
    }

    private readonly List<ExcelCellAddress> _changed = [];

    // Collects the formulas that use any of a set of names.
    private struct NameUsers : IReferenceVisitor
    {
        public HashSet<int> Changed;
        public List<ExcelCellAddress> Cells;

        public readonly void Visit(int formulaRow, int formulaColumn, int firstRow, int firstColumn, int lastRow, int lastColumn, bool area)
        {
        }

        public readonly void VisitName(int formulaRow, int formulaColumn, int index)
        {
            if (Changed.Contains(index))
            {
                Cells.Add(new ExcelCellAddress(formulaRow, formulaColumn));
            }
        }
    }

    private readonly Dictionary<ExcelDocument, ulong[]> _names = [];

    // A fingerprint of each name's definition, in the order of the name table, which its index follows.
    private static ulong[] NameFingerprints(ExcelDocument document)
    {
        var fingerprints = new ulong[document.Names.Count];
        for (int i = 0; i < fingerprints.Length; i++)
        {
            fingerprints[i] = NameFingerprint(document.Names[i]);
        }

        return fingerprints;
    }

    // Whether the names' fingerprints are still these.
    private static bool SameNames(ExcelDocument document, ReadOnlySpan<ulong> fingerprints)
    {
        if (document.Names.Count != fingerprints.Length)
        {
            return false;
        }

        for (int i = 0; i < fingerprints.Length; i++)
        {
            if (NameFingerprint(document.Names[i]) != fingerprints[i])
            {
                return false;
            }
        }

        return true;
    }

    private static ulong NameFingerprint(ExcelDefinedName name)
    {
        var hash = new Fnv1a();
        hash.Add(name.Definition.Span);
        return hash.Value;
    }

    // The documents the runner has open: the macro sheet, the active document and every one it has worked on.
    internal IEnumerable<ExcelDocument> OpenDocuments
    {
        get
        {
            var documents = new HashSet<ExcelDocument>(_calculators.Keys) { MacroSheet };
            if (ActiveDocument is { } active)
            {
                documents.Add(active);
            }

            return documents;
        }
    }
}
