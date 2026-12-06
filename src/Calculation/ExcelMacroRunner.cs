using System.Buffers.Binary;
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
    public ExcelMacroRunner(ExcelDocument macroSheet, ExcelVersion version = ExcelVersion.Excel100)
    {
        ArgumentNullException.ThrowIfNull(macroSheet);
        MacroSheet = macroSheet;
        Version = version;
        _macros = new ExcelCalculator(macroSheet, version) { DocumentResolver = Resolve };
        MeetNames(macroSheet);
    }

    /// <summary>Gets the macro sheet whose macros run.</summary>
    public ExcelDocument MacroSheet { get; }

    /// <summary>Gets the release whose rules the runner follows.</summary>
    public ExcelVersion Version { get; }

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

            if (value is { Windows: [{ Selection.Count: > 0 } window, ..] })
            {
                Selection = [.. window.Selection];
                ActiveCell = new ExcelCellAddress(window.ActiveRow, window.ActiveColumn);
            }
            else
            {
                ActiveCell = default;
                Selection = [new ExcelRange(0, 0, 0, 0)];
            }
        }
    }

    /// <summary>Gets the active cell of the active document.</summary>
    public ExcelCellAddress ActiveCell { get; internal set; }

    /// <summary>Gets the selected areas of the active document.</summary>
    public IReadOnlyList<ExcelRange> Selection { get; internal set; } = [new ExcelRange(0, 0, 0, 0)];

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
        if (ExcelDocument.IsVolatile(formula.Expression))
        {
            return;
        }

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
    // zoomed on the screen, which may be more than one, as FULL on another window zooms that one too.
    internal bool Zoomed { get; set; }

    internal ExcelWindow? ZoomedWindow { get; set; }

    internal HashSet<ExcelWindow> ZoomedWindows { get; } = [];

    // Where a window shows on the screen: the screen FULL zoomed it to, or null for its own rectangle.
    internal WindowRect? ScreenRect(ExcelWindow window)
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

    /// <summary>Runs the macro that starts at a cell of the macro sheet.</summary>
    public bool Run(ExcelCellAddress start)
    {
        var session = new CommandSession(this);
        return _macros.TryRunFunctionMacro(start, [], default, session, errorHandling: null, out _, out _);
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
            calculator = new ExcelCalculator(document, Version) { DocumentResolver = Resolve, TimeProvider = TimeProvider };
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
        if (document.FindUnusedUndefinedNames() is { Count: > 0 } unused)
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
                unused.IntersectWith(document.FindUnusedUndefinedNames());
            }
        }
    }

    // The names to keep when the document is saved, though nothing uses them.
    internal IReadOnlySet<ExcelDefinedName>? UnusedNamesKept(ExcelDocument document)
        => _unusedNames.GetValueOrDefault(document);

    internal ExcelDocument? Resolve(string name) => DocumentResolver?.Invoke(name);

    // What each document's cells held after the last recalculation, by cell: a fingerprint of a constant's value or a
    // formula's expression, so that the next recalculation knows which cells a command changed.
    private readonly Dictionary<ExcelDocument, Dictionary<int, ulong>> _contents = [];

    // Notes what a document's cells hold before a command changes them, unless already noted.
    internal void Remember(ExcelDocument document)
    {
        if (!_contents.ContainsKey(document))
        {
            _contents[document] = Fingerprints(document);
            _names[document] = NameFingerprints(document);
        }
    }

    // Makes the document's next recalculation recalculate every formula, as after PRECISION.
    internal void RecalculateAll(ExcelDocument document)
    {
        _contents.Remove(document);
        _names.Remove(document);
    }

    // Whether a document's cells or names changed since it was last recalculated.
    internal bool HasChanges(ExcelDocument document)
    {
        if (!_contents.TryGetValue(document, out var before))
        {
            return false;
        }

        if (_entered.TryGetValue(document, out var entered) && entered.Count > 0)
        {
            return true;
        }

        var now = Fingerprints(document);
        if (now.Count != before.Count)
        {
            return true;
        }

        foreach (var (key, fingerprint) in now)
        {
            if (!before.TryGetValue(key, out ulong old) || old != fingerprint)
            {
                return true;
            }
        }

        return _names.TryGetValue(document, out var names) && !names.AsSpan().SequenceEqual(NameFingerprints(document));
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
                cells.Add((row << 8) | column);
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

        cells.Add((cell.Row << 8) | cell.Column);
    }

    // Recalculates what the changes since the document's cells were last noted touch, as Excel does; the whole
    // document when they were never noted or the document is marked as needing recalculation.
    internal void RecalculateChanges(ExcelCalculator calculator)
    {
        var document = calculator.Document;
        var now = Fingerprints(document);
        if (!_contents.TryGetValue(document, out var before) || document.State.RecalculationState != ExcelRecalculationState.Clean)
        {
            calculator.Recalculate();
        }
        else
        {
            var changed = new List<ExcelCellAddress>();
            foreach (var (key, fingerprint) in now)
            {
                if (!before.TryGetValue(key, out ulong old) || old != fingerprint)
                {
                    changed.Add(new ExcelCellAddress(key >> 8, key & 0xFF));
                }
            }

            foreach (int key in before.Keys)
            {
                if (!now.ContainsKey(key))
                {
                    changed.Add(new ExcelCellAddress(key >> 8, key & 0xFF));
                }
            }

            if (_entered.TryGetValue(document, out var entered))
            {
                foreach (int key in entered)
                {
                    changed.Add(new ExcelCellAddress(key >> 8, key & 0xFF));
                }
            }

            // A name defined, changed or deleted changes the formulas that use it, directly or through another name,
            // and no others (`Recalculation` N1a, N2a).
            var names = NameFingerprints(document);
            if (_names.TryGetValue(document, out var oldNames))
            {
                var users = new NameUsers { Changed = [], Cells = changed };
                for (int i = 0; i < names.Length; i++)
                {
                    if (i >= oldNames.Length || names[i] != oldNames[i])
                    {
                        users.Changed.Add(i + 1);
                    }
                }

                if (users.Changed.Count > 0)
                {
                    document.VisitReferences(ref users);
                }
            }

            calculator.Recalculate(changed, _kept.GetValueOrDefault(document));
        }

        _entered.Remove(document);
        _kept.Remove(document);
        _contents[document] = Fingerprints(document);
        _names[document] = NameFingerprints(document);
    }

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
            fingerprints[i] = Fnv(FnvOffset, document.Names[i].Definition.Span);
        }

        return fingerprints;
    }

    private static Dictionary<int, ulong> Fingerprints(ExcelDocument document)
    {
        var fingerprints = new Dictionary<int, ulong>();
        foreach (var entry in document.Cells.NonEmptyCells)
        {
            var type = entry.Type;
            ulong hash = Fnv(FnvOffset, (byte)type);
            if (type is ExcelCellType.Formula or ExcelCellType.NumericFormula)
            {
                // The expression, not the result a recalculation changes; an array formula's or table's fix-ups too,
                // which hold its shared expression or inputs.
                if (document.Cells.TryGetRawData(entry.Row, entry.Column, out var record) && record.Length > 15 && 15 + record[14] <= record.Length)
                {
                    var expression = record.Slice(15, record[14]);
                    hash = Fnv(hash, expression);
                    if (FormulaTokens.IsSharedReference(expression) && entry.GetCell().Formula is { } shared)
                    {
                        hash = Fnv(hash, shared.Fixups);
                    }
                }
                else if (entry.GetCell().Formula is { } formula)
                {
                    hash = Fnv(Fnv(hash, formula.Expression), formula.Fixups);
                }
            }
            else if (type != ExcelCellType.Empty)
            {
                hash = Fnv(hash, (ulong)entry.Value.GetHashCode());
            }

            fingerprints[(entry.Row << 8) | entry.Column] = hash;
        }

        return fingerprints;
    }

    private const ulong FnvOffset = 14695981039346656037, FnvPrime = 1099511628211;

    private static ulong Fnv(ulong hash, ReadOnlySpan<byte> bytes)
    {
        foreach (byte b in bytes)
        {
            hash = (hash ^ b) * FnvPrime;
        }

        return hash;
    }

    private static ulong Fnv(ulong hash, ulong value)
    {
        for (int i = 0; i < 8; i++, value >>= 8)
        {
            hash = (hash ^ (value & 0xFF)) * FnvPrime;
        }

        return hash;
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

/// <summary>
/// A command macro's state: the runner, whose active document and selection the commands change.
/// </summary>
internal sealed partial class CommandSession(ExcelMacroRunner runner)
{
    public ExcelMacroRunner Runner { get; } = runner;

    public ExcelCalculator? Active => Runner.ActiveDocument is { } document ? Runner.CalculatorFor(document) : null;

    public static bool Handles(FunctionNumber number) => number is
            FunctionNumber.Formula or FunctionNumber.FormatNumber or FunctionNumber.Alignment or FunctionNumber.Style or
            FunctionNumber.Clear or FunctionNumber.EditDelete or FunctionNumber.Insert or FunctionNumber.Cut or
            FunctionNumber.Copy or FunctionNumber.Paste or FunctionNumber.FillRight or FunctionNumber.FillDown or
            FunctionNumber.Error or FunctionNumber.Select or FunctionNumber.DefineName or FunctionNumber.Echo or
            FunctionNumber.DeleteName or FunctionNumber.CalculateNow or FunctionNumber.Run or FunctionNumber.Message or
            FunctionNumber.ActiveCell or FunctionNumber.Selection or FunctionNumber.Beep or FunctionNumber.Documents or
            FunctionNumber.Windows or FunctionNumber.Links or FunctionNumber.Alert or FunctionNumber.Input or FunctionNumber.DialogBox or
            FunctionNumber.Move or FunctionNumber.Size or FunctionNumber.ColumnWidth or FunctionNumber.Border or
            FunctionNumber.CellProtection or FunctionNumber.Font or FunctionNumber.DeleteFormat or FunctionNumber.PasteSpecial or
            FunctionNumber.CancelCopy or FunctionNumber.FormulaFill or FunctionNumber.FormulaArray or FunctionNumber.DataSeries or
            FunctionNumber.CreateNames or FunctionNumber.SetDatabase or FunctionNumber.SetCriteria or FunctionNumber.Calculation or
            FunctionNumber.Precision or FunctionNumber.A1R1C1 or FunctionNumber.Display or FunctionNumber.ProtectDocument or
            FunctionNumber.Sort or FunctionNumber.DataFind or FunctionNumber.DataFindNext or FunctionNumber.DataFindPrev or
            FunctionNumber.Extract or FunctionNumber.DataDelete or FunctionNumber.FormulaFind or FunctionNumber.FormulaFindNext or
            FunctionNumber.FormulaFindPrev or FunctionNumber.Table or FunctionNumber.FormulaGoto or FunctionNumber.New or
            FunctionNumber.Open or FunctionNumber.OpenLinks or FunctionNumber.Save or FunctionNumber.SaveAs or FunctionNumber.Close or
            FunctionNumber.FileDelete or FunctionNumber.Activate or FunctionNumber.ActivateNext or FunctionNumber.ActivatePrev or
            FunctionNumber.ShowClipboard or FunctionNumber.Vline or FunctionNumber.Hline or FunctionNumber.Vpage or
            FunctionNumber.Hpage or FunctionNumber.Vscroll or FunctionNumber.Hscroll or FunctionNumber.ShowActiveCell or
            FunctionNumber.SelectLastCell or FunctionNumber.NewWindow or FunctionNumber.Full or FunctionNumber.Split or
            FunctionNumber.FreezePanes or FunctionNumber.SetPageBreak or FunctionNumber.RemovePageBreak or
            FunctionNumber.SetPrintArea or FunctionNumber.SetPrintTitles or FunctionNumber.PageSetup or FunctionNumber.PrinterSetup or
            FunctionNumber.Print or FunctionNumber.Files or
            FunctionNumber.Directory or FunctionNumber.UnlockedNext or FunctionNumber.UnlockedPrev or FunctionNumber.GalleryArea or
            FunctionNumber.GalleryBar or FunctionNumber.GalleryColumn or FunctionNumber.GalleryLine or FunctionNumber.GalleryPie or
            FunctionNumber.GalleryScatter or FunctionNumber.Combination or FunctionNumber.MainChartType or
            FunctionNumber.OverlayChartType or FunctionNumber.Preferred or FunctionNumber.Legend or FunctionNumber.SelectChart or
            FunctionNumber.CopyChart or FunctionNumber.AddBar or FunctionNumber.ShowBar or FunctionNumber.DeleteBar or
            FunctionNumber.GetBar or FunctionNumber.AddMenu or FunctionNumber.DeleteMenu or FunctionNumber.AddCommand or
            FunctionNumber.EnableCommand or FunctionNumber.CheckCommand or FunctionNumber.RenameCommand or FunctionNumber.DeleteCommand;

    /// <summary>
    /// Whether Excel runs a function as a command, whose failure a macro reports (docs/Calculation.md, "Error
    /// checking"): the function table's command classes, which are the macro-only functions giving only TRUE or FALSE
    /// (the commands, and ARGUMENT, ERROR, ECHO, RESULT, SET.NAME, SET.VALUE and STEP), with RUN, CHANGE.LINK, Excel
    /// 1.5's DIALOG.BOX and its menu functions that give a number.
    /// </summary>
    public static bool IsCommand(FunctionNumber number, ExcelVersion version)
        => number is FunctionNumber.Run or FunctionNumber.ChangeLink or FunctionNumber.DialogBox or FunctionNumber.AddBar
            or FunctionNumber.AddMenu or FunctionNumber.AddCommand or FunctionNumber.GetBar
        || ExcelFunctions.Get((int)number, version) is { IsMacroOnly: true, ReturnType: ExcelValueTypes.Logical };

    /// <summary>
    /// Carries out a command: Missing when the runner cannot, which makes the formula, and so the run, unsupported.
    /// </summary>
    public Operand Command(FormulaEvaluator e, FunctionNumber number, ReadOnlySpan<Operand> arguments)
    {
        var result = CarryOut(e, number, arguments);
        Runner.UpdateUnusedNames();
        return result;
    }

    private Operand CarryOut(FormulaEvaluator e, FunctionNumber number, ReadOnlySpan<Operand> arguments)
    {
        // A command given an error where the function table's argument type takes none gives #VALUE!, whatever the error,
        // and is not carried out (FORMULA of an error leaves the cell as it was), whether the error is given or read
        // through a reference the argument takes as a value (`Open Commands`: FORMULA of a cell holding #REF!;
        // `Error Arguments`). LINKS, FILES and DIRECTORY, which only read, give the error back as worksheet functions do.
        if (ExcelFunctions.Get((int)number, Runner.Version) is { } function)
        {
            for (int i = 0; i < arguments.Length; i++)
            {
                var type = function.GetArgumentType(i);
                if (type.HasFlag(ExcelValueTypes.Error))
                {
                    continue;
                }

                var error = arguments[i].IsError ? arguments[i]
                    : arguments[i].Kind == OperandKind.Reference && !type.HasFlag(ExcelValueTypes.Reference) && e.ToValue(arguments[i]) is { Kind: ExcelValueKind.Error } value ? Operand.Of(value)
                    : (Operand?)null;
                if (error is { } given)
                {
                    return number is FunctionNumber.Links or FunctionNumber.Files or FunctionNumber.Directory ? given : Operand.Of(ExcelError.Value);
                }

                // Each argument given is converted to a type the table gives it before the command sees it, so one that
                // converts to none gives #VALUE!, even one the command never looks at (`Command Arguments`:
                // STYLE("a"); `Printer Setup`: PRINTER.SETUP(1,"a","b")).
                if (arguments[i].IsGiven() && !Converts(e, arguments[i], type))
                {
                    return Operand.Of(ExcelError.Value);
                }
            }
        }

        var active = Active;
        if (active is not null)
        {
            Runner.Remember(active.Document);
        }

        switch (number)
        {
            case FunctionNumber.Echo or FunctionNumber.Beep:
                // ECHO and BEEP change nothing in the documents.
                return Operand.Of(true);
            case FunctionNumber.Message:
                return Message(e, arguments);
            case FunctionNumber.Windows or FunctionNumber.Documents:
                return WindowList(sorted: number == FunctionNumber.Documents);
            case FunctionNumber.Links:
                return Links(e, arguments, active);
            case FunctionNumber.UnlockedNext or FunctionNumber.UnlockedPrev:
                return UnlockedNextOrPrevious(active, forward: number == FunctionNumber.UnlockedNext);
            case FunctionNumber.GalleryArea or FunctionNumber.GalleryBar or FunctionNumber.GalleryColumn or FunctionNumber.GalleryLine
                or FunctionNumber.GalleryPie or FunctionNumber.GalleryScatter or FunctionNumber.Combination:
                return Gallery(e, number, arguments);
            case FunctionNumber.MainChartType:
                return MainChartKind(e, arguments);
            case FunctionNumber.OverlayChartType:
                return OverlayChartKind(e, arguments);
            case FunctionNumber.Preferred:
                return Preferred();
            case FunctionNumber.Legend:
                return Legend(e, arguments);
            case FunctionNumber.SelectChart or FunctionNumber.CopyChart:
                return ChartOnly(e, number, arguments);
            case FunctionNumber.AddBar or FunctionNumber.ShowBar or FunctionNumber.DeleteBar or FunctionNumber.GetBar
                or FunctionNumber.AddMenu or FunctionNumber.DeleteMenu or FunctionNumber.AddCommand or FunctionNumber.EnableCommand
                or FunctionNumber.CheckCommand or FunctionNumber.RenameCommand or FunctionNumber.DeleteCommand:
                return Menus(e, number, arguments);
            case FunctionNumber.Files:
                return Files(e, arguments);
            case FunctionNumber.Directory:
                return Directory(e, arguments);
            case FunctionNumber.Alert:
                return Alert(e, arguments);
            case FunctionNumber.Move or FunctionNumber.Size:
                return MoveOrSize(e, arguments, active, move: number == FunctionNumber.Move);
            case FunctionNumber.Input:
                return Input(e, arguments, active);
            case FunctionNumber.DialogBox:
                return DialogBox(e, arguments, active);
            case FunctionNumber.ActiveCell:
                return active is null ? Operand.Missing : Operand.Of(Area(Runner.ActiveCell, active));
            case FunctionNumber.Selection:
            {
                if (active is null)
                {
                    return Operand.Missing;
                }

                var areas = new CellArea[Runner.Selection.Count];
                for (int i = 0; i < areas.Length; i++)
                {
                    var range = Runner.Selection[i];
                    areas[i] = new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn) { Source = active };
                }

                return Operand.Of(areas);
            }

            case FunctionNumber.Select:
                return Select(e, arguments, active);
            case FunctionNumber.Formula:
                return Formula(e, arguments, active);
            case FunctionNumber.DefineName:
                return DefineName(e, arguments, active);
            case FunctionNumber.DeleteName:
                return DeleteName(e, arguments, active);
            case FunctionNumber.Clear:
                return Clear(e, arguments, active);
            case FunctionNumber.FillRight or FunctionNumber.FillDown:
                return active is null ? Operand.Missing : Done(active, CellEditing.Fill(active.Document, Runner.Selection[0], down: number == FunctionNumber.FillDown));
            case FunctionNumber.Cut or FunctionNumber.Copy:
                if (active is null)
                {
                    return Operand.Missing;
                }

                Runner.Clipboard = (active.Document, Runner.Selection[0], number == FunctionNumber.Cut);
                return Operand.Of(true);
            case FunctionNumber.Paste:
                return Paste(active);
            case FunctionNumber.EditDelete or FunctionNumber.Insert:
                return InsertOrDelete(e, arguments, active, insert: number == FunctionNumber.Insert);
            case FunctionNumber.FormatNumber:
                return FormatNumber(e, arguments, active);
            case FunctionNumber.Alignment:
            {
                // ALIGNMENT(1 general to 5 fill), taken as a word (07.11 in 1.00): one out of range gives #VALUE!.
                const int General = 1, Fill = 5;
                if (active is null || arguments.Length == 0)
                {
                    return Operand.Missing;
                }

                if (!TryWord(e, arguments[0], General, General, Fill, out int alignment))
                {
                    return Operand.Of(ExcelError.Value);
                }

                foreach (var cell in SelectedCells(active.Document))
                {
                    cell.Alignment = (ExcelAlignment)(alignment - General);
                }

                return Operand.Of(true);
            }

            case FunctionNumber.Style:
            {
                // STYLE(bold, italic).
                var (boldArgument, italicArgument) = arguments;
                if (active is null || arguments.Length == 0)
                {
                    return Operand.Missing;
                }

                bool? bold = Logical(e, boldArgument), italic = Logical(e, italicArgument);
                foreach (var cell in SelectedCells(active.Document))
                {
                    cell.Bold = bold ?? cell.Bold;
                    cell.Italic = italic ?? cell.Italic;
                }

                return Operand.Of(true);
            }

            case FunctionNumber.CalculateNow:
                Recalculate(active, now: true);
                return Operand.Of(true);
            case FunctionNumber.ColumnWidth:
                return ColumnWidth(e, arguments, active);
            case FunctionNumber.Border:
                return Border(e, arguments, active);
            case FunctionNumber.CellProtection:
                return CellProtection(e, arguments, active);
            case FunctionNumber.Font:
                return Font(e, arguments, active);
            case FunctionNumber.DeleteFormat:
                return DeleteFormat(e, arguments, active);
            case FunctionNumber.PasteSpecial:
                return PasteSpecial(e, arguments, active);
            case FunctionNumber.CancelCopy:
                Runner.Clipboard = null;
                return Operand.Of(true);
            case FunctionNumber.FormulaFill:
                return FormulaFill(e, arguments, active);
            case FunctionNumber.FormulaArray:
                return FormulaArray(e, arguments, active);
            case FunctionNumber.DataSeries:
                return DataSeries(e, arguments, active);
            case FunctionNumber.CreateNames:
                return CreateNames(e, arguments, active);
            case FunctionNumber.SetDatabase:
                return DefineSelection(active, DatabaseName);
            case FunctionNumber.SetCriteria:
                return DefineSelection(active, CriteriaName);
            case FunctionNumber.Calculation or FunctionNumber.Precision or FunctionNumber.A1R1C1:
                return Settings(e, number, arguments, active);
            case FunctionNumber.Display:
                return Display(e, arguments, active);
            case FunctionNumber.ProtectDocument:
                return ProtectDocument(e, arguments, active);
            case FunctionNumber.Sort:
                return Sort(e, arguments, active);
            case FunctionNumber.DataFind:
                return DataFind(e, arguments, active);
            case FunctionNumber.DataFindNext or FunctionNumber.DataFindPrev:
                return DataFindNext(e, active, forward: number == FunctionNumber.DataFindNext);
            case FunctionNumber.Extract:
                return Extract(e, arguments, active);
            case FunctionNumber.DataDelete:
                return DataDelete(e, active);
            case FunctionNumber.FormulaFind:
                return FormulaFind(e, arguments, active);
            case FunctionNumber.FormulaFindNext or FunctionNumber.FormulaFindPrev:
                return active is null ? Operand.Missing : Find(active, Runner.LastSearch with { Backward = number == FunctionNumber.FormulaFindPrev });
            case FunctionNumber.Table:
                return Table(e, arguments, active);
            case FunctionNumber.FormulaGoto:
                return FormulaGoto(e, arguments, active);
            case FunctionNumber.New:
                return New(e, arguments);
            case FunctionNumber.Open:
                return Open(e, arguments);
            case FunctionNumber.OpenLinks:
                return OpenLinks(e, arguments);
            case FunctionNumber.Save:
                return Save();
            case FunctionNumber.SaveAs:
                return SaveAs(e, arguments);
            case FunctionNumber.Close:
                return Close(e, arguments);
            case FunctionNumber.FileDelete:
                return FileDelete(e, arguments);
            case FunctionNumber.Activate:
                return Activate(e, arguments);
            case FunctionNumber.ActivateNext or FunctionNumber.ActivatePrev:
                return ActivateNext(next: number == FunctionNumber.ActivateNext);
            case FunctionNumber.ShowClipboard:
                return ShowClipboard();
            case FunctionNumber.Vline or FunctionNumber.Hline:
                return ScrollBy(e, arguments, vertical: number == FunctionNumber.Vline, pages: false);
            case FunctionNumber.Vpage or FunctionNumber.Hpage:
                return ScrollBy(e, arguments, vertical: number == FunctionNumber.Vpage, pages: true);
            case FunctionNumber.Vscroll or FunctionNumber.Hscroll:
                return ScrollTo(e, arguments, vertical: number == FunctionNumber.Vscroll);
            case FunctionNumber.ShowActiveCell:
                return ShowActiveCell();
            case FunctionNumber.SelectLastCell:
                return SelectLastCell();
            case FunctionNumber.NewWindow:
                return NewWindow();
            case FunctionNumber.Full:
                return Full(e, arguments);
            case FunctionNumber.Split:
                return Split(e, arguments);
            case FunctionNumber.FreezePanes:
                return FreezePanes(e, arguments);
            case FunctionNumber.SetPageBreak:
                return SetPageBreak(active);
            case FunctionNumber.RemovePageBreak:
                return RemovePageBreak(active);
            case FunctionNumber.SetPrintArea:
                return SetPrintArea(active);
            case FunctionNumber.SetPrintTitles:
                return SetPrintTitles(active);
            case FunctionNumber.PageSetup:
                return PageSetup(e, arguments, active);
            case FunctionNumber.PrinterSetup:
                return PrinterSetup(e, arguments);
            case FunctionNumber.Print:
                return Print(e, arguments, active);
            default:
                return Operand.Missing;
        }
    }

    // Whether an argument converts to one of the types the function table gives it: any value to text, a number,
    // logical value or text that reads as one to a number, and one that reads as TRUE or FALSE to a logical value. A
    // reference where the table takes one, and an argument that takes none of these types, is the command's to check.
    private static bool Converts(FormulaEvaluator e, in Operand argument, ExcelValueTypes type)
    {
        const ExcelValueTypes Values = ExcelValueTypes.Number | ExcelValueTypes.Text | ExcelValueTypes.Logical;
        if ((type & Values) == 0 || type.HasFlag(ExcelValueTypes.Text) || argument.Kind == OperandKind.Reference && type.HasFlag(ExcelValueTypes.Reference))
        {
            return true;
        }

        var value = e.ToValue(argument);
        return type.HasFlag(ExcelValueTypes.Number) && e.TryNumber(value, out _, out _)
            || type.HasFlag(ExcelValueTypes.Logical) && FormulaEvaluator.TryBoolean(value, out _, out _);
    }

    private static CellArea Area(ExcelCellAddress cell, ExcelCalculator source) => new(cell.Row, cell.Row, cell.Column, cell.Column) { Source = source };

    // SELECT(cells, active cell): the selection and active cell of the active document, which the cells must be on,
    // the active cell scrolled into view. The cells may be given as text, an R1C1 reference relative to the active cell
    // or a name, as FORMULA.GOTO takes it; a number or logical value is taken as its text. Text naming no cells gives
    // #REF! (1a.0c in 1.00; `Command Arguments`: SELECT(99) and SELECT("a")).
    private Operand Select(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (cells, activeCellArgument) = arguments;
        if (active is null || arguments.Length == 0)
        {
            return Operand.Missing;
        }

        var areas = new List<CellArea>();
        if (!TryReferenceAreas(cells, active, areas))
        {
            return Operand.Of(ExcelError.Reference);
        }

        // The active cell's text counts from the selection's first cell (`Reference Arguments`: "R[1]C[1]" with
        // "R1C1:R2C2" is B2).
        var activeAreas = new List<CellArea>();
        if (areas.Count > 0 && activeCellArgument.IsGiven()
            && !TryReferenceAreas(activeCellArgument, active, activeAreas, new ExcelCellAddress(areas[0].FirstRow, areas[0].FirstColumn)))
        {
            return Operand.Of(ExcelError.Reference);
        }

        // Cells on another document give #REF! (`Other Documents`: SELECT($A$1) of the macro sheet).
        if (areas.Exists(area => !IsOn(e, area, active)) || activeAreas.Exists(area => !IsOn(e, area, active)))
        {
            return Operand.Of(ExcelError.Reference);
        }

        if (areas.Count == 0)
        {
            return Operand.Missing;
        }

        var selection = new ExcelRange[areas.Count];
        for (int i = 0; i < selection.Length; i++)
        {
            var area = areas[i];
            selection[i] = new ExcelRange(area.FirstRow, area.FirstColumn, area.LastRow, area.LastColumn);
        }

        var first = areas[0];
        var cell = new ExcelCellAddress(first.FirstRow, first.FirstColumn);
        if (activeAreas.Count > 0)
        {
            cell = new ExcelCellAddress(activeAreas[0].FirstRow, activeAreas[0].FirstColumn);

            // An active cell outside the selection gives #VALUE! (`Macro Errors 2`: SELECT(!Z1,!A1)).
            if (!Array.Exists(selection, range => range.Contains(cell)))
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        Runner.Selection = selection;
        Runner.ActiveCell = cell;

        // Excel scrolls the active cell into view (`Window Commands`).
        Reveal(cell);
        return Operand.Of(true);
    }

    /// <summary>
    /// FORMULA(text): enters a formula (R1C1 text, #VALUE! when Excel cannot compile it) or a value in the active cell,
    /// text read as a typed entry is: a number, a date (shown m/d/yy), TRUE or FALSE, or else text.
    /// </summary>
    private Operand Formula(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (valueArgument, _) = arguments;

        if (active is null || arguments.Length == 0)
        {
            return Operand.Missing;
        }

        var document = active.Document;
        if (ChangesPartOfShared(document, [new ExcelRange(Runner.ActiveCell, Runner.ActiveCell)]))
        {
            return Operand.Of(ExcelError.Value);
        }

        var value = e.ToValue(valueArgument);
        if (value.Kind == ExcelValueKind.Text && value.Text!.StartsWith('='))
        {
            // Text Excel cannot compile gives #VALUE! and leaves the cell as it was (`Uncompilable Text`).
            if (R1C1Formula.TryParse(value.Text, Runner.ActiveCell, document, addExternalDocuments: true) is not { } formula)
            {
                return Operand.Of(ExcelError.Value);
            }

            document.Cells[Runner.ActiveCell].SetFormula(formula);
            Runner.GrowReferencedSheets(document, formula);
            Runner.Entered(document, Runner.ActiveCell);
            Recalculate(active);
            return Operand.Of(true);
        }

        // Empty text empties the cell, its formats kept, as typing nothing does (`Name Removal`: FORMULA("") on =Used*3).
        if (value.Kind == ExcelValueKind.Text && value.Text!.Length == 0)
        {
            document.Cells.Find(Runner.ActiveCell.Row, Runner.ActiveCell.Column)?.Clear();
        }
        else
        {
            Enter(document.Cells[Runner.ActiveCell], value, e.Version, e.LocalNow.Year);
        }

        Runner.Entered(document, Runner.ActiveCell);
        Recalculate(active);
        return Operand.Of(true);
    }

    // A value as FORMULA enters it: text read as typed, a date or time shown in the format of the form it was typed in.
    private static void Enter(ExcelCell cell, ExcelValue value, ExcelVersion version, int year)
    {
        int format = 0;
        cell.SetValue(value.Kind == ExcelValueKind.Text ? TypedValue(value.Text!, version, year, out format) : value);
        if (format != 0)
        {
            cell.NumberFormat = format;
        }
    }

    // Text typed into a cell or a dialog: TRUE or FALSE, an error value (`Sort`: FORMULA("#N/A")), a number, a date or
    // a time with the built-in format of the form it was typed in (`Typed Formats`), or else the text.
    private static ExcelValue TypedValue(string text, ExcelVersion version, int year, out int format)
    {
        format = 0;
        if (BooleanText.TryParse(text, out bool logical))
        {
            return logical;
        }

        if (ExcelErrorExtensions.TryParse(text, out var error))
        {
            return ExcelValue.FromError(error);
        }

        return ExcelNumberText.TryParse(text, version, year, out double number, out format) ? number : text;
    }

    // WINDOWS(): the windows' titles front to back; DOCUMENTS(): the documents' names, each once, in name order.
    private Operand WindowList(bool sorted)
    {
        var titles = Runner.Windows;
        if (titles.Count == 0)
        {
            return Operand.Missing;
        }

        string[] names;
        if (sorted)
        {
            var documents = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string title in titles)
            {
                documents.Add(Runner.DocumentNameOf(title));
            }

            names = [.. documents];
            Array.Sort(names, ExcelText.Compare);
        }
        else
        {
            names = [.. titles];
        }

        return Operand.Of(Row(names));
    }

    // LINKS(document): the documents a document links to, in its external-document table's order, its entries for
    // itself and the active sheet left out; the active document's with none given. #N/A for none, or a document that
    // is not open.
    private Operand Links(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (documentArgument, _) = arguments;

        ExcelDocument? document;
        if (arguments.Length == 0 || documentArgument.Kind == OperandKind.Missing)
        {
            document = active?.Document;
        }
        else if (e.TryText(e.ToValue(documentArgument), out string text, out _))
        {
            document = Runner.Windows.Count > 0 && ExcelText.Equal(text, Runner.Windows[0]) ? Runner.ActiveDocument : Runner.Resolve(text);
        }
        else
        {
            return Operand.Missing;
        }

        var names = new List<string>();
        foreach (var link in document?.ExternalDocuments ?? [])
        {
            if (link.Name is not ("" or "\0"))
            {
                names.Add(link.Name);
            }
        }

        return names.Count == 0 ? Operand.Of(ExcelError.NotAvailable) : Operand.Of(Row(names.ToArray()));
    }

    private static ExcelValue[,] Row(string[] names)
    {
        var row = new ExcelValue[1, names.Length];
        for (int i = 0; i < names.Length; i++)
        {
            row[0, i] = names[i];
        }

        return row;
    }

    // MOVE(x, y) and SIZE(width, height) on the front window, a sheet's or a chart's (docs/Calculation.md, "Window
    // commands"; `Move And Size`): its content rectangle, as the file saves it and GET.WINDOW reads it, goes to left =
    // x − 1 and top = y + 17, or takes width and height − 18 for the title bar, an argument left out keeping what the
    // window has. Excel 1.00 and 1.01 keep the window on the screen and within the workspace (17.10 and 17.08 in
    // 1.00), Excel 1.03 on only below the bars and within a size of its own (15.11 and 15.09 in 1.03, 0f.16 and 0f.0e
    // in 1.5). A sheet then shows the rows and columns its rectangle holds (`Window Commands`: SIZE(300,200) shows A1:C12), a chart a drawing the size of its
    // contents less the scroll bars. Another window named as the third argument is not carried out.
    private Operand MoveOrSize(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active, bool move)
    {
        var (xOrWidth, yOrHeight, windowArgument) = arguments;
        var chart = Runner.ActiveChart;
        var window = chart is null && active is { Document.Windows: [var front, ..] } ? front : null;
        if ((chart is null && window is null) || windowArgument.IsGiven())
        {
            return Operand.Missing;
        }

        // A zoomed window moves and sizes from where it shows, and is no longer zoomed.
        var rect = chart is not null
            ? new WindowRect(chart.WindowTop, chart.WindowLeft, (short)(chart.WindowTop + chart.WindowHeight), (short)(chart.WindowLeft + chart.WindowWidth))
            : Runner.ScreenRect(window!) ?? WindowRect.Of(window!);
        bool onScreen = e.Version < ExcelVersion.Excel103;
        int? screenWidth = Runner.Mac.ScreenWidth, screenHeight = Runner.Mac.ScreenHeight is { } workspace ? WindowLayout.ScreenBottom(workspace) : null;
        int left = rect.Left, top = rect.Top, width = rect.Width, height = rect.Height;
        if (move)
        {
            // x and y count from the frame's corner: 1 more than the content's left, 18 less than its top. Excel 1.00
            // takes x from −screen width to screen width and y from 0 to the screen's height, Excel 1.03 on any x
            // within a word and any y from 0.
            if (!TryWhole(e, xOrWidth, left + 1, onScreen ? -screenWidth : MinCoordinate15, onScreen ? screenWidth : MaxCoordinate15, out int x)
                || !TryWhole(e, yOrHeight, top - WindowGeometry.TitleBar + 1, 0, onScreen ? screenHeight : MaxCoordinate15, out int y))
            {
                return Operand.Of(ExcelError.Value);
            }

            left = x - 1;
            if (onScreen && screenWidth is { } right)
            {
                // Excel 1.00 and 1.01 keep the right edge on the screen or past its left, and the left edge on it.
                if (left + width < 0)
                {
                    left = -width;
                }

                left = Math.Min(left, right);
            }

            // The title bar stays below the formula bar and MESSAGE's line.
            top = Math.Max(y - 1, Runner.WorkspaceTop - WindowGeometry.TitleBar) + WindowGeometry.TitleBar;
        }
        else
        {
            if (!TryWhole(e, xOrWidth, width, 0, onScreen ? screenWidth : MaxSize15, out int newWidth)
                || !TryWhole(e, yOrHeight, height + WindowGeometry.TitleBar, 0, onScreen ? screenHeight : MaxSize15, out int newHeight))
            {
                return Operand.Of(ExcelError.Value);
            }

            var (minWidth, minHeight, maxWidth, maxHeight) = SizeLimits(chart is not null, active?.Document.State, onScreen);
            if (onScreen && screenWidth is { } most && Runner.Mac.ScreenHeight is { } workspaceHeight)
            {
                // Excel 1.00 and 1.01 keep a window within the screen's width and the workspace's height less a formula
                // bar's.
                maxWidth = most;
                maxHeight = WindowLayout.MaxWindowHeight(workspaceHeight, Runner.MessageShown);
            }

            width = Math.Min(Math.Max(newWidth, minWidth), maxWidth);
            height = Math.Min(Math.Max(newHeight - WindowGeometry.TitleBar, minHeight), maxHeight);
        }

        if (chart is not null)
        {
            (chart.WindowTop, chart.WindowLeft, chart.WindowHeight, chart.WindowWidth) = ((short)top, (short)left, (short)height, (short)width);
            if (!move)
            {
                (chart.ChartWidth, chart.ChartHeight) = (Charts.NewChart.DrawingSize(width), Charts.NewChart.DrawingSize(height));
            }

            return Operand.Of(true);
        }

        if (Runner.ZoomedWindows.Remove(window!) && Runner.ZoomedWindow == window)
        {
            Runner.Zoomed = false;
        }

        (window!.Top, window.Left, window.Bottom, window.Right) = ((short)top, (short)left, (short)(top + height), (short)(left + width));
        PaneSplits.Fit(window, WindowRect.Of(window));
        WindowPane.Refresh(window, active!.Document.State, Runner.ScreenRect(window));
        return Operand.Of(true);
    }

    // A number as most commands take one (15.0b in 1.00, 16.0b in 1.5): its floor, held within a word, so −0.5 is −1 and
    // 40000 is 32767.
    internal static int ToWord(double number) => number < short.MinValue ? short.MinValue : number >= short.MaxValue ? short.MaxValue : (int)Math.Floor(number);

    // A number taken as a word (ToWord) that must lie from min to max, or the default when left out; false for one out
    // of range or a value that is not a number.
    internal static bool TryWord(FormulaEvaluator e, in Operand argument, int missing, int min, int max, out int value)
    {
        value = missing;
        if (!argument.IsGiven())
        {
            return true;
        }

        if (!e.TryNumber(e.ToValue(argument), out double number, out _))
        {
            return false;
        }

        value = ToWord(number);
        return value >= min && value <= max;
    }

    // The range Excel 1.03 on takes MOVE's coordinates in, x − 1 and y − 1 within a word less one either end, and SIZE's
    // width and height up to.
    private const int MinCoordinate15 = -32765, MaxCoordinate15 = 32767, MaxSize15 = 32766;

    // A coordinate as MOVE and SIZE take it: the default when left out, else a number taken as a word, which must lie in
    // the range given (where known).
    private static bool TryWhole(FormulaEvaluator e, in Operand argument, int missing, int? min, int? max, out int value)
    {
        value = missing;
        if (!argument.IsGiven())
        {
            return true;
        }

        if (!e.TryNumber(e.ToValue(argument), out double number, out _))
        {
            return false;
        }

        int whole = ToWord(number);
        if (whole < (min ?? MinCoordinate15) || whole > (max ?? MaxCoordinate15))
        {
            return false;
        }

        value = whole;
        return true;
    }

    // The smallest and largest content a window can be sized to (17.06 in 1.00, 15.07 in 1.03, 0f.0b in 1.5): a chart
    // 40 by 40; a sheet the row headings of five-digit rows in bold digits and a scroll bar wide, and a row, a heading's
    // margin and a scroll bar high. From Excel 1.03 a sheet grows to 10000 by 10000 and a chart to 640 wide and 819
    // high; Excel 1.00 bounds both by the screen.
    private static (int MinWidth, int MinHeight, int MaxWidth, int MaxHeight) SizeLimits(bool chart, ExcelSheetState? state, bool onScreen)
    {
        const int ChartMinimum = 40, ChartMaxWidth15 = 640, ChartMaxHeight15 = 819, SheetMaximum15 = 10000;
        const int HeadingDigits = 5, HeadingRoom = 13, RowRoom = 8, Least = 10;
        if (chart)
        {
            return (ChartMinimum, ChartMinimum, onScreen ? int.MaxValue : ChartMaxWidth15, onScreen ? int.MaxValue : ChartMaxHeight15);
        }

        int minWidth = Math.Max(HeadingDigits * state!.BoldDigitWidth + HeadingRoom, Least) + WindowGeometry.ScrollBar;
        int minHeight = Math.Max(state.CachedRowHeight + RowRoom, Least) + WindowGeometry.ScrollBar;
        return (minWidth, minHeight, onScreen ? int.MaxValue : SheetMaximum15, onScreen ? int.MaxValue : SheetMaximum15);
    }

    // ALERT(message, type): TRUE for OK, FALSE for Cancel, which only type 1 offers.
    private Operand Alert(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (messageArgument, typeArgument) = arguments;
        if (Runner.Alert is null || arguments.Length < 2 || !e.TryText(e.ToValue(messageArgument), out string message, out _)
            || !e.TryNumber(e.ToValue(typeArgument), out double type, out _))
        {
            return Operand.Missing;
        }

        // A type other than 1 to 3 gives #VALUE! (`Macro Errors 2`: ALERT("x",9)).
        if ((int)type is < (int)ExcelAlertType.Confirmation or > (int)ExcelAlertType.Caution)
        {
            return Operand.Of(ExcelError.Value);
        }

        var kind = (ExcelAlertType)(int)type;
        bool ok = Runner.Alert(message, kind);
        return Operand.Of(kind != ExcelAlertType.Confirmation || ok);
    }

    // The types INPUT asks for (none, 0, for a formula).
    private const ExcelValueTypes InputTypes = ExcelValueTypes.Number | ExcelValueTypes.Text | ExcelValueTypes.Logical
        | ExcelValueTypes.Reference | ExcelValueTypes.Error | ExcelValueTypes.Array;

    // INPUT(prompt, type, title) (Excel 1.5, `Macro Open Items`): FALSE for Cancel; otherwise what was typed, asked for
    // again until the type can take it, as Excel asks after "Number is invalid".
    private Operand Input(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (promptArgument, typeArgument, titleArgument) = arguments;
        if (Runner.Input is null || active is null || arguments.Length < 2 || !e.TryText(e.ToValue(promptArgument), out string prompt, out _)
            || !e.TryNumber(e.ToValue(typeArgument), out double typeNumber, out _))
        {
            return Operand.Missing;
        }

        var type = (ExcelValueTypes)(int)typeNumber;
        string title = "Input";
        // Excel takes any type, 99 included, and asks (`Macro Errors 3`: INPUT("x",99) cancelled gives FALSE).
        if (typeNumber < 0
            || (titleArgument.IsGiven() && !e.TryText(e.ToValue(titleArgument), out title, out _)))
        {
            return Operand.Missing;
        }

        for (int asked = 0; asked < 100; asked++)
        {
            string? answer = Runner.Input(prompt, type, title);
            if (answer is null)
            {
                return Operand.Of(false);
            }

            if (ReadAnswer(e, answer, type, active) is { Kind: not OperandKind.Missing } result)
            {
                return result;
            }
        }

        return Operand.Missing;
    }

    // What INPUT makes of an answer, or Missing for one the type cannot take. Type 0 gives a formula as R1C1 text relative
    // to the active cell (=E1*2 typed in A1 is =RC[4]*2); a formula is otherwise worked out on the active document, its
    // value given the type. A reference (8) is read A1 style on the active document, an array (64) from its braces.
    // Where the type takes text (2) any other answer is the text as typed; otherwise it is read as a typed entry, an
    // error constant included, and given the type as ARGUMENT gives its value one.
    private Operand ReadAnswer(FormulaEvaluator e, string answer, ExcelValueTypes type, ExcelCalculator active)
    {
        if (answer.StartsWith('='))
        {
            ExcelFormula formula;
            try
            {
                formula = ExcelFormula.Parse(answer, active.Document, Runner.Version);
            }
            catch (ExcelFormulaSyntaxException)
            {
                return Operand.Missing;
            }

            if (type == ExcelValueTypes.None)
            {
                var text = new TextBuffer(stackalloc char[256]);
                try
                {
                    text.Append('=');
                    FormulaDecompiler.AppendR1C1(ref text, formula.Expression, formula.Fixups, active.Document, Runner.ActiveCell, plusSign: false);
                    return Operand.Of(text.ToString());
                }
                finally
                {
                    text.Dispose();
                }
            }

            if (!active.TryEvaluate(formula, Runner.ActiveCell, out var worked))
            {
                e.Unsupported();
                return Operand.Of(ExcelError.Value);
            }

            return Typed(e.ConvertToType(worked, type), worked);
        }

        var value = ExcelErrorExtensions.TryParse(answer.Trim(' '), out var error) ? ExcelValue.FromError(error) : TypedValue(answer, e.Version, e.LocalNow.Year, out _);
        if (type == ExcelValueTypes.None)
        {
            // Type 0 makes any other answer a formula of its typed value: `5` is `=5` and `abc` is `="abc"`, in Excel
            // 1.00 and 1.5 (`Formula Gaps`).
            return Operand.Of("=" + WorksheetFunctions.ConstantText(value, quoted: true));
        }

        if (type.HasFlag(ExcelValueTypes.Reference) && WorksheetFunctions.TryReadReference(e, answer, a1: true, out var area))
        {
            return Operand.Of(area.Source == e.Calculator ? area with { Source = active } : area);
        }

        if (type.HasFlag(ExcelValueTypes.Array) && TryArrayConstant(answer, e.Version, e.LocalNow.Year, out var array))
        {
            return Operand.Of(array);
        }

        if (type.HasFlag(ExcelValueTypes.Text))
        {
            return Operand.Of(answer);
        }

        return Typed(e.ConvertToType(value, type), value);

        // A conversion that fails is no answer: Excel asks again.
        static Operand Typed(ExcelValue converted, ExcelValue original)
            => converted.Kind == ExcelValueKind.Error && original.Kind != ExcelValueKind.Error ? Operand.Missing : Operand.Of(converted);
    }

    // An array typed in braces: rows parted by semicolons and elements by commas, each read as a typed entry, text in
    // quotes as it is.
    private static bool TryArrayConstant(string text, ExcelVersion version, int year, out ExcelValue[,] array)
    {
        array = new ExcelValue[0, 0];
        var span = text.AsSpan().Trim(' ');
        if (span.Length < 2 || span[0] != '{' || span[^1] != '}')
        {
            return false;
        }

        var rows = span[1..^1].ToString().Split(';');
        var cells = rows.Select(row => row.Split(',')).ToArray();
        int columns = cells[0].Length;
        if (cells.Any(row => row.Length != columns))
        {
            return false;
        }

        array = new ExcelValue[cells.Length, columns];
        for (int r = 0; r < cells.Length; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                string element = cells[r][c].Trim(' ');
                array[r, c] = element.Length >= 2 && element[0] == '"' && element[^1] == '"' ? element[1..^1].Replace("\"\"", "\"")
                    : ExcelErrorExtensions.TryParse(element, out var error) ? ExcelValue.FromError(error)
                    : TypedValue(element, version, year, out _);
            }
        }

        return true;
    }

    /// <summary>
    /// DEFINE.NAME(name, refers to): defines a name on the active document as a reference (written absolute), R1C1
    /// formula text, or a value.
    /// </summary>
    private Operand DefineName(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (nameArgument, refersTo) = arguments;

        // A protected document gives #VALUE! (14.11 in 1.00; `Command Arguments`).
        if (active?.Document.State.IsProtected == true)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (active is null || arguments.Length < 2 || !e.TryText(e.ToValue(nameArgument), out string nameText, out _))
        {
            return Operand.Missing;
        }

        // Text that is not a name gives #VALUE! (`Reference Arguments`: DEFINE.NAME(99,1), DEFINE.NAME("",1)).
        if (!IsLabelName(nameText))
        {
            return Operand.Of(ExcelError.Value);
        }

        var document = active.Document;
        string? definition = null;
        var value = default(ExcelValue);
        if (refersTo.Kind == OperandKind.Reference)
        {
            // Cells on another document give #REF!; a union defines the name as it (`Other Documents`).
            var parts = new string[refersTo.AreaCount];
            for (int i = 0; i < parts.Length; i++)
            {
                var area = refersTo.GetArea(i);
                if (!IsOn(e, area, active))
                {
                    return Operand.Of(ExcelError.Reference);
                }

                parts[i] = Absolute(area);
            }

            definition = "=" + string.Join(',', parts);
        }
        else
        {
            value = e.ToValue(refersTo);
            if (value.Kind == ExcelValueKind.Text && value.Text!.StartsWith('='))
            {
                // Text Excel cannot compile, such as A1 references, gives #VALUE! (`Recalculation` R08: "=$D$2").
                if (R1C1Formula.TryParse(value.Text, Runner.ActiveCell, document, addExternalDocuments: true) is null || !R1C1Formula.TryToA1(value.Text, Runner.ActiveCell, out definition, out _))
                {
                    return Operand.Of(ExcelError.Value);
                }
            }
        }

        var name = FindName(document, nameText);
        if (name is null)
        {
            name = new ExcelDefinedName(nameText);
            document.Names.Add(name);
        }

        if (definition is null)
        {
            if (!DefineAsValue(name, value, document))
            {
                return Operand.Of(false);
            }
        }
        else
        {
            try
            {
                name.SetDefinition(definition, default, document);
            }
            catch (ExcelFormulaSyntaxException)
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        PrintNames.Update(document, Runner.Printer.Type);
        Recalculate(active);
        return Operand.Of(true);
    }

    // DELETE.NAME(name): the name is left with no definition, so formulas that use it are #NAME?.
    private Operand DeleteName(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (nameArgument, _) = arguments;

        // A protected document gives #VALUE! (14.11 in 1.00; `Command Arguments`).
        if (active?.Document.State.IsProtected == true)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (active is null || arguments.Length == 0 || !e.TryText(e.ToValue(nameArgument), out string nameText, out _))
        {
            return Operand.Missing;
        }

        // Text that is not a name gives #VALUE!, and a name the document lacks TRUE (`Reference Arguments`:
        // DELETE.NAME(99), DELETE.NAME("nothere")).
        if (!IsLabelName(nameText))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (FindName(active.Document, nameText) is not { } name)
        {
            return Operand.Of(true);
        }

        name.Definition = ReadOnlyMemory<byte>.Empty;
        PrintNames.Update(active.Document, Runner.Printer.Type);
        Recalculate(active);
        return Operand.Of(true);
    }

    // CLEAR(type): everything, the formats (the values stay), or the formulas and values (the formats stay).
    private Operand Clear(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (typeArgument, _) = arguments;

        if (active is null || arguments.Length == 0)
        {
            return Operand.Missing;
        }

        // The type is taken as a word (24.02 in 1.00): CLEAR(2.5) clears formats, CLEAR(0.5) gives #VALUE!.
        if (!TryWord(e, typeArgument, (int)ClearType.All, (int)ClearType.All, (int)ClearType.Formulas, out int typeNumber))
        {
            return Operand.Of(ExcelError.Value);
        }

        var type = (ClearType)typeNumber;
        if (type != ClearType.Formats && ChangesPartOfShared(active.Document, Runner.Selection))
        {
            return Operand.Of(ExcelError.Value);
        }

        foreach (var range in Runner.Selection)
        {
            for (int row = range.FirstRow; row <= range.LastRow; row++)
            {
                for (int column = range.FirstColumn; column <= range.LastColumn; column++)
                {
                    if (active.Document.Cells.Find(row, column) is not { } cell)
                    {
                        continue;
                    }

                    if (type != ClearType.Formats)
                    {
                        cell.Clear();
                    }

                    if (type != ClearType.Formulas)
                    {
                        cell.ClearFormats();
                    }
                }
            }
        }

        Recalculate(active);
        return Operand.Of(true);
    }

    // A command that edited cells: TRUE, recalculated, unless Excel refused the edit with #VALUE! or the editor does
    // not carry it out.
    private Operand Done(ExcelCalculator active, EditOutcome outcome)
    {
        switch (outcome)
        {
            case EditOutcome.Illegal:
                return Operand.Of(ExcelError.Value);
            case EditOutcome.Unsupported:
                return Operand.Missing;
            case EditOutcome.Done:
                Recalculate(active);
                break;
        }

        return Operand.Of(true);
    }

    // Whether an entry in the ranges would change part of an array formula or table, which Excel refuses with #VALUE!
    // (`Array Editing` A10, A11, T07, T11, P22); the commands not tried there (DATA.SERIES, EXTRACT, TABLE) are not
    // carried out.
    private static bool ChangesPartOfShared(ExcelDocument document, IEnumerable<ExcelRange> ranges)
    {
        foreach (var range in ranges)
        {
            if (SharedFormulas.Crosses(document, range, SharedFormulas.Check.Change))
            {
                return true;
            }
        }

        return false;
    }

    // PASTE: what COPY or CUT took, at the selection (see CellEditing.Paste).
    private Operand Paste(ExcelCalculator? active)
    {
        if (active is null)
        {
            return Operand.Missing;
        }

        // Nothing copied gives #VALUE! (`Macro Errors 1`: PASTE after CANCEL.COPY).
        if (Runner.Clipboard is not var (source, range, cut))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (source != active.Document)
        {
            return Operand.Missing;
        }

        var done = CellEditing.Paste(source, range, Runner.Selection[0], cut);
        if (cut)
        {
            // Moving cells moves the names' references, the print names' among them (4e.04 in 1.00).
            Runner.Clipboard = null;
            PrintNames.Update(active.Document, Runner.Printer.Type);
        }

        return Done(active, done);
    }

    // Whole columns inserted or deleted take their widths with them; the columns inserted, and those the deleted ones
    // leave at the right, are the standard width (4d.03 and 4d.06 in 1.00, 54.03 and 54.06 in 1.5; `Split Panes` FZ01).
    private static void ShiftColumnWidths(ExcelSheetState state, int at, int count)
    {
        Span<ushort> widths = stackalloc ushort[ExcelCellGrid.MaxColumns];
        for (int column = 0; column < widths.Length; column++)
        {
            widths[column] = state.GetColumnWidth(column);
        }

        for (int column = at; column < widths.Length; column++)
        {
            int from = column - count;
            if (from >= at && from < widths.Length)
            {
                state.SetColumnWidth(column, widths[from]);
            }
            else
            {
                state.SetColumnWidthInCharacters(column, column, StandardColumnWidth);
            }
        }
    }

    // INSERT(shift) and EDIT.DELETE(shift): whole rows or columns, or cells shifted right or down (1 or 2) and left or
    // up.
    private Operand InsertOrDelete(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active, bool insert)
    {
        var (shiftArgument, _) = arguments;

        if (active is null)
        {
            return Operand.Missing;
        }

        var range = Runner.Selection[0];
        bool wholeRows = range.FirstColumn == 0 && range.LastColumn == ExcelCellGrid.MaxColumns - 1;
        bool wholeColumns = range.FirstRow == 0 && range.LastRow == ExcelCellGrid.MaxRows - 1;
        bool rows;
        int bandFirst, bandLast;
        if (wholeRows || wholeColumns)
        {
            // The whole sheet is whole columns (4d.07 in 1.00; `Print Commands` PB27).
            rows = !wholeColumns;
            (bandFirst, bandLast) = rows ? (0, ExcelCellGrid.MaxColumns - 1) : (0, ExcelCellGrid.MaxRows - 1);
        }
        else if (shiftArgument.IsGiven())
        {
            // The direction is taken as a word (4d.07 in 1.00): one out of range gives #VALUE!.
            if (!TryWord(e, shiftArgument, (int)ShiftDirection.Sideways, (int)ShiftDirection.Sideways, (int)ShiftDirection.Vertically, out int shift))
            {
                return Operand.Of(ExcelError.Value);
            }

            rows = (ShiftDirection)shift == ShiftDirection.Vertically;
            (bandFirst, bandLast) = rows ? (range.FirstColumn, range.LastColumn) : (range.FirstRow, range.LastRow);
        }
        else
        {
            return Operand.Missing;
        }

        int at = rows ? range.FirstRow : range.FirstColumn;
        int count = rows ? range.LastRow - range.FirstRow + 1 : range.LastColumn - range.FirstColumn + 1;
        var outcome = CellEditing.Shift(active.Document, rows, at, insert ? count : -count, bandFirst, bandLast);
        if (outcome != EditOutcome.Done)
        {
            return Done(active, outcome);
        }

        if (wholeRows || wholeColumns)
        {
            if (!rows)
            {
                ShiftColumnWidths(active.Document.State, at, insert ? count : -count);
            }

            ShiftPageBreaks(active.Document, rows, at, insert ? count : -count);
        }

        PrintNames.Update(active.Document, Runner.Printer.Type);

        // Inserting or deleting recalculates every formula, even when it moves nothing (`Recalculation` SI1–SM1).
        Runner.RecalculateAll(active.Document);
        Refreeze(active.Document);
        return Done(active, outcome);
    }

    // FORMAT.NUMBER(format text): the selection's cells take the format, found or added. Text the release does not take
    // as a format gives #VALUE! (`Command Arguments`: FORMAT.NUMBER(99) in 1.00; Excel 1.5 takes 99 as a format).
    private Operand FormatNumber(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        if (active is null || arguments.Length == 0 || !e.TryText(e.ToValue(arguments[0]), out string text, out _))
        {
            return Operand.Missing;
        }

        if (!TryParseFormat(text, out _))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (FormatIndex(active.Document, text) is not { } index)
        {
            return Operand.Missing;
        }

        foreach (var cell in SelectedCells(active.Document))
        {
            cell.NumberFormat = index;
        }

        return Operand.Of(true);
    }

    // Format text as the running release's Format Number compiles it, or false when it refuses the text.
    private bool TryParseFormat(string text, out ExcelNumberFormat format)
    {
        try
        {
            format = ExcelNumberFormat.Parse(text, Runner.Version);
            return true;
        }
        catch (FormatException)
        {
            format = default!;
            return false;
        }
    }

    // The index of a number format: a built-in one, one the document has, or a new one added to it; null when the
    // document can hold no more, or not one only Excel 1.5 reads.
    private int? FormatIndex(ExcelDocument document, string text)
    {
        var format = ExcelNumberFormat.Parse(text, Runner.Version, document.Version >= ExcelFormatVersion.Version18);
        var builtIn = ExcelNumberFormat.BuiltIn;
        for (int i = 0; i < builtIn.Count; i++)
        {
            if (builtIn[i].Equals(format))
            {
                return i;
            }
        }

        for (int i = 0; i < document.NumberFormats.Count; i++)
        {
            if (document.NumberFormats[i].Equals(format))
            {
                return builtIn.Count + i;
            }
        }

        // Excel 1.5 keeps any format it reads, and a document holding one only 1.5 reads saves as version 18 (spec §2.1).
        if (Runner.Version >= ExcelVersion.Excel150 && document.Version < ExcelFormatVersion.Version18
            && ExcelNumberFormat.Parse(text, Runner.Version).RequiresVersion18)
        {
            document.Version = ExcelFormatVersion.Version18;
        }

        try
        {
            return document.AddNumberFormat(text, Runner.Version);
        }
        catch (InvalidOperationException)
        {
            return null;
        }
    }

    // A logical argument, or null when it is left out or not one.
    private static bool? Logical(FormulaEvaluator e, in Operand argument)
        => argument.IsGiven() && FormulaEvaluator.TryBoolean(e.ToValue(argument), out bool value, out _) ? value : null;

    // The cells a format command (FORMAT.NUMBER, ALIGNMENT, STYLE, BORDER, CELL.PROTECTION) reaches.
    private IEnumerable<ExcelCell> SelectedCells(ExcelDocument document)
    {
        foreach (var range in FormatRanges(document))
        {
            for (int row = range.FirstRow; row <= range.LastRow; row++)
            {
                for (int column = range.FirstColumn; column <= range.LastColumn; column++)
                {
                    yield return document.Cells[row, column];
                }
            }
        }
    }

    // The selection's ranges as the format commands reach them (03.12 and 24.08 in 1.00): the cells in use (spec §6.1)
    // first grown to take each in, a range of whole columns adding no rows and one of whole rows no columns, then each
    // kept to the cells in use and the blank margin after them, which a whole row or column formats too
    // (`Unlocked Cells`: unlocking a blank C4 takes column C in).
    internal List<ExcelRange> FormatRanges(ExcelDocument document)
    {
        var (rows, columns) = document.GrowCellsInUse([.. Runner.Selection]);
        var ranges = new List<ExcelRange>(Runner.Selection.Count);
        foreach (var range in Runner.Selection)
        {
            ranges.Add(new ExcelRange(range.FirstRow, range.FirstColumn, Math.Min(range.LastRow, rows), Math.Min(range.LastColumn, columns)));
        }

        return ranges;
    }

    private static ExcelDefinedName? FindName(ExcelDocument document, string text)
    {
        foreach (var name in document.Names)
        {
            if (ExcelText.Equal(name.Name, text))
            {
                return name;
            }
        }

        return null;
    }

    // Defines a name as a value: a number token holding it to its last digit (a whole number to 65535 as an integer,
    // unless worked out as a fraction), or text, TRUE, FALSE or an error as their constants. False for text too long
    // for a definition.
    internal static bool DefineAsValue(ExcelDefinedName name, ExcelValue value, ExcelDocument document, bool fraction = false)
    {
        if (value.Kind is ExcelValueKind.Number or ExcelValueKind.Empty)
        {
            double number = value.IsEmpty ? 0 : value.Number;
            byte[] tokens;
            if (!fraction && number is >= 0 and <= ushort.MaxValue && number == Math.Floor(number) && !double.IsNegative(number))
            {
                tokens = [0x1E, 0, 0];
                BinaryPrimitives.WriteUInt16BigEndian(tokens.AsSpan(1), (ushort)number);
            }
            else
            {
                tokens = new byte[9];
                tokens[0] = 0x1F;
                BinaryPrimitives.WriteDoubleBigEndian(tokens.AsSpan(1), number);
            }

            name.Definition = tokens;
            return true;
        }

        try
        {
            name.SetDefinition("=" + (value.Kind == ExcelValueKind.Text ? "\"" + value.Text!.Replace("\"", "\"\"") + "\"" : value.ToString()), default, document);
            return true;
        }
        catch (ExcelFormulaSyntaxException)
        {
            return false;
        }
    }

    internal static string Absolute(CellArea area)
    {
        static string Cell(int row, int column)
        {
            string a1 = new ExcelCellAddress(row, column).ToString();
            int digits = a1.IndexOfAny("0123456789".ToCharArray());
            return "$" + a1[..digits] + "$" + a1[digits..];
        }

        return area.IsCell ? Cell(area.FirstRow, area.FirstColumn) : Cell(area.FirstRow, area.FirstColumn) + ":" + Cell(area.LastRow, area.LastColumn);
    }

    // Excel's calculation of what a change touches, unless calculation is manual; CALCULATE.NOW's whatever the mode.
    private void Recalculate(ExcelCalculator? active, bool now = false)
    {
        if (active is not null)
        {
            Runner.Changed.Add(active.Document);
            if (now || active.Document.State.CalculationMode != ExcelCalculationMode.Manual)
            {
                Runner.RecalculateChanges(active);
            }
        }
    }
}
