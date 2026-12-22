using System.Buffers.Binary;
using System.Runtime.CompilerServices;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// Calculates a worksheet's formulas as Excel 1.x does (docs/Calculation.md): the operators give exactly the IEEE
/// double result, a result outside the normal double range is #NUM! or 0, and each function follows Excel's own rules.
/// </summary>
/// <remarks>
/// A formula the calculator cannot work out (one that refers to a document <see cref="DocumentResolver"/> does not
/// give, or that calls a function macro) keeps the result Excel saved, and <see cref="TryEvaluate(ExcelCellAddress, out ExcelValue)"/> says so.
/// </remarks>
public sealed class ExcelCalculator
{
    private readonly ExcelDocument _document;
    private readonly Dictionary<int, ExcelValue> _results = [];
    private readonly HashSet<int> _inProgress = [];

    // The formulas of a recalculation in a circular reference or depending on one, whether an array formula is among
    // them, and whether the formula being worked out has met one.
    private readonly HashSet<int> _unresolved = [];
    private bool _arrayUnresolved, _circular;

    // Whether reading one of those cells gives an error of its own in place of what the cell holds, to find which
    // elements of an array formula depend on one.
    private bool _probing;
    private readonly List<FormulaEvaluator> _evaluators = [];
    private int _depth;
    private bool _recalculating;

    // Whether the calculator is working out formulas, not running a macro's next step.
    internal bool IsRecalculating => _recalculating;

    // While recalculating what a change touches, the formulas being recalculated; the rest keep their results.
    private HashSet<int>? _only;

    // The volatile formulas entered since the document was read, which Excel keeps waiting to be recalculated; and the
    // formulas read waiting that have been recalculated once and so taken off the list (spec §12.3).
    private readonly HashSet<int> _entered = [], _takenOff = [];

    /// <summary>Creates a calculator for a document.</summary>
    /// <param name="document">The worksheet whose formulas to calculate.</param>
    /// <param name="version">The release whose rules to follow.</param>
    /// <param name="language">The language formulas and values are read and written in; null for the release's own
    /// (<see cref="ExcelLanguage.For"/>).</param>
    public ExcelCalculator(ExcelDocument document, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(document);
        _document = document;
        Version = version;
        Language = language ?? ExcelLanguage.For(version);
    }

    /// <summary>Gets the release whose rules the calculator follows.</summary>
    public ExcelVersion Version { get; }

    /// <summary>
    /// Gets the language text functions read and write logical and error values in, and macros read and write formulas
    /// in.
    /// </summary>
    public ExcelLanguage Language { get; }

    /// <summary>Gets the document the calculator works on.</summary>
    public ExcelDocument Document => _document;

    /// <summary>
    /// Works out the formula in a cell from the values the cells it refers to hold now, without changing anything.
    /// With precision as displayed the result is rounded to the cell's format, as Excel stores it.
    /// </summary>
    /// <param name="cell">The cell holding the formula.</param>
    /// <param name="value">The formula's result.</param>
    /// <returns>Whether the calculator could work it out; false for a cell with no formula, or a formula it does not
    /// handle, which keeps its saved result.</returns>
    public bool TryEvaluate(ExcelCellAddress cell, out ExcelValue value)
    {
        value = default;
        if (_document.Cells.Find(cell) is not { Formula: { } formula } holder || !TryEvaluate(formula, cell, out value))
        {
            return false;
        }

        value = Stored(holder, value);
        return true;
    }

    /// <summary>
    /// Works out a formula as if it were in a cell, from the values the cells it refers to hold now.
    /// </summary>
    /// <returns>Whether the calculator could work it out.</returns>
    public bool TryEvaluate(ExcelFormula formula, ExcelCellAddress cell, out ExcelValue value)
    {
        ArgumentNullException.ThrowIfNull(formula);
        return TryEvaluate(formula, cell, RecordContext.None, out value);
    }

    // A formula worked out with its relative rows taken in a record's row (a database function's computed criterion).
    internal bool TryEvaluate(ExcelFormula formula, ExcelCellAddress cell, RecordContext record, out ExcelValue value)
    {
        if (formula.IsTable)
        {
            return TryEvaluateTable(formula, cell, out value);
        }

        // One evaluator for each formula being worked out at once: a formula that refers to another formula works that
        // one out first, on the next.
        if (_depth == _evaluators.Count)
        {
            _evaluators.Add(new FormulaEvaluator(this));
        }

        _depth++;
        try
        {
            return _evaluators[_depth - 1].TryEvaluate(formula, cell, record, out value);
        }
        finally
        {
            _depth--;
        }
    }

    /// <summary>
    /// Recalculates every formula in the document, each after the cells it depends on, and stores the results as
    /// Excel does. Formulas in a circular reference, and those that depend on one, keep the results they had unless
    /// <see cref="ExcelSheetState.Iteration"/> is on; then they are worked out over and over, row by row, until no
    /// number changes by <see cref="ExcelSheetState.MaxChange"/> or more in one iteration, or
    /// <see cref="ExcelSheetState.MaxIterations"/> have run (docs/Calculation.md, "Recalculation and iteration").
    /// </summary>
    /// <returns>The number of formulas recalculated; the others kept their saved results.</returns>
    public int Recalculate()
    {
        BeginRecalculation();
        int count = 0;
        try
        {
            foreach (var cell in _document.Cells.NonEmptyCells)
            {
                var address = new ExcelCellAddress(cell.Row, cell.Column);
                if (cell.GetCell().Formula is not null && Compute(address, out _))
                {
                    count++;
                }
            }

            count += ResolveLoops();
            _document.Cells.Loops.Clear();
            _document.Cells.Loops.UnionWith(_unresolved);
            StoreResults();
        }
        finally
        {
            _recalculating = false;
        }

        return count;
    }

    /// <summary>
    /// Gets or sets the clock NOW reads, in local time as the Macintosh's is. The system clock unless set.
    /// </summary>
    public TimeProvider TimeProvider { get; set; } = TimeProvider.System;

    /// <summary>
    /// Gets or sets the state of RAND's generator, the Toolbox's randSeed: each RAND takes the next number in its
    /// sequence (<see cref="NextRandom"/>). It starts at 1, as QuickDraw sets it when Excel starts, and carries on from
    /// one document to the next in a session.
    /// </summary>
    public int RandomSeed { get; set; } = 1;

    /// <summary>
    /// Advances the generator as the Macintosh ROM's Random does (Mac Plus <c>0x839C</c>): the seed times 16,807
    /// modulo 2³¹ − 1, worked out in 16-bit parts, and returns its low 16 bits as a signed number, −32,768 as 0. RAND
    /// takes those bits unsigned and divides by 65,536, so it runs from 0 up to 1 (docs/Calculation.md).
    /// </summary>
    public int NextRandom()
    {
        if (_root is { } root)
        {
            return root.NextRandom();
        }

        uint seed = (uint)RandomSeed;
        uint low = 16807u * (seed & 0xFFFF);
        uint high = 16807u * (seed >> 16) + (low >> 16);
        uint carry = (high + high) >> 16;
        uint next = (low & 0xFFFF) - 0x7FFFFFFFu + ((high & 0x7FFF) << 16) + carry;
        if ((int)next < 0)
        {
            next += 0x7FFFFFFF;
        }

        RandomSeed = (int)next;
        short word = (short)next;
        return word == short.MinValue ? 0 : word;
    }

    /// <summary>
    /// Gets or sets how the calculator finds the documents external references name (<c>Budget!A1</c>): given an
    /// entry's name in the document's external-document table (a file name, or sometimes a path), the document, or
    /// null when it is not to be had, in which case those formulas keep their saved results. A linked document's cells
    /// are read as they hold now, as Excel reads a closed document's from its file; documents it links to are found the
    /// same way.
    /// </summary>
    public Func<string, ExcelDocument?>? DocumentResolver { get; set; }

    // The calculators of linked documents, by name, sharing this one's clock and generator.
    private readonly Dictionary<string, ExcelCalculator?> _linked = new(StringComparer.Ordinal);
    private ExcelCalculator? _root;

    // The empty sheet a reference to the active sheet reads while a chart is in front.
    private ExcelCalculator? _noSheet;

    // The calculator for the document an external reference names: this one for the active sheet (the entry named
    // 00) or itself (an empty name), otherwise the resolved document's, or null.
    internal ExcelCalculator? ResolveExternal(int index)
    {
        var entries = _document.ExternalDocuments;
        if (index < 1 || index > entries.Count)
        {
            return null;
        }

        string name = entries[index - 1].Name;
        if (name == "\0" && CurrentRun?.Session is { } session)
        {
            // While a command macro runs, the active sheet is the document it is working on. With a chart in front
            // there is none, and a reference to the active sheet reads as empty cells (`Chart Sweep`: GALLERY.AREA(!D1)
            // is #VALUE!, as for no type, and LEGEND(!D3) is TRUE, where D3 of the worksheet behind holds text).
            if (session.Active is { } active)
            {
                return active;
            }

            if (session.Runner.ActiveChart is not null)
            {
                return _noSheet ??= new ExcelCalculator(ExcelDocument.CreateWorksheet(Language), Version, Language);
            }
        }

        if (name.Length == 0 || name == "\0")
        {
            return this;
        }

        return ResolveDocument(name);
    }

    // The calculator for a document named as the external-document table names it, or null when it is not to be had.
    internal ExcelCalculator? ResolveDocument(string name)
    {
        if (!_linked.TryGetValue(name, out var linked))
        {
            var document = DocumentResolver?.Invoke(name);
            linked = document is null ? null : new ExcelCalculator(document, Version, Language)
            {
                DocumentResolver = DocumentResolver,
                TimeProvider = TimeProvider,
                _root = _root ?? this,
                LinkName = name,
            };
            _linked[name] = linked;
        }

        return linked;
    }

    // Whether a reference to a document DocumentResolver does not give is #REF!, as Excel's calculation just after an
    // import finds it (docs/Import.md), rather than keeping the formula's saved result.
    internal bool MissingDocumentsAreErrors { get; init; }

    // The name this calculator's document was found by, as a linked document; null for the one the caller made.
    internal string? LinkName { get; private init; }

    // Function macros: the runs under way, and the values the macro sheet's cells and ARGUMENT's names have been given,
    // which they keep from one call to the next, as Excel's cells do.
    private readonly Stack<MacroRun> _runs = new();
    private readonly Dictionary<int, ExcelValue> _macroValues = [];
    private SortedVectors? _sortedVectors;

    // The formats TEXT compiled, by release and text, null for one that is #VALUE!.
    private readonly Dictionary<(string Text, ExcelVersion Version), ExcelNumberFormat?> _textFormats = [];
    private const int MaxTextFormats = 256;

    internal Dictionary<string, Operand> MacroNames { get; } = new(StringComparer.OrdinalIgnoreCase);

    internal MacroRun? CurrentRun => _runs.Count > 0 ? _runs.Peek() : null;

    // SET.VALUE: a macro sheet cell holds a value until it is worked out again.
    internal void SetMacroValue(int row, int column, ExcelValue value)
        => _macroValues[CellKey.Of(row, column)] = _document.RoundsToDisplayed && _document.Cells.Find(row, column) is { } cell ? Stored(cell, value) : value;

    /// <summary>
    /// Runs a function macro on this macro sheet from its first cell, down the column (docs/Calculation.md): each
    /// formula is worked out in turn and its cell keeps the result; cells without one are passed over; RETURN ends the
    /// run with its value, converted to RESULT's type; GOTO carries on from another cell; past the last row it is #N/A.
    /// False for a formula the calculator cannot work out.
    /// </summary>
    internal bool TryRunFunctionMacro(ExcelCellAddress start, MacroArgument[] arguments, CellArea? caller, CommandSession? session, MacroErrorHandling? errorHandling, out Operand returned, out ExcelValueTypes resultType)
    {
        returned = default;
        resultType = FormulaEvaluator.AnyValue;
        if (_runs.Count >= 32)
        {
            return false;
        }

        // A run the runner starts checks for errors afresh; a function macro shares its caller's setting.
        var run = new MacroRun(arguments) { Caller = caller, Session = session };
        run.ErrorHandling = errorHandling ?? new MacroErrorHandling(run);
        _runs.Push(run);
        try
        {
            int row = start.Row, column = start.Column, lastRow = _document.Cells.RowCount - 1;
            for (int steps = 0; steps < 65536; steps++)
            {
                if (row > lastRow)
                {
                    returned = Operand.Of(ExcelError.NotAvailable);
                    return true;
                }

                var address = new ExcelCellAddress(row, column);
                if (_document.Cells.Find(address)?.Formula is { } formula)
                {
                    if (!TryEvaluate(formula, address, RecordContext.None, out var result))
                    {
                        if (session is not null && _document == session.Runner.MacroSheet)
                        {
                            session.Runner.StoppedAt ??= address;
                        }

                        return false;
                    }

                    SetMacroValue(address.Row, address.Column, result);
                    if (run.Halted)
                    {
                        returned = Operand.Of(ExcelError.NotAvailable);
                        return true;
                    }

                    if (run.Returned is { } value)
                    {
                        returned = value;
                        resultType = run.ResultType;
                        return true;
                    }

                    if (run.Jump is { } jump)
                    {
                        (row, column) = (jump.Row, jump.Column);
                        run.Jump = null;
                        continue;
                    }
                }

                row++;
            }

            return false;
        }
        finally
        {
            _runs.Pop();
        }
    }

    // While a table is worked out, its input cells hold the values the table puts in them and every formula is worked
    // out afresh from them.
    private sealed class WhatIf(Dictionary<int, ExcelValue> inputs)
    {
        public Dictionary<int, ExcelValue> Inputs { get; } = inputs;

        public Dictionary<int, ExcelValue> Results { get; } = [];

        public HashSet<int> InProgress { get; } = [];
    }

    private WhatIf? _whatIf;

    /// <summary>
    /// A cell of a table (the TABLE command, spec §12.6): its formula, in the row above the table for a column input,
    /// the column to its left for a row input, or the corner for both, worked out with each input cell holding the value
    /// beside the cell (left of its row for the column input, above its column for the row input). Formulas that depend
    /// on the input follow it; a constant in the formula's place is the result.
    /// </summary>
    private bool TryEvaluateTable(ExcelFormula formula, ExcelCellAddress cell, out ExcelValue value)
    {
        value = default;
        var anchor = formula.IsSharedAnchor ? formula : formula.SharedAnchor is { } at ? _document.Cells.Find(at)?.Formula : null;
        if (anchor?.SharedRange is not { } range || anchor.TableInputs is not var (rowInput, columnInput))
        {
            return false;
        }

        if ((rowInput is not null && anchor.RowInputDeleted) || (columnInput is not null && anchor.ColumnInputDeleted))
        {
            value = ExcelValue.FromError(ExcelError.Reference);
            return true;
        }

        int formulaRow = rowInput is not null && columnInput is null ? cell.Row : range.FirstRow - 1;
        int formulaColumn = columnInput is not null && rowInput is null ? cell.Column : range.FirstColumn - 1;
        var inputs = new Dictionary<int, ExcelValue>();
        if (rowInput is { } row)
        {
            inputs[CellKey.Of(row)] = GetCellValue(range.FirstRow - 1, cell.Column);
        }

        if (columnInput is { } column)
        {
            inputs[CellKey.Of(column)] = GetCellValue(cell.Row, range.FirstColumn - 1);
        }

        var saved = _whatIf;
        _whatIf = new WhatIf(inputs);
        try
        {
            // An empty formula cell gives 0, as any formula's empty result does.
            value = GetCellValue(formulaRow, formulaColumn);
            if (value.IsEmpty)
            {
                value = 0;
            }

            return true;
        }
        finally
        {
            _whatIf = saved;
        }
    }

    /// <summary>
    /// Recalculates what Excel recalculates when it opens the document (spec §6, §12.3; docs/Calculation.md, "What a
    /// change recalculates"): every formula when the sheet was saved needing recalculation or precision is as
    /// displayed, otherwise only the formulas waiting to be recalculated, every other formula keeping its stored result.
    /// Precision is Excel's setting, which <see cref="ExcelSheetState.FullPrecision"/> holds for the first document
    /// opened.
    /// </summary>
    /// <returns>The number of formulas recalculated.</returns>
    public int RecalculateOpened()
    {
        if (_document.State.RecalculationState != ExcelRecalculationState.Clean || !_document.State.FullPrecision)
        {
            return Recalculate();
        }

        if (Version < ExcelVersion.Excel150)
        {
            return Recalculate([]);
        }

        // Excel 1.5 also recalculates every formula that reads the cell it is in, then what depends on those as after a
        // change (`Open Recalc`).
        var own = new List<ExcelCellAddress>();
        foreach (var entry in _document.Cells.NonEmptyCells)
        {
            if (entry.Type is ExcelCellType.Formula or ExcelCellType.NumericFormula && ReadsOwnCell(entry.GetCell().Formula!))
            {
                own.Add(new ExcelCellAddress(entry.Row, entry.Column));
            }
        }

        return Recalculate(own);
    }

    // Whether a formula reads the cell it is in: ROW() or COLUMN() with no argument, an area taken as a value (whose
    // value is the cell in the formula's row or column; an array formula takes it element by element instead), or a
    // name whose definition has a relative reference or reads the cell itself.
    private bool ReadsOwnCell(ExcelFormula formula)
    {
        if (formula.IsTable)
        {
            return false;
        }

        ReadOnlySpan<byte> expression = formula.Expression, fixupBytes = formula.Fixups;
        if (formula.IsArrayFormula)
        {
            var anchor = formula.IsSharedAnchor ? formula : formula.SharedAnchor is { } at ? _document.Cells.Find(at)?.Formula : null;
            if (anchor is null || anchor.SharedExpression.IsEmpty)
            {
                return false;
            }

            expression = anchor.SharedExpression;
            fixupBytes = anchor.SharedFixups;
        }

        var fixups = new FormulaDecompiler.FixupSource(fixupBytes);
        return ReadsOwnCell(expression, ref fixups, definition: false, intersects: !formula.IsArrayFormula, depth: 0);
    }

    private const int MaxNameDepth = 16;

    private bool ReadsOwnCell(ReadOnlySpan<byte> expression, ref FormulaDecompiler.FixupSource fixups, bool definition, bool intersects,
        int depth)
    {
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            int p = token.Offset + 1;
            var tokenClass = (TokenClass)(token.RawCode >> 5 & 3);
            switch (token.Code)
            {
                case FunctionVarArgs when (FunctionNumber)expression[p + 1] is FunctionNumber.Row or FunctionNumber.Column
                    && (expression[p] & ArgumentCountMask) == 0:
                    return true;
                case AreaToken or MemoryAreaToken when !definition && intersects && tokenClass == TokenClass.Value:
                    return true;
                case RelativeReferenceToken when definition && (BinaryPrimitives.ReadUInt16BigEndian(expression[p..]) & RowWord.Flags) != 0:
                    return true;
                case RelativeAreaToken when definition
                    && ((BinaryPrimitives.ReadUInt16BigEndian(expression[p..]) | BinaryPrimitives.ReadUInt16BigEndian(expression[(p + 2)..])) & RowWord.Flags) != 0:
                    return true;
                case NameToken:
                {
                    ushort index = fixups.NextWord(expression, token);
                    var names = _document.Names;
                    if (index < 1 || index > names.Count || depth >= MaxNameDepth || names[index - 1].Definition.IsEmpty)
                    {
                        continue;
                    }

                    var definitionBytes = names[index - 1].Definition.Span;
                    var inPlace = new FormulaDecompiler.FixupSource([], null, inPlace: true);
                    if (ReadsOwnCell(definitionBytes, ref inPlace, definition: true, intersects, depth + 1)
                        || (!definition && intersects && tokenClass == TokenClass.Value && EndsWithArea(definitionBytes)))
                    {
                        return true;
                    }

                    continue;
                }
            }

            if (!definition)
            {
                fixups.Pass(expression, token);
            }
        }

        return false;
    }

    // Whether a definition's last token is an area, so that the name used for a value takes one cell of it.
    private static bool EndsWithArea(ReadOnlySpan<byte> definition)
    {
        byte last = 0;
        foreach (var token in FormulaTokens.Enumerate(definition))
        {
            last = token.Code;
        }

        return last is AreaToken or RelativeAreaToken;
    }

    // The tokens ReadsOwnCell looks for (spec §15.2): a definition's references are 2C and 2D, relative where a row
    // word's flags say so.
    private const byte NameToken = 0x23, AreaToken = 0x25, MemoryAreaToken = 0x26, RelativeReferenceToken = 0x2C,
        RelativeAreaToken = 0x2D, FunctionVarArgs = 0x22;

    // The count byte of a call with a variable number of arguments; Excel 1.5 sets bit 7 for a command's dialog form.
    private const byte ArgumentCountMask = 0x7F;

    /// <summary>
    /// Recalculates what Excel 1.00 recalculates after cells change (docs/Calculation.md, "What a change
    /// recalculates"): a formula entered in a changed cell, the formulas waiting to be recalculated (a volatile formula
    /// Excel entered stays waiting), and, for each changed cell some formula refers to, every formula that refers to a
    /// cell in its row from another column and every formula in its column that refers to the cell itself, an area or a
    /// name referring to every cell it covers; and in turn those formulas' dependents, whether or not their results
    /// changed. A formula only a volatile formula refers to, or none, changes nothing else, and every other formula
    /// keeps its stored result, even a wrong one.
    /// </summary>
    /// <param name="changed">The cells entered or cleared, even with what they held, and the formulas using a name that
    /// changed.</param>
    /// <returns>The number of formulas recalculated.</returns>
    public int Recalculate(IEnumerable<ExcelCellAddress> changed)
    {
        ArgumentNullException.ThrowIfNull(changed);
        return changed switch
        {
            ExcelCellAddress[] array => Recalculate(array, kept: null),
            List<ExcelCellAddress> list => Recalculate(CollectionsMarshal.AsSpan(list), kept: null),
            _ => Recalculate([.. changed], kept: null),
        };
    }

    // The same, the formulas in kept changing what depends on them but keeping their own results (an array formula SORT
    // moved, `Array Editing` R04).
    internal int Recalculate(ReadOnlySpan<ExcelCellAddress> changed, HashSet<int>? kept)
    {
        var index = DependencyIndex.Of(_document);

        // The sets are kept from one recalculation to the next, as a macro recalculates after every command; taken while
        // in use, should a recalculation start another.
        var scratch = _recalculation ?? new Recalculation();
        _recalculation = null;
        var (recalculate, queue, waiting) = scratch;
        recalculate.Clear();
        queue.Clear();
        waiting.Clear();
        try
        {
            return Recalculate(changed, kept, index, recalculate, queue, waiting);
        }
        finally
        {
            // A large set is let go rather than kept.
            if (recalculate.Count <= MaxKeptRecalculation)
            {
                _recalculation = scratch;
            }
        }
    }

    private const int MaxKeptRecalculation = 4096;

    private Recalculation? _recalculation;

    private sealed record Recalculation(HashSet<int> Recalculate, Queue<int> Queue, List<int> Waiting)
    {
        public Recalculation()
            : this([], new Queue<int>(), [])
        {
        }
    }

    private int Recalculate(ReadOnlySpan<ExcelCellAddress> changed, HashSet<int>? kept, DependencyIndex index, HashSet<int> recalculate, Queue<int> queue, List<int> waiting)
    {
        // The formulas waiting, row by row: those read waiting and not yet recalculated, volatile ones entered since, and
        // those left in a circular reference.
        waiting.AddRange(index.ReadWaiting);
        foreach (int key in _document.Cells.Loops)
        {
            if (_document.Cells.GetCellType(CellKey.Row(key), CellKey.Column(key)) is ExcelCellType.Formula or ExcelCellType.NumericFormula)
            {
                waiting.Add(key);
            }
        }

        foreach (int key in _entered)
        {
            if (_document.Cells.GetCellType(CellKey.Row(key), CellKey.Column(key)) is ExcelCellType.Formula or ExcelCellType.NumericFormula
                && !index.IsReadWaiting(key))
            {
                waiting.Add(key);
            }
        }

        waiting.Sort();
        foreach (int key in waiting)
        {
            if (IsWaiting(key))
            {
                recalculate.Add(key);
                queue.Enqueue(key);
            }
        }

        foreach (var address in changed)
        {
            int key = CellKey.Of(address);
            if (_document.Cells.Find(address)?.Formula is { } formula)
            {
                recalculate.Add(key);
                if (ExcelDocument.IsVolatile(formula.Expression))
                {
                    _entered.Add(key);
                }
                else
                {
                    _entered.Remove(key);
                }
            }
            else
            {
                _entered.Remove(key);
            }

            queue.Enqueue(key);
        }

        index.BeginTouching();
        while (queue.TryDequeue(out int key))
        {
            if (recalculate.Contains(key) && index.TryGetBlock(key, out var shared))
            {
                for (int r = shared.FirstRow; r <= shared.LastRow; r++)
                {
                    for (int c = shared.FirstColumn; c <= shared.LastColumn; c++)
                    {
                        if (recalculate.Add(CellKey.Of(r, c)))
                        {
                            queue.Enqueue(CellKey.Of(r, c));
                        }
                    }
                }
            }

            index.Touch(CellKey.Row(key), CellKey.Column(key), recalculate, queue);
        }

        if (kept is not null)
        {
            recalculate.ExceptWith(kept);
        }

        return RecalculateOnly(recalculate);
    }

    // Works out the formulas among the cells given, each after those of the others it depends on, and none besides:
    // a formula they refer to outside them keeps what it holds.
    internal int RecalculateOnly(HashSet<int> recalculate)
    {
        BeginRecalculation();
        _only = recalculate;
        int count = 0;
        try
        {
            foreach (int key in recalculate)
            {
                if (_document.Cells.GetCellType(CellKey.Row(key), CellKey.Column(key)) is ExcelCellType.Formula or ExcelCellType.NumericFormula
                    && Compute(CellKey.Address(key), out _))
                {
                    count++;
                }
            }

            count += ResolveLoops();
            _document.Cells.Loops.ExceptWith(recalculate);
            _document.Cells.Loops.UnionWith(_unresolved);
            StoreResults();
        }
        finally
        {
            _recalculating = false;
            _only = null;
        }

        return count;
    }

    // Whether a formula is on Excel's list of formulas waiting to be recalculated: read so (its link word neither 00 00
    // nor FF FE, spec §12.3) and not yet recalculated, volatile and either entered since or read waiting, or left in a
    // circular reference.
    private bool IsWaiting(int key)
    {
        if (_entered.Contains(key) || _document.Cells.Loops.Contains(key))
        {
            return true;
        }

        return _document.Cells.Find(CellKey.Row(key), CellKey.Column(key))?.Formula is { } formula
            && formula.Reserved[..2] is not ([0, 0] or [0xFF, 0xFE])
            && (ExcelDocument.IsVolatile(formula.Expression) || _takenOff.Add(key));
    }

    private void StoreResults()
    {
        foreach (var (key, value) in _results)
        {
            // The cell's type follows its formula's result (spec §12.4).
            _document.Cells[CellKey.Row(key), CellKey.Column(key)].Formula?.StoreResult(value);
        }
    }

    // Finds the last value not greater than one looked up in a vector of the document's cells (FindSorted), when the
    // cells read as they hold: false when a table or a macro's values stand in for some, or the vector can't be kept.
    internal bool TryFindSorted(int row, int column, int length, bool down, ExcelValue value, out int found)
    {
        found = -1;
        return _whatIf is null && _macroValues.Count == 0 && length >= SortedVectors.MinLength
            && (_sortedVectors ??= new SortedVectors(_document.Cells)).TryFind(row, column, length, down, value, out found);
    }

    // A format as TEXT compiles it (Excel 1.5's with a text section), or null where TEXT gives #VALUE!; kept, as
    // formulas use few formats over and over.
    internal ExcelNumberFormat? TextFormat(string text, ExcelVersion version)
    {
        if (_textFormats.TryGetValue((text, version), out var format))
        {
            return format;
        }

        try
        {
            format = NumberFormatCompiler.Compile(text, version, Language, textSection: version >= ExcelVersion.Excel150, forText: true);
        }
        catch (FormatException)
        {
            format = null;
        }

        if (_textFormats.Count == MaxTextFormats)
        {
            _textFormats.Clear();
        }

        return _textFormats[(text, version)] = format;
    }

    // The value a cell holds for a formula that refers to it: during a recalculation a formula's new result, worked out
    // first if need be; otherwise what the cell holds.
    internal ExcelValue GetCellValue(int row, int column)
    {
        if (_whatIf is { } whatIf)
        {
            return GetWhatIfValue(whatIf, row, column);
        }

        if (_macroValues.Count > 0 && _macroValues.TryGetValue(CellKey.Of(row, column), out var macroValue))
        {
            return macroValue;
        }

        var cell = _document.Cells.Find(row, column);
        if (cell is null)
        {
            return ExcelValue.Empty;
        }

        if (_recalculating && cell.Type is ExcelCellType.Formula or ExcelCellType.NumericFormula
            && (_only is null || _only.Contains(CellKey.Of(row, column))))
        {
            if (Compute(new ExcelCellAddress(row, column), out var value))
            {
                return value;
            }

            if (_probing && _unresolved.Contains(CellKey.Of(row, column)))
            {
                return Unresolved;
            }
        }

        return cell.Value;
    }

    // A cell's value while a table is worked out: an input holds the table's value, and every formula is worked out
    // afresh, once, from the inputs (a formula in a loop keeps what it holds).
    private ExcelValue GetWhatIfValue(WhatIf whatIf, int row, int column)
    {
        var address = new ExcelCellAddress(row, column);
        int key = CellKey.Of(address);
        if (whatIf.Inputs.TryGetValue(key, out var input) || whatIf.Results.TryGetValue(key, out input))
        {
            return input;
        }

        var cell = _document.Cells.Find(row, column);
        if (cell?.Formula is not { } formula)
        {
            return cell?.Value ?? ExcelValue.Empty;
        }

        if (!RuntimeHelpers.TryEnsureSufficientExecutionStack())
        {
            return OnNewStack(() => GetWhatIfValue(whatIf, row, column));
        }

        if (!whatIf.InProgress.Add(key))
        {
            return cell.Value;
        }

        try
        {
            var value = TryEvaluate(formula, address, RecordContext.None, out var result) ? result : cell.Value;
            whatIf.Results[key] = value;
            return value;
        }
        finally
        {
            whatIf.InProgress.Remove(key);
        }
    }

    // Works out a formula during a recalculation, after those it refers to. One in a circular reference, or that depends on
    // one, is left for ResolveLoops.
    private bool Compute(ExcelCellAddress address, out ExcelValue value)
    {
        int key = CellKey.Of(address);
        if (_results.TryGetValue(key, out value))
        {
            return true;
        }

        // A formula works out the ones it refers to first, so a column in which each refers to the next goes as deep as it
        // is long.
        if (!RuntimeHelpers.TryEnsureSufficientExecutionStack())
        {
            (bool computed, value) = OnNewStack(() => (Compute(address, out var result), result));
            return computed;
        }

        var cell = _document.Cells[address.Row, address.Column];
        if (_unresolved.Contains(key) || !_inProgress.Add(key))
        {
            _circular = true;
            value = cell.Value;
            return false;
        }

        bool outer = _circular;
        _circular = false;
        try
        {
            if (cell.Formula is { } formula && TryEvaluate(formula, address, out value))
            {
                if (_circular)
                {
                    _unresolved.Add(key);
                    _arrayUnresolved |= formula.IsArrayFormula;
                    value = cell.Value;
                    return false;
                }

                _circular = false;
                _results[key] = value = Stored(cell, value);
                return true;
            }

            value = cell.Value;
            return false;
        }
        finally
        {
            _circular |= outer;
            _inProgress.Remove(key);
        }
    }

    // The error a cell in a circular reference reads as while probing: a code no cell or formula gives.
    private static readonly ExcelValue Unresolved = ExcelValue.FromErrorCode(0xFE);

    // Works out what the first pass over the formulas left because of circular references: the elements of array
    // formulas that do not depend on one, then, with iteration on, the rest over and over (27.0c in 1.00). With
    // iteration off these keep what they held (`Circular No Iteration`; `Array Editing` R20: =SUM($A$3:$H$8) entered in
    // F5 stays 0). Returns how many formulas it worked out.
    private int ResolveLoops()
    {
        int count = _arrayUnresolved ? SettleArrays() : 0;
        if (_unresolved.Count > 0 && _document.State.Iteration && _document.Kind != ExcelDocumentKind.MacroSheet)
        {
            count += Iterate();
        }

        return count;
    }

    // Excel leaves out only the elements of an array formula that depend on a waiting cell, and works them out when that
    // cell is done, so an array may depend on its own cells: with 10 in A4, {=A2:A4+1} in A1:A3 is 13, 12, 11 (`Loop
    // Shift Off`). The formulas left are gone through until none more can be worked out, down the sheet and back up in
    // turn, as such a chain runs one way or the other.
    private int SettleArrays()
    {
        int[] keys = [.. _unresolved];
        Array.Sort(keys);
        int left = keys.Length;
        for (bool settled = true; settled && left > 0;)
        {
            settled = false;
            int kept = 0;
            for (int i = 0; i < left; i++)
            {
                if (TrySettle(keys[i]))
                {
                    settled = true;
                }
                else
                {
                    keys[kept++] = keys[i];
                }
            }

            left = kept;
            Array.Reverse(keys, 0, left);
        }

        return keys.Length - left;
    }

    // Works out a formula left over if it no longer depends on another one: an array formula's element when it comes out
    // the same whatever those cells hold.
    private bool TrySettle(int key)
    {
        var address = CellKey.Address(key);
        var formula = _document.Cells[address].Formula!;
        int seed = RandomSeedInUse;
        _circular = false;
        bool worked = TryEvaluate(formula, address, out var value);
        if (worked && _circular)
        {
            if (!formula.IsArrayFormula)
            {
                return false;
            }

            RandomSeedInUse = seed;
            _probing = true;
            try
            {
                if (!TryEvaluate(formula, address, out var probed) || !probed.Equals(value))
                {
                    return false;
                }
            }
            finally
            {
                _probing = false;
            }
        }

        _unresolved.Remove(key);
        if (worked)
        {
            _results[key] = Stored(_document.Cells[address], value);
        }

        return true;
    }

    // A formula's result as Excel stores it: with precision as displayed a number is rounded to the cell's format.
    private ExcelValue Stored(ExcelCell cell, ExcelValue value)
        => value.Kind == ExcelValueKind.Number && _document.RoundsToDisplayed ? _document.AsDisplayed(cell, value.Number, Language) : value;

    // The generator's state, which linked documents' calculators share.
    private int RandomSeedInUse
    {
        get => (_root ?? this).RandomSeed;
        set => (_root ?? this).RandomSeed = value;
    }

    // One step of an iteration: a formula, or an array formula worked out whole.
    private readonly record struct LoopStep(int Key, ExcelFormula Formula, ExcelRange? Block);

    // Iterates the formulas left in circular references and those that depend on them (27.10, 27.11 in 1.00): row by row
    // across the sheet, whichever was entered last (`Loop Entered Last`), each from what the others hold by then, until in
    // one iteration no number changes by the maximum change or more, or the most iterations have run.
    private int Iterate()
    {
        var state = _document.State;
        double maxChange = state.MaxChange;
        var steps = LoopSteps(out var tables);
        ExcelValue[] elements = [];
        for (int iteration = 1; ; iteration++)
        {
            bool changed = false;
            foreach (var (key, formula, block) in steps)
            {
                if (block is not { } range)
                {
                    if (TryEvaluate(formula, CellKey.Address(key), out var value))
                    {
                        changed |= StoreIterated(key, value, maxChange);
                    }

                    continue;
                }

                // Every element comes from what the cells held before any of them changes (`Loop Cross On`).
                int columns = range.LastColumn - range.FirstColumn + 1, size = (range.LastRow - range.FirstRow + 1) * columns;
                if (elements.Length < size)
                {
                    elements = new ExcelValue[size];
                }

                bool worked = true;
                for (int i = 0; i < size && worked; i++)
                {
                    worked = TryEvaluate(formula, new ExcelCellAddress(range.FirstRow + i / columns, range.FirstColumn + i % columns), out elements[i]);
                }

                for (int i = 0; i < size && worked; i++)
                {
                    changed |= StoreIterated(CellKey.Of(range.FirstRow + i / columns, range.FirstColumn + i % columns), elements[i], maxChange);
                }
            }

            if (!changed || iteration >= state.MaxIterations)
            {
                break;
            }
        }

        // Tables are worked out once the loops are done.
        foreach (int key in tables)
        {
            var address = CellKey.Address(key);
            var cell = _document.Cells[address];
            if (TryEvaluate(cell.Formula!, address, out var value))
            {
                _results[key] = Stored(cell, value);
            }
        }

        int count = 0;
        foreach (int key in _unresolved)
        {
            count += _results.ContainsKey(key) ? 1 : 0;
        }

        return count;
    }

    // The formulas to iterate, row by row. An array formula none of whose elements could be worked out is one step, at its
    // first cell; once some are (`Loop Array Two On`), each of the others is a step of its own.
    private List<LoopStep> LoopSteps(out List<int> tables)
    {
        int[] keys = [.. _unresolved];
        Array.Sort(keys);
        var steps = new List<LoopStep>(keys.Length);
        var whole = new HashSet<int>();
        tables = [];
        foreach (int key in keys)
        {
            var address = CellKey.Address(key);
            var formula = _document.Cells[address].Formula!;
            if (formula.IsTable)
            {
                tables.Add(key);
            }
            else if (!formula.IsArrayFormula)
            {
                steps.Add(new LoopStep(key, formula, null));
            }
            else if (formula.IsSharedAnchor && formula.SharedRange is { } range && IsWholeBlock(address, range))
            {
                whole.Add(key);
                steps.Add(new LoopStep(key, formula, range));
            }
            else if (formula.IsSharedAnchor || formula.SharedAnchor is not { } anchor || !whole.Contains(CellKey.Of(anchor)))
            {
                steps.Add(new LoopStep(key, formula, null));
            }
        }

        return steps;
    }

    // Whether every cell of an array formula's range is a cell of that formula left in a circular reference.
    private bool IsWholeBlock(ExcelCellAddress anchor, ExcelRange range)
    {
        for (int row = range.FirstRow; row <= range.LastRow; row++)
        {
            for (int column = range.FirstColumn; column <= range.LastColumn; column++)
            {
                var address = new ExcelCellAddress(row, column);
                if (!_unresolved.Contains(CellKey.Of(address))
                    || (address != anchor && _document.Cells.Find(address)?.Formula?.SharedAnchor != anchor))
                {
                    return false;
                }
            }
        }

        return true;
    }

    // Keeps an iteration's result and says whether it changed enough for another iteration. Only a number counts, by its
    // difference from the number the cell held, or from 0 where it held none: text, logical values and errors never call for
    // another (`Loop Text`, `Loop Logical`, `Loop Error`), and a change of exactly the maximum does (28.05 in 1.00).
    private bool StoreIterated(int key, ExcelValue value, double maxChange)
    {
        var cell = _document.Cells[CellKey.Address(key)];
        var held = _results.TryGetValue(key, out var result) ? result : cell.Value;
        _results[key] = value = Stored(cell, value);
        return value.Kind == ExcelValueKind.Number
            && !(Math.Abs(held.Kind == ExcelValueKind.Number ? value.Number - held.Number : value.Number) < maxChange);
    }

    private const int NewStackSize = 64 * 1024 * 1024;

    // Runs a function on a thread of its own while this one, whose stack is nearly full, waits for it.
    private static T OnNewStack<T>(Func<T> function)
    {
        T result = default!;
        ExceptionDispatchInfo? error = null;
        var thread = new Thread(
            () =>
            {
                try
                {
                    result = function();
                }
                catch (Exception e)
                {
                    error = ExceptionDispatchInfo.Capture(e);
                }
            },
            NewStackSize);
        thread.Start();
        thread.Join();
        error?.Throw();
        return result;
    }

    // An area without the rows and columns past the last cell the sheet has, which are empty: none are left out while a
    // table or a macro's values can stand in for a cell anywhere.
    internal CellArea ClipToCells(in CellArea area)
        => _whatIf is not null || _macroValues.Count > 0
            ? area
            : area with { LastRow = Math.Min(area.LastRow, _document.Cells.RowCount - 1), LastColumn = Math.Min(area.LastColumn, _document.Cells.ColumnCount - 1) };

    // The results and the cells in progress are shared by one recalculation at a time: nothing a recalculation works
    // out recalculates its own document, since commands run only from a macro sheet, which is never recalculated.
    private void BeginRecalculation()
    {
        if (_recalculating)
        {
            throw new InvalidOperationException("The document is already being recalculated.");
        }

        _results.Clear();
        _inProgress.Clear();
        _unresolved.Clear();
        _arrayUnresolved = false;
        _recalculating = true;
    }
}
