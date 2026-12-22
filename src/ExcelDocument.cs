using System.Buffers;
using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// An Excel 1.x for Macintosh worksheet or macro sheet.
/// </summary>
public sealed partial class ExcelDocument
{
    /// <summary>The magic number at the start of every worksheet and macro sheet.</summary>
    public const ushort Magic = 0x5327;

    /// <summary>
    /// The version of Mac OS Roman the library reads and writes text with: Apple's current table, in which byte 0xDB
    /// is the euro sign (spec §1). Pass it to <see cref="MacRoman"/> to convert text the same way.
    /// </summary>
    public const MacRomanVariant TextVariant = MacRomanVariant.Euro;

    /// <summary>
    /// Gets or sets the format version: 17, readable by every Excel 1.x, or 18, written by Excel 1.5 when the
    /// document uses something only Excel 1.5 can read (spec §2.1). Changing it converts <see cref="NumberFormats"/> to
    /// the form that version stores.
    /// </summary>
    /// <exception cref="InvalidOperationException">Set to 17 while a number format needs Excel 1.5.</exception>
    public ExcelFormatVersion Version
    {
        get => _version;
        set
        {
            if (!Enum.IsDefined(value))
            {
                throw new ArgumentOutOfRangeException(nameof(value), value, "The format version is 17 or 18.");
            }

            if (value == _version)
            {
                return;
            }

            // Number formats have four slots in a version-18 file and three in a version-17 one (spec §7).
            if (value < ExcelFormatVersion.Version18 && NumberFormats.Find(f => f.RequiresVersion18) is { } format)
            {
                throw new InvalidOperationException($"The number format \"{format.ToText(ExcelVersion.Excel150)}\" can only be read by Excel 1.5, so the document must stay version 18.");
            }

            int slots = value >= ExcelFormatVersion.Version18 ? 4 : 3;
            for (int i = 0; i < NumberFormats.Count; i++)
            {
                NumberFormats[i] = NumberFormats[i].ForSlotCount(slots);
            }

            _version = value;
        }
    }

    private ExcelFormatVersion _version = ExcelFormatVersion.Version17;

    /// <summary>The code signature every Excel 1.x release writes in header word 4 (spec §4).</summary>
    public const ushort CodeSignature = 0xAB27;

    private int _sourceLength;

    private ExcelDocument(ExcelSheetState state)
    {
        State = state;
    }

    /// <summary>Gets or sets the code signature of the build that wrote the file (header word 4).</summary>
    public ushort Signature { get; set; } = CodeSignature;

    /// <summary>Gets the six bytes that follow the signature, zero in every file.</summary>
    public ReadOnlyMemory<byte> HeaderReserved { get; private set; } = new byte[6];

    /// <summary>
    /// Gets or sets the first of the two embedded p-code segments (spec §4.1), the one a different build of Excel
    /// loads to read this document through a link while it is closed. Documents created with this library have
    /// empty segments. A document read from a file refers to the file's bytes rather than copying them.
    /// </summary>
    public ReadOnlyMemory<byte> CodeSegment1 { get; set; }

    /// <summary>Gets or sets the second embedded p-code segment (spec §4.1).</summary>
    public ReadOnlyMemory<byte> CodeSegment2 { get; set; }

    /// <summary>Gets or sets the function count of the writing build (208 for Excel 1.x).</summary>
    public ushort FunctionCount { get; set; } = (ushort)ExcelFunctions.Count;

    /// <summary>
    /// Gets the names of the functions numbered from 208 up to <see cref="FunctionCount"/>, which a file without an
    /// extra header carries at the start of section 7 when its count is above 208 (spec §14), so that Open can
    /// check they mean the same functions. Excel 1.00's code supports the list for a build whose function table
    /// is longer than its start-up count, but released 1.00 has 208 of each: it never writes a name and refuses
    /// any file whose count is above 208. Excel 1.01 and later dropped the list, so no known file has one.
    /// </summary>
    public List<string> ExtraFunctionNames { get; } = [];

    /// <summary>Gets the sheet state block.</summary>
    public ExcelSheetState State { get; }

    /// <summary>
    /// Gets or sets the fonts of the System the document is shown under, which Excel measures its cells with
    /// (docs/Display.md): how General fits a column, when a value becomes #s, where text runs, and the row height. Any
    /// family the System has is measured exactly, and one it lacks as Geneva or Chicago, as the Font Manager
    /// substitutes them. Null measures with the fonts of Excel 1.00's System, whose metrics the library holds, and a
    /// family that System lacks as a cached digit width per character. Not saved in the file.
    /// </summary>
    public Rendering.MacFontSet? Fonts { get; set; }

    // The metrics of the standard font, from Fonts or Excel 1.00's System; null for a family neither has.
    internal MacFont? StandardFontMetrics => MacFont.Find(State.StandardFont, State.StandardFontSize, Fonts);

    /// <summary>Gets or sets whether this is a worksheet or a macro sheet. Charts are <see cref="Charts.ChartDocument"/>s.</summary>
    public ExcelDocumentKind Kind
    {
        get => _kind;
        set => _kind = value is ExcelDocumentKind.Worksheet or ExcelDocumentKind.MacroSheet
            ? value
            : throw new ArgumentOutOfRangeException(nameof(value), value, "A document is a worksheet or a macro sheet; charts are ChartDocuments.");
    }

    private ExcelDocumentKind _kind = ExcelDocumentKind.Worksheet;

    /// <summary>
    /// Gets or sets the system (locale) code, byte 0 of the extra header that Excel 1.01 and later write (spec §5): 0 in
    /// every sample. Null for a file without an extra header, as Excel 1.00 writes it, which then lists its extra
    /// function names (spec §14).
    /// </summary>
    public byte? SystemCode
    {
        get => _extraHeader.Length > 0 ? _extraHeader[0] : null;
        set => _extraHeader = value is { } code ? [code, .. _extraHeader.Length > 1 ? _extraHeader[1..] : []] : [];
    }

    /// <summary>
    /// Gets the extra header's bytes, read-only: the system code and any further bytes, which Open skips (spec §5).
    /// </summary>
    public ReadOnlySpan<byte> ExtraHeader => _extraHeader;

    private byte[] _extraHeader = [0];

    /// <summary>Gets or sets the number of built-in number formats of the writing build (19).</summary>
    public byte BuiltInFormatCount { get; set; } = 19;

    /// <summary>Gets the user-defined number formats, numbered from 19 (spec §7).</summary>
    public List<ExcelNumberFormat> NumberFormats { get; } = [];

    /// <summary>
    /// Compiles format text with the given release's rules (see <see cref="ExcelNumberFormat.Parse(string, ExcelVersion, ExcelLanguage?)"/>),
    /// adds it to <see cref="NumberFormats"/> in the form this document's <see cref="Version"/> stores, and returns the
    /// index cells use for it. A format only Excel 1.5 can read needs <see cref="Version"/> 18.
    /// </summary>
    /// <exception cref="InvalidOperationException">The format needs version 18 and the document is version 17, or the
    /// document already has the most formats Excel allows.</exception>
    /// <param name="text">The format text.</param>
    /// <param name="version">The release whose compiler to follow.</param>
    /// <param name="language">The language whose General word and letters the text uses; null for the release's own
    /// (<see cref="ExcelLanguage.For"/>).</param>
    public int AddNumberFormat(string text, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        language ??= ExcelLanguage.For(version);
        var format = ExcelNumberFormat.Parse(text, version, language, Version >= ExcelFormatVersion.Version18);
        if (Version < ExcelFormatVersion.Version18 && ExcelNumberFormat.Parse(text, version, language).RequiresVersion18)
        {
            throw new InvalidOperationException($"\"{text}\" can only be read by Excel 1.5: set Version to {ExcelFormatVersion.Version18} first.");
        }

        if (ExcelNumberFormat.BuiltIn.Count + NumberFormats.Count >= 64)
        {
            throw new InvalidOperationException("A document has at most 64 number formats, built-in ones included.");
        }

        NumberFormats.Add(format);
        return ExcelNumberFormat.BuiltIn.Count + NumberFormats.Count - 1;
    }

    // The index of format text as the format commands find it (07.21 in 1.00): a built-in format, one the document
    // has, or the text added as a new one; null when the document can hold no more. Excel 1.5 keeps any format it reads,
    // and a document holding one only 1.5 reads saves as version 18 (spec §2.1). The text is read in textLanguage and
    // matched against the built-ins of the running Excel's language: the French 1.01 reads a SYLK file's English
    // $#,##0 ;($#,##0) and, finding no French built-in like it, adds it as a format of the document's own.
    internal int? FindOrAddNumberFormat(string text, ExcelVersion version, ExcelLanguage textLanguage, ExcelLanguage language)
    {
        var format = ExcelNumberFormat.Parse(text, version, textLanguage, Version >= ExcelFormatVersion.Version18);
        var builtIn = language.BuiltInFormats;
        for (int i = 0; i < builtIn.Count; i++)
        {
            if (builtIn[i].Equals(format))
            {
                return i;
            }
        }

        for (int i = 0; i < NumberFormats.Count; i++)
        {
            if (NumberFormats[i].Equals(format))
            {
                return builtIn.Count + i;
            }
        }

        if (version >= ExcelVersion.Excel150 && Version < ExcelFormatVersion.Version18 && ExcelNumberFormat.Parse(text, version, textLanguage).RequiresVersion18)
        {
            Version = ExcelFormatVersion.Version18;
        }

        try
        {
            return AddNumberFormat(text, version, textLanguage);
        }
        catch (InvalidOperationException)
        {
            return null;
        }
    }

    /// <summary>
    /// Gets the format index Excel 1.x opens a cell's stored index as, when the file was written by a build with
    /// <see cref="BuiltInFormatCount"/> built-in formats rather than Excel's 19 (spec §7): a built-in index Excel has
    /// stays, one it lacks becomes General, and a user-defined format's index moves to follow Excel's 19.
    /// </summary>
    public int GetOpenedFormatIndex(int index)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        int count = BuiltInFormatCount;
        return index < count ? (index < ExcelNumberFormat.BuiltInCount ? index : 0) : index - count + ExcelNumberFormat.BuiltInCount;
    }

    /// <summary>
    /// Gets the number format a cell's format index refers to: one of the built-in formats, or one of
    /// <see cref="NumberFormats"/> from 19 on. Returns null for an index past the last format.
    /// </summary>
    public ExcelNumberFormat? GetNumberFormat(int index) => GetNumberFormat(index, ExcelLanguage.English);

    /// <summary>
    /// Gets the number format a cell's format index refers to in a given language, whose built-in formats a release
    /// shows: the French 1.01 has its own (<see cref="ExcelLanguage.BuiltInFormats"/>).
    /// </summary>
    public ExcelNumberFormat? GetNumberFormat(int index, ExcelLanguage language)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        ArgumentNullException.ThrowIfNull(language);
        index = GetOpenedFormatIndex(index);
        if (index < ExcelNumberFormat.BuiltIn.Count)
        {
            return language.BuiltInFormats[index];
        }

        index -= ExcelNumberFormat.BuiltIn.Count;
        return index < NumberFormats.Count ? NumberFormats[index] : null;
    }

    // Whether Excel rounds the document's numbers to their cells' formats: precision as displayed. A macro sheet's are
    // rounded too (`Precision Macro`).
    internal bool RoundsToDisplayed => !State.FullPrecision;

    // A number rounded to a cell's format, as precision as displayed has Excel store it.
    internal double AsDisplayed(ExcelCell cell, double value, ExcelLanguage language)
        => GetNumberFormat(cell.NumberFormat, language)?.RoundAsDisplayed(value) ?? value;

    // Rounds a number constant to its cell's format with precision as displayed, for good, and says whether it changed.
    // Whole numbers stored as integers stay as they are (spec §12.1).
    internal bool RoundConstant(ExcelCell cell, ExcelLanguage language)
    {
        if (!RoundsToDisplayed || cell.Type != ExcelCellType.Number)
        {
            return false;
        }

        double value = cell.Value.Number, rounded = AsDisplayed(cell, value, language);
        if (rounded == value)
        {
            return false;
        }

        cell.SetNumber(rounded);
        return true;
    }

    // Rounds every number constant as RoundConstant does.
    internal void RoundConstants(ExcelLanguage language)
    {
        if (!RoundsToDisplayed)
        {
            return;
        }

        foreach (var entry in Cells.NonEmptyCells)
        {
            if (entry.Type == ExcelCellType.Number)
            {
                RoundConstant(entry.GetCell(), language);
            }
        }
    }

    /// <summary>
    /// Gets or sets whether the external-document table is written. It is written whenever
    /// <see cref="ExternalDocuments"/> is non-empty.
    /// </summary>
    public bool HasExternalDocumentTable { get; set; }

    /// <summary>Gets the documents this sheet refers to.</summary>
    public List<ExcelExternalDocument> ExternalDocuments { get; } = [];


    /// <summary>
    /// Gets the per-row size hints of the recalculation dependency index (spec §8). Excel rebuilds the
    /// index on open; zeros are always valid.
    /// </summary>
    public List<ushort> RowIndex => _rowIndex ?? (Interlocked.CompareExchange(ref _rowIndex, ReadRowIndex(), null) ?? _rowIndex!);

    // Read from the file when first used: Excel ignores it, so most callers never do.
    private List<ushort>? _rowIndex;
    private byte[]? _rowIndexSource;
    private int _rowIndexOffset;
    private int _rowIndexCount;

    private List<ushort> ReadRowIndex()
    {
        var index = new List<ushort>(_rowIndexCount);
        for (int r = 0; r < _rowIndexCount; r++)
        {
            index.Add(BinaryPrimitives.ReadUInt16BigEndian(_rowIndexSource.AsSpan(_rowIndexOffset + 2 * r)));
        }

        return index;
    }

    /// <summary>Gets the cells.</summary>
    public ExcelCellGrid Cells { get; } = new();

    /// <summary>
    /// Gets whether the file's cell data holds each cell's record in the order of the cell table, from the section's
    /// start, with nothing between or after them (spec §9). Excel always saves it so, and its Open reads the records in
    /// that order without using their offsets, so Excel 1.00 to 1.5 and Excel 2.2 cannot open a file where this is
    /// false: one changed or damaged after Excel saved it. <see cref="Save(string)"/> always writes packed cell data.
    /// True for a document not read from a file.
    /// </summary>
    public bool IsCellDataPacked => Cells.SourceDataPacked;

    /// <summary>
    /// Gets the number of bytes of the file's cell data that no cell's record covers, which Excel never leaves
    /// (spec §9). 0 for a document not read from a file.
    /// </summary>
    public int UnusedCellDataLength => Cells.SourceUnusedData;

    /// <summary>Gets the defined names, in file order. Name tokens refer to them by 1-based index.</summary>
    public List<ExcelDefinedName> Names { get; } = [];

    /// <summary>Gets the saved windows.</summary>
    public List<ExcelWindow> Windows { get; } = [];

    /// <summary>Gets the column page breaks, as written in byte-sized chunks.</summary>
    public List<byte> ColumnPageBreaks { get; } = [];

    /// <summary>Gets the row page breaks.</summary>
    public List<ushort> RowPageBreaks { get; } = [];

    /// <summary>Gets or sets the print setup, or null if there is none.</summary>
    public ExcelPrintSetup? PrintSetup { get; set; }

    /// <summary>
    /// Creates a new, empty worksheet with the defaults Excel 1.03 writes and the built-in names of a language
    /// (spec §11).
    /// </summary>
    /// <param name="language">The language whose built-in names the document has, and whose System's country is its
    /// <see cref="SystemCode"/>; null for English on an American System.</param>
    public static ExcelDocument CreateWorksheet(ExcelLanguage? language = null) => Create(ExcelDocumentKind.Worksheet, language);

    /// <summary>
    /// Creates a new, empty macro sheet with the built-in names of a language.
    /// </summary>
    /// <param name="language">The language whose built-in names the document has, and whose System's country is its
    /// <see cref="SystemCode"/>; null for English on an American System.</param>
    public static ExcelDocument CreateMacroSheet(ExcelLanguage? language = null) => Create(ExcelDocumentKind.MacroSheet, language);

    private static ExcelDocument Create(ExcelDocumentKind kind, ExcelLanguage? language)
    {
        language ??= ExcelLanguage.English;

        // From Excel 1.01 a document carries the System's country, which Open compares with its own (spec §5).
        var document = new ExcelDocument(ExcelSheetState.CreateDefault()) { Kind = kind, SystemCode = language.International.Country };
        foreach (var name in language.BuiltInNames)
        {
            document.Names.Add(new ExcelDefinedName(name));
        }

        document.Windows.Add(ExcelWindow.CreateDefault(kind == ExcelDocumentKind.MacroSheet));
        return document;
    }

    /// <summary>
    /// Reads a file that is not an Excel document as Excel's Open does, picking the reader as Excel does (docs/Import.md):
    /// Multiplan for Finder type <c>MPBN</c>, SYLK for a file starting <c>ID</c>, Lotus 1-2-3 for one starting with a zero
    /// word, and text for anything else.
    /// </summary>
    /// <param name="data">The file's data fork.</param>
    /// <param name="finderType">The file's Finder type, such as <c>TEXT</c> or <c>MPBN</c>; null when not known.</param>
    /// <param name="options">The release to follow, the reference style and the clock; null for Excel 1.00's defaults.</param>
    /// <exception cref="ExcelFormatException">The reader refuses the file, or (Excel 1.5) it is an Excel 2.x file.</exception>
    public static ExcelDocument Import(ReadOnlySpan<byte> data, string? finderType = null, ExcelImportOptions? options = null)
        => Import(data, out _, finderType, options);

    /// <summary>
    /// Reads a file as <see cref="Import(ReadOnlySpan{byte}, string?, ExcelImportOptions?)"/> does, and gives the records
    /// Excel could not read (none for a text file).
    /// </summary>
    /// <exception cref="ExcelFormatException">The reader refuses the file, or (Excel 1.5) it is an Excel 2.x file.</exception>
    public static ExcelDocument Import(ReadOnlySpan<byte> data, out IReadOnlyList<ExcelImportError> errors, string? finderType = null,
        ExcelImportOptions? options = null)
    {
        options ??= ExcelImportOptions.Default;
        switch (ImportFormatOf(data, finderType, options.Version))
        {
            case ExcelImportFormat.Multiplan:
                return MacExcelReader.Import.MultiplanImporter.Read(data, options, out errors);
            case ExcelImportFormat.Sylk:
                return MacExcelReader.Import.SylkImporter.Read(data, options, out errors);
            case ExcelImportFormat.Wks:
                return MacExcelReader.Import.WksImporter.Read(data, options, out errors);
            case ExcelImportFormat.Text:
                errors = [];
                return MacExcelReader.Import.TextImporter.Read(data, options);
            default:
                throw new ExcelFormatException("Can't open normal PC Excel document - use SYLK format.");
        }
    }

    /// <summary>
    /// Gets the reader Excel's Open picks for a file that is not an Excel document (docs/Import.md):
    /// <see cref="ExcelImportFormat.Excel2"/> for a file Excel 1.5 refuses as an Excel 2.x file.
    /// </summary>
    public static ExcelImportFormat ImportFormatOf(ReadOnlySpan<byte> data, string? finderType = null, ExcelVersion version = ExcelVersion.Excel100)
    {
        if (finderType == MultiplanFinderType)
        {
            return ExcelImportFormat.Multiplan;
        }

        if (data.Length < 2)
        {
            return ExcelImportFormat.Text;
        }

        return (data[0], data[1]) switch
        {
            ((byte)'I', (byte)'D') => ExcelImportFormat.Sylk,
            (0, 0) => ExcelImportFormat.Wks,
            (Excel2BofHigh, 0) when version >= ExcelVersion.Excel150 => ExcelImportFormat.Excel2,
            _ => ExcelImportFormat.Text,
        };
    }

    /// <summary>The Finder type of a Multiplan document, which Open reads as one whatever it holds.</summary>
    public const string MultiplanFinderType = "MPBN";

    // An Excel 2.x file starts with its BOF record's type, 0x0009, little-endian.
    private const byte Excel2BofHigh = 0x09;

    /// <summary>
    /// Reads a text file as Excel's Open does (docs/Import.md, "Text"): fields separated by tabs, a row per line (CR, LF
    /// or CR LF), each field read as typing it into the cell would read it, so <c>=A1+1</c> is a formula, <c>5%</c> 0.05
    /// in the format 0% and <c>1/2/84</c> a date. A file whose formulas use a macro-only function opens as a macro sheet.
    /// </summary>
    /// <param name="data">The file's bytes, in Mac OS Roman.</param>
    /// <param name="options">The release to follow, the reference style and the clock; null for Excel 1.00's defaults.</param>
    public static ExcelDocument ImportText(ReadOnlySpan<byte> data, ExcelImportOptions? options = null)
        => MacExcelReader.Import.TextImporter.Read(data, options ?? ExcelImportOptions.Default);

    /// <summary>
    /// Reads a SYLK file as Excel 1.x's Open does (docs/Import.md, "SYLK"): its cells, formulas in R1C1 style, number
    /// formats, styles, column widths, names and settings, then works out every formula. A record Excel could not read
    /// is skipped, as Excel skips it after its "Can't read record" alert.
    /// </summary>
    /// <exception cref="ExcelFormatException">The file does not start with an ID record.</exception>
    public static ExcelDocument ImportSylk(ReadOnlySpan<byte> data, ExcelImportOptions? options = null) =>
        MacExcelReader.Import.SylkImporter.Read(data, options ?? ExcelImportOptions.Default, out _);

    /// <summary>
    /// Reads a SYLK file as <see cref="ImportSylk(ReadOnlySpan{byte}, ExcelImportOptions?)"/> does, and gives the records
    /// Excel could not read, which its "Can't read record" alert reports.
    /// </summary>
    /// <exception cref="ExcelFormatException">The file does not start with an ID record.</exception>
    public static ExcelDocument ImportSylk(ReadOnlySpan<byte> data, out IReadOnlyList<ExcelImportError> errors, ExcelImportOptions? options = null) =>
        MacExcelReader.Import.SylkImporter.Read(data, options ?? ExcelImportOptions.Default, out errors);

    /// <summary>
    /// Reads a Lotus 1-2-3 worksheet (WKS, WK1 or Symphony) as Excel 1.x's Open does (docs/Import.md, "WKS"): its cells,
    /// formats, protection, column widths and range names, its formulas translated into Excel's, then works out every
    /// formula. A formula Excel cannot translate keeps the value Lotus saved with it, as Excel keeps it after its "Can't
    /// read record" alert.
    /// </summary>
    /// <exception cref="ExcelFormatException">The file does not start with a BOF record, or a record's length is 32,768 or more.</exception>
    public static ExcelDocument ImportWks(ReadOnlySpan<byte> data, ExcelImportOptions? options = null) =>
        MacExcelReader.Import.WksImporter.Read(data, options ?? ExcelImportOptions.Default, out _);

    /// <summary>
    /// Reads a Lotus 1-2-3 worksheet as <see cref="ImportWks(ReadOnlySpan{byte}, ExcelImportOptions?)"/> does, and gives
    /// the records Excel could not read: <see cref="ExcelImportError.Line"/> is then the record's number, from 1.
    /// </summary>
    /// <exception cref="ExcelFormatException">The file does not start with a BOF record, or a record's length is 32,768 or more.</exception>
    public static ExcelDocument ImportWks(ReadOnlySpan<byte> data, out IReadOnlyList<ExcelImportError> errors, ExcelImportOptions? options = null) =>
        MacExcelReader.Import.WksImporter.Read(data, options ?? ExcelImportOptions.Default, out errors);

    /// <summary>
    /// Reads a Multiplan document (Finder type MPBN) as Excel 1.x's Open does (docs/Import.md, "Multiplan"): its cells,
    /// formats, column widths, names, external copies and settings, its formulas translated into Excel's, then works out
    /// every formula. A formula Excel cannot translate leaves its cell blank but for its format, as Excel leaves it after
    /// its "Can't read record" alert.
    /// </summary>
    /// <exception cref="ExcelFormatException">The file has neither of Multiplan's magic words, ends before its blocks do,
    /// or defines a name Excel cannot.</exception>
    public static ExcelDocument ImportMultiplan(ReadOnlySpan<byte> data, ExcelImportOptions? options = null) =>
        MacExcelReader.Import.MultiplanImporter.Read(data, options ?? ExcelImportOptions.Default, out _);

    /// <summary>
    /// Reads a Multiplan document as <see cref="ImportMultiplan(ReadOnlySpan{byte}, ExcelImportOptions?)"/> does, and gives
    /// the formulas and external copies Excel could not read: <see cref="ExcelImportError.Line"/> is then 0, and an
    /// external copy names no cell.
    /// </summary>
    /// <exception cref="ExcelFormatException">The file has neither of Multiplan's magic words, ends before its blocks do,
    /// or defines a name Excel cannot.</exception>
    public static ExcelDocument ImportMultiplan(ReadOnlySpan<byte> data, out IReadOnlyList<ExcelImportError> errors, ExcelImportOptions? options = null) =>
        MacExcelReader.Import.MultiplanImporter.Read(data, options ?? ExcelImportOptions.Default, out errors);

    /// <summary>
    /// Reads a document from a file.
    /// </summary>
    public static ExcelDocument Load(string path) => ReadOwned(File.ReadAllBytes(path));

    /// <summary>
    /// Loads a document from a file (its data fork) asynchronously.
    /// </summary>
    public static async Task<ExcelDocument> LoadAsync(string path, CancellationToken cancellationToken = default)
        => ReadOwned(await File.ReadAllBytesAsync(path, cancellationToken).ConfigureAwait(false));

    /// <summary>
    /// Reads a document from a stream asynchronously, from its current position to its end.
    /// </summary>
    public static async Task<ExcelDocument> ReadAsync(Stream stream, CancellationToken cancellationToken = default)
        => ReadOwned(await StreamBytes.ReadToEndAsync(stream, cancellationToken).ConfigureAwait(false));

    /// <summary>
    /// Reads a document from a stream, from its current position to its end.
    /// </summary>
    public static ExcelDocument Read(Stream stream) => ReadOwned(StreamBytes.ReadToEnd(stream));

    /// <summary>
    /// Reads a document from its bytes (the data fork of the Macintosh file). The bytes are copied, so
    /// the caller may reuse the array.
    /// </summary>
    /// <remarks>
    /// Text and formula cells are decoded on first access, so a malformed record surfaces as an
    /// <see cref="ExcelFormatException"/> from the cell rather than from this method.
    /// </remarks>
    public static ExcelDocument Read(byte[] data) => Read(data, copyData: true);

    /// <summary>
    /// Reads a document from its bytes, optionally without copying them.
    /// </summary>
    /// <param name="data">The file's data fork.</param>
    /// <param name="copyData">
    /// True to copy the bytes first. Pass false to avoid the copy when the caller hands the array over:
    /// the document reads cells from it lazily, so it must not be modified afterwards.
    /// </param>
    public static ExcelDocument Read(byte[] data, bool copyData)
    {
        ArgumentNullException.ThrowIfNull(data);
        return ReadOwned(copyData ? data.AsSpan().ToArray() : data);
    }

    /// <summary>
    /// Reads a document from bytes. The bytes are copied.
    /// </summary>
    public static ExcelDocument Read(ReadOnlySpan<byte> data) => ReadOwned(data.ToArray());

    private static ExcelDocument ReadOwned(byte[] data)
    {
        var document = ReadHeader(data);
        document._sourceLength = data.Length;
        return document;
    }

    private static ExcelDocument ReadHeader(byte[] data)
    {
        var reader = new BigEndianReader(data);
        if (data.Length < 24 || reader.ReadUInt16() != Magic)
        {
            throw new ExcelFormatException("Not an Excel 1.x worksheet or macro sheet (bad magic number).");
        }

        ushort version = reader.ReadUInt16();
        if (version is not ((ushort)ExcelFormatVersion.Version17 or (ushort)ExcelFormatVersion.Version18))
        {
            throw new ExcelFormatException($"Unsupported format version {version}; expected 17 or 18.");
        }

        ushort signature = reader.ReadUInt16();
        var headerReserved = reader.ReadMemory(6);
        // Excel's Open reads neither the segment count nor the segment table (spec §4), and opens a file with junk in
        // them; it uses the segments only to link to a closed document. Keep the two segments the table describes when
        // it describes them, and two empty ones otherwise.
        reader.ReadUInt16();
        var segmentInfo = new (int Length, int Offset)[2];
        for (int i = 0; i < segmentInfo.Length; i++)
        {
            segmentInfo[i] = (reader.ReadUInt16(), reader.ReadUInt16());
        }

        // Like Excel's Open, take the data offset from header word 22.
        int dataOffset = reader.ReadUInt16();
        reader.Position = dataOffset;
        ushort functionCount = reader.ReadUInt16();
        var document = new ExcelDocument(ExcelSheetState.Over(reader.ReadMemory(ExcelSheetState.Size)))
        {
            Signature = signature,
            Version = (ExcelFormatVersion)version,
            HeaderReserved = headerReserved,
            FunctionCount = functionCount,
            Kind = reader.ReadByte() switch
            {
                (byte)ExcelDocumentKind.Worksheet => ExcelDocumentKind.Worksheet,
                (byte)ExcelDocumentKind.MacroSheet => ExcelDocumentKind.MacroSheet,
                var kind => throw new ExcelFormatException($"Unknown document kind 0x{kind:X2}; expected 0x10 (worksheet) or 0x40 (macro sheet)."),
            },
        };

        bool segmentsInFile = segmentInfo.All(s => s.Offset >= 0 && s.Offset + s.Length <= dataOffset);
        if (segmentsInFile)
        {
            document.CodeSegment1 = data.AsMemory(segmentInfo[0].Offset, segmentInfo[0].Length);
            document.CodeSegment2 = data.AsMemory(segmentInfo[1].Offset, segmentInfo[1].Length);
        }

        var table = new int[8];
        for (int i = 0; i < table.Length; i++)
        {
            uint position = reader.ReadUInt32();
            table[i] = (int)((position >> 16) * 512 + (position & 0xFFFF));
        }

        document._extraHeader = reader.ReadBytes(reader.ReadUInt16());
        int rows = document.State.RowCount;
        int columns = document.State.ColumnCountInTable;

        // Like Excel's Open, read the sections one after another rather than trusting the section table (spec §5):
        // a file with junk in the table opens in Excel. Only the end of the cell data needs the table, or failing
        // that a pass over the cell table.
        document.ReadNumberFormats(reader);
        document.ReadExternalDocuments(reader, rows);
        int cellTable = reader.Position;
        long cellTableEnd = cellTable + (long)rows * columns * CellWords.EntrySize;
        if (cellTableEnd > data.Length)
        {
            throw new ExcelFormatException("The cell table runs past the end of the file.");
        }

        reader.Position = (int)cellTableEnd;

        // Section 3: for each external document, the names used from it, ending with a zero byte.
        foreach (var external in document.ExternalDocuments)
        {
            for (byte length; (length = reader.ReadByte()) != 0;)
            {
                external.Names.Add(MacText.GetString(reader.ReadSpan(length)));
            }

            external.MarkNamesRead();
        }

        document.ReadNames(reader);
        int cellData = reader.Position;
        document.Cells.AttachSource(data, cellTable, cellData, rows, columns);
        // The section table says where the windows start, which saves measuring the cell data. Excel does not read it,
        // so a file whose table is out of step still opens in Excel (`Extra Header Long`, spec §5): when the windows
        // do not read where the table says, measure the cell data and read them from its end.
        bool fromTable = table[6] >= cellData && table[6] <= table[7] && table[7] <= data.Length;
        reader.Position = fromTable ? table[6] : MeasureCellData(data, cellTable, cellData, rows, columns);
        int cellDataEnd = reader.Position;
        try
        {
            document.ReadWindows(reader);
        }
        catch (ExcelFormatException) when (fromTable)
        {
            document.Windows.Clear();
            reader.Position = cellDataEnd = MeasureCellData(data, cellTable, cellData, rows, columns);
            document.ReadWindows(reader);
        }

        document.Cells.SetSourceDataEnd(cellDataEnd);
        var printSettings = reader;
        if (document.ExtraHeader.Length == 0)
        {
            for (int i = ExcelFunctions.Count; i < document.FunctionCount; i++)
            {
                document.ExtraFunctionNames.Add(printSettings.ReadPascalString());
            }
        }

        document.ReadPrintSettings(printSettings);
        return document;
    }

    // The end of the cell data: the furthest end of any cell's record (spec §9, §12).
    private static int MeasureCellData(byte[] data, int cellTable, int cellData, int rows, int columns)
    {
        int end = cellData;
        for (int i = 0; i < rows * columns; i++)
        {
            var entry = data.AsSpan(cellTable + i * CellWords.EntrySize);
            ushort word0 = BinaryPrimitives.ReadUInt16BigEndian(entry);
            ushort word1 = BinaryPrimitives.ReadUInt16BigEndian(entry.Slice(2));
            var type = CellWords.Type(word1);
            if (!ExcelCellGrid.HasCellData(type))
            {
                continue;
            }

            int offset = cellData + (word0 << 4) + (word1 >> 12);
            if (offset >= data.Length)
            {
                throw new ExcelFormatException("A cell's data lies outside the file.");
            }

            end = Math.Max(end, offset + ExcelFormula.MeasureCellData(type, data.AsSpan(offset)));
        }

        return end;
    }

    private void ReadNumberFormats(BigEndianReader reader)
    {
        BuiltInFormatCount = reader.ReadByte();
        int count = reader.ReadByte();
        for (int i = 0; i < count; i++)
        {
            // Version 17: three section offsets, three lengths and a flag. Version 18 (Excel 1.5) adds a fourth
            // section, for text, so four offsets and four lengths (spec §7).
            int sections = Version >= ExcelFormatVersion.Version18 ? 4 : 3;
            var descriptor = reader.ReadBytes(2 * sections + 1);
            int bodyLength = 0;
            for (int s = 0; s < sections; s++)
            {
                bodyLength = Math.Max(bodyLength, descriptor[s] + descriptor[sections + s]);
            }

            NumberFormats.Add(new ExcelNumberFormat(descriptor, reader.ReadBytes(bodyLength)));
        }
    }

    private void ReadExternalDocuments(BigEndianReader reader, int rows)
    {
        ushort tableSize = reader.ReadUInt16();
        HasExternalDocumentTable = tableSize != 0;
        if (HasExternalDocumentTable)
        {
            int count = reader.ReadUInt16();
            for (int i = 0; i < count; i++)
            {
                var reserved = reader.ReadMemory(6);
                ExternalDocuments.Add(new ExcelExternalDocument(reader.ReadPascalString()) { Reserved = reserved });
            }
        }

        _rowIndexSource = reader.Data;
        _rowIndexOffset = reader.Position;
        _rowIndexCount = rows;
        reader.Skip(2 * rows);
    }

    private void ReadNames(BigEndianReader reader)
    {
        for (byte length; (length = reader.ReadByte()) != 0;)
        {
            Names.Add(ExcelDefinedName.Read(reader, length));
        }

        _namesAsRead = [.. Names];
        foreach (var name in Names)
        {
            name.MarkUnchanged();
        }

        // After the terminator: the data of every array constant in the definitions, name by name.
        var data = reader.Data.AsSpan(reader.Position);
        int position = 0;
        foreach (var name in Names)
        {
            var blocks = FormulaTokens.ReadConsecutiveArrayBlocks(name.Definition.Span, data, ref position);
            if (blocks.Count > 0)
            {
                name.AddArrayConstants(blocks);
            }
        }

        reader.Position += position;
    }

    private void ReadWindows(BigEndianReader reader)
    {
        for (byte marker; (marker = reader.ReadByte()) != 0;)
        {
            if (marker != 0xFF)
            {
                throw new ExcelFormatException($"Unexpected window marker 0x{marker:X2}.");
            }

            Windows.Add(ExcelWindow.Read(reader, Version >= ExcelFormatVersion.Version18 ? ExcelWindow.Version18StateSize : ExcelWindow.StateSize));
        }
    }

    private void ReadPrintSettings(BigEndianReader reader)
    {
        for (byte count; (count = reader.ReadByte()) != 0;)
        {
            for (int i = 0; i < count; i++)
            {
                ColumnPageBreaks.Add(reader.ReadByte());
            }
        }

        for (byte count; (count = reader.ReadByte()) != 0;)
        {
            for (int i = 0; i < count; i++)
            {
                RowPageBreaks.Add(reader.ReadUInt16());
            }
        }

        if (reader.ReadByte() != 0)
        {
            PrintSetup = new ExcelPrintSetup(reader.ReadBytes(ExcelPrintSetup.RecordSize))
            {
                Header = ReadOptionalString(reader),
                Footer = ReadOptionalString(reader),
                PrinterMessage = ReadOptionalString(reader),
            };
        }
    }

    private static string? ReadOptionalString(BigEndianReader reader)
    {
        var bytes = reader.ReadPascalSpan();
        return bytes.IsEmpty ? null : MacText.GetString(bytes);
    }

    /// <summary>
    /// Writes the document to a file (the data fork). Set the Finder type to XLBN for a worksheet or
    /// XLPG for a macro sheet, and the creator to XCEL.
    /// </summary>
    public void Save(string path)
    {
        using var stream = File.Create(path);
        Write(stream);
    }

    /// <summary>
    /// Writes the document to a file (the data fork) asynchronously.
    /// </summary>
    public async Task SaveAsync(string path, CancellationToken cancellationToken = default)
    {
        var stream = File.Create(path);
        await using (stream.ConfigureAwait(false))
        {
            await WriteAsync(stream, cancellationToken).ConfigureAwait(false);
        }
    }

    /// <summary>
    /// Writes the document to a stream asynchronously.
    /// </summary>
    public async Task WriteAsync(Stream stream, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(stream);
        using var writer = Serialize(pooled: true);
        await stream.WriteAsync(writer.WrittenMemory, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Protects the document, as Protect Document does: locked cells cannot be changed and hidden formulas are not
    /// shown. A password, if given, is stored as Excel's hash (spec §6.2) and must be given to unprotect it.
    /// </summary>
    public void Protect(string? password = null)
    {
        State.IsProtected = true;
        State.PasswordHash = string.IsNullOrEmpty(password) ? (ushort)0 : ExcelPassword.Hash(password);
    }

    /// <summary>
    /// Unprotects the document, as Unprotect Document does, if <paramref name="password"/> matches the stored hash
    /// (or there is none).
    /// </summary>
    /// <returns>False, leaving the document protected, if the password is wrong.</returns>
    public bool Unprotect(string? password = null)
    {
        ushort hash = string.IsNullOrEmpty(password) ? (ushort)0 : ExcelPassword.Hash(password);
        if (State.PasswordHash != 0 && hash != State.PasswordHash)
        {
            return false;
        }

        State.IsProtected = false;
        State.PasswordHash = 0;
        return true;
    }

    /// <summary>
    /// Writes the document to a stream.
    /// </summary>
    public void Write(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        using var writer = Serialize(pooled: true);
        stream.Write(writer.WrittenSpan);
    }

    /// <summary>
    /// Writes the document as SYLK, the text interchange format, byte for byte as Excel 1.00's Save As does with
    /// the SYLK type (docs/Sylk.md): Mac OS Roman text with carriage returns, formulas in R1C1 style, and
    /// characters outside printable ASCII escaped. Give the file Finder type <c>TEXT</c>.
    /// </summary>
    /// <remarks>Like <see cref="Save(string)"/>, this first sets the grid size from the cells (spec §6.1).</remarks>
    /// <param name="output">Where to write.</param>
    /// <param name="version">
    /// The release whose export to match. Excel 1.00 to 1.06 (the default) write the same; Excel 1.5 writes format
    /// text with every literal escaped, a whole format record for every cell, and the gridline colour.
    /// </param>
    public void ExportSylk(IBufferWriter<byte> output, ExcelVersion version = ExcelVersion.Excel100)
    {
        ArgumentNullException.ThrowIfNull(output);
        using var writer = new SylkWriter(this, output, version);
        writer.Write();
    }

    /// <summary>
    /// Writes the document as text, byte for byte as Excel 1.00's Save As does with the Text type (docs/Text.md): every
    /// row and column of the grid but its margin (spec §6.1), each cell's value as it is displayed in its column (as
    /// <see cref="ExcelValueFormatter.FormatCell(ExcelCell, ExcelDocument, int, ExcelVersion, ExcelLanguage?)"/> gives it: General cut
    /// to fit, a row of <c>#</c> for a number too wide), or, when the front window shows
    /// formulas, what the cell shows there (<see cref="ExcelValueFormatter.FormatFormulaView(ExcelCellRef, ExcelDocument, ExcelVersion, ExcelLanguage?)"/>), in quotes with its quotes
    /// doubled when it holds a quote or a comma, the cells of a row separated by tabs and the rows by carriage returns
    /// with none after the last, in Mac OS Roman. Give the file Finder type <c>TEXT</c>.
    /// </summary>
    /// <remarks>Like <see cref="Save(string)"/>, this first sets the grid size from the cells (spec §6.1).</remarks>
    public void ExportText(IBufferWriter<byte> output) => ExportText(output, ExcelVersion.Excel100);

    /// <summary>
    /// Writes the document as text as <see cref="ExportText(IBufferWriter{byte})"/> does, as the release given writes
    /// it: with formulas shown, Excel 1.03 and later write a number in a date or time format as
    /// <see cref="ExcelValueFormatter.FormatEntry"/> gives it (<c>1/2/1984</c>, where 1.00 writes <c>29221</c>).
    /// </summary>
    /// <param name="output">Where to write the text.</param>
    /// <param name="version">The release whose Save As to follow.</param>
    /// <param name="language">
    /// The language values and formulas are written in: the French 1.01 writes <c>VRAI</c>, <c>#VALEUR!</c> and
    /// <c>=SOMME(L1C1:L2C1)</c>. Null, the default, for the release's own (<see cref="ExcelLanguage.For"/>).
    /// </param>
    public void ExportText(IBufferWriter<byte> output, ExcelVersion version, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(output);
        language ??= ExcelLanguage.For(version);
        UpdateExtent();
        // The rows and columns Excel uses, the grid's margin left out (spec §6.1).
        int lastRow = State.GridRows - 1, lastColumn = State.GridColumns - 1;
        // With the front window showing formulas, each cell is what it shows there (docs/Text.md).
        bool formulas = Windows.Count > 0 ? Windows[0].DisplayFormulas : Kind == ExcelDocumentKind.MacroSheet;
        Span<byte> one = stackalloc byte[1];
        for (int row = 0; row <= lastRow; row++)
        {
            if (row > 0)
            {
                one[0] = (byte)'\r';
                output.Write(one);
            }

            for (int column = 0; column <= lastColumn; column++)
            {
                if (column > 0)
                {
                    one[0] = (byte)'\t';
                    output.Write(one);
                }

                // Each cell as it is displayed in its column: General cut to fit, ## for what does not fit (`Text Width`).
                if (Cells.Find(row, column) is { HasValue: true } cell)
                {
                    WriteTextField(output, formulas ? FormulaViewText(row, column, version, language) : ExcelValueFormatter.FormatCell(cell, this, column, version, language), language.ListSeparator);
                }
            }
        }
    }

    // A cell's text in Mac OS Roman, in quotes with its quotes doubled where it holds a quote or the list separator, a
    // comma but on a System with its own (from Excel 1.01: `Intl Probe`, where a semicolon is quoted and a comma not).
    private static void WriteTextField(IBufferWriter<byte> output, ReadOnlySpan<char> text, char listSeparator)
    {
        if (text.IndexOfAny('"', listSeparator) < 0)
        {
            output.Advance(MacText.GetBytes(text, output.GetSpan(text.Length)));
            return;
        }

        var bytes = output.GetSpan(2 * text.Length + 2);
        int written = 0;
        bytes[written++] = (byte)'"';
        foreach (char c in text)
        {
            if (c == '"')
            {
                bytes[written++] = (byte)'"';
            }

            written += MacText.GetBytes([c], bytes[written..]);
        }

        bytes[written++] = (byte)'"';
        output.Advance(written);
    }

    private string FormulaViewText(int row, int column, ExcelVersion version, ExcelLanguage language)
    {
        Cells.GetWords(row, column, out ushort word0, out ushort word1, out ushort word2);
        return ExcelValueFormatter.FormatFormulaView(new ExcelCellRef(Cells, row, column, word0, word1, word2), this, version, language);
    }

    /// <summary>
    /// Writes the document as a Lotus 1-2-3 release 1A worksheet, byte for byte as Excel 1.00's Save As does with
    /// the WKS type (docs/Wks.md): the grid but its margin, column widths, the names Lotus can hold, and each formula
    /// Lotus can express translated, any other as its value. Give the file Finder type <c>LWKS</c>.
    /// </summary>
    /// <remarks>Like <see cref="Save(string)"/>, this first sets the grid size from the cells (spec §6.1).</remarks>
    /// <returns>
    /// False when something could not be written as it is, where Excel warns: a formula written as its value, a label
    /// cut to 240 characters, or a name left out.
    /// </returns>
    public bool ExportWks(IBufferWriter<byte> output) => ExportWks(output, ExcelVersion.Excel100);

    /// <summary>
    /// Writes the document as a Lotus 1-2-3 worksheet as <see cref="ExportWks(IBufferWriter{byte})"/> does, as the
    /// release given writes it (docs/Wks.md, "Excel 1.5"), its query range from the database and criteria built-in
    /// names of the language (<c>Base_de_données</c> and <c>Critères</c> in French); null for the release's own.
    /// </summary>
    /// <returns>False when something could not be written as it is.</returns>
    public bool ExportWks(IBufferWriter<byte> output, ExcelVersion version, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(output);
        var writer = new WksWriter(this, output, version, language ?? ExcelLanguage.For(version));
        writer.Write();
        return writer.Complete;
    }

    /// <summary>
    /// Writes the document as SYLK to a stream (see <see cref="ExportSylk(IBufferWriter{byte}, ExcelVersion)"/>).
    /// </summary>
    public void ExportSylk(Stream stream, ExcelVersion version = ExcelVersion.Excel100)
    {
        ArgumentNullException.ThrowIfNull(stream);
        using var buffer = new StreamBufferWriter(stream);
        ExportSylk(buffer, version);
        buffer.Flush();
    }

    /// <summary>
    /// Writes the document as SYLK to a file (see <see cref="ExportSylk(IBufferWriter{byte}, ExcelVersion)"/>).
    /// </summary>
    public void ExportSylk(string path, ExcelVersion version = ExcelVersion.Excel100)
    {
        using var stream = File.Create(path);
        ExportSylk(stream, version);
    }

    /// <summary>
    /// Writes the document as SYLK to a stream asynchronously (see <see cref="ExportSylk(IBufferWriter{byte}, ExcelVersion)"/>).
    /// </summary>
    public async Task ExportSylkAsync(Stream stream, ExcelVersion version = ExcelVersion.Excel100, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(stream);

        // Written a row at a time into one small buffer, which goes to the stream whenever it fills, so the export is
        // never held whole.
        const int flushAt = 16384;
        var buffer = new ArrayBufferWriter<byte>(flushAt + 4096);
        using var writer = new SylkWriter(this, buffer, version);
        int rows = writer.WriteStart();
        for (int row = 0; row < rows; row++)
        {
            if (buffer.WrittenCount >= flushAt)
            {
                await stream.WriteAsync(buffer.WrittenMemory, cancellationToken).ConfigureAwait(false);
                buffer.ResetWrittenCount();
            }

            writer.WriteRow(row);
        }

        writer.WriteEnd();
        await stream.WriteAsync(buffer.WrittenMemory, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>The Finder type of a worksheet.</summary>
    public const string WorksheetFinderType = "XLBN";

    /// <summary>The Finder type of a macro sheet.</summary>
    public const string MacroSheetFinderType = "XLPG";

    /// <summary>The Finder creator of Excel's documents, which makes the Finder open them in Excel.</summary>
    public const string FinderCreator = "XCEL";

    /// <summary>
    /// Gets the Finder file type for this document: <see cref="MacroSheetFinderType"/> for a macro sheet, otherwise
    /// <see cref="WorksheetFinderType"/>.
    /// </summary>
    public string FinderType => Kind == ExcelDocumentKind.MacroSheet ? MacroSheetFinderType : WorksheetFinderType;

    /// <summary>
    /// Makes a table (spec §12.6) of a range of cells, as the TABLE command does with the range below and right of the
    /// selection's first row and column: each cell is worked out with its row's value (from the column left of the range)
    /// in <paramref name="columnInput"/> and its column's value (from the row above) in <paramref name="rowInput"/>. The
    /// top-left cell holds the table's record; the bytes Excel leaves over from memory are written as 0, and the list
    /// pointers as 0 and <c>FF FF</c>, as a table saved after Open has them (spec §12.6).
    /// </summary>
    /// <exception cref="ArgumentException">Neither input is given, or one is outside the sheet.</exception>
    public void SetTable(ExcelRange range, ExcelCellAddress? rowInput, ExcelCellAddress? columnInput)
    {
        range.Validate(nameof(range));
        if (rowInput is null && columnInput is null)
        {
            throw new ArgumentException("A table needs a row input, a column input or both.", nameof(rowInput));
        }

        ValidateInput(rowInput, nameof(rowInput));
        ValidateInput(columnInput, nameof(columnInput));

        // The first input is the row input when there is one; byte 14 says which and whether there is a second.
        var first = rowInput ?? columnInput!.Value;
        var second = rowInput is not null ? columnInput : null;
        var anchor = new byte[3 + TableRecordSize];
        BinaryPrimitives.WriteUInt16BigEndian(anchor, FormulaTokens.SharedAnchorMarker);
        var record = anchor.AsSpan(3);
        BinaryPrimitives.WriteUInt16BigEndian(record, (ushort)range.FirstRow);
        BinaryPrimitives.WriteUInt16BigEndian(record[2..], (ushort)range.LastRow);
        record[4] = (byte)range.FirstColumn;
        record[5] = (byte)range.LastColumn;
        record[9] = (byte)first.Column;
        BinaryPrimitives.WriteUInt16BigEndian(record[10..], (ushort)(first.Row << TableInputRowShift));
        BinaryPrimitives.WriteUInt16BigEndian(record[12..], 0xFFFF);
        record[14] = (byte)((second is not null ? TableHasSecondInput : 0) | (rowInput is not null ? TableFirstIsRowInput : 0));
        if (second is { } column)
        {
            record[15] = (byte)column.Column;
            BinaryPrimitives.WriteUInt16BigEndian(record[16..], (ushort)(column.Row << TableInputRowShift));
        }

        for (int row = range.FirstRow; row <= range.LastRow; row++)
        {
            for (int c = range.FirstColumn; c <= range.LastColumn; c++)
            {
                byte[] trailer = row == range.FirstRow && c == range.FirstColumn
                    ? anchor
                    : [(byte)(range.FirstRow >> 8), (byte)range.FirstRow, (byte)range.FirstColumn];
                var formula = new ExcelFormula([0x02, 0, 0, 0], trailer);
                formula.SetResult(0);
                Cells[row, c].SetFormula(formula);
            }
        }
    }

    private static void ValidateInput(ExcelCellAddress? input, string parameterName)
    {
        if (input is { } cell && ((uint)cell.Row >= ExcelCellGrid.MaxRows || (uint)cell.Column >= ExcelCellGrid.MaxColumns))
        {
            throw new ArgumentException($"The input cell {cell} is not a cell of the sheet.", parameterName);
        }
    }

    // A table's in-memory record (spec §12.6): its size, where an input's row sits in its word, and byte 14's flags.
    private const int TableRecordSize = 18, TableInputRowShift = 2;
    private const byte TableHasSecondInput = 0x80, TableFirstIsRowInput = 0x40;

    /// <summary>
    /// Enters an array formula, such as <c>=TREND(B1:B5)</c>, into a range of cells (spec §12.6). The top-left cell
    /// holds the shared formula; the other cells refer to it. Braces around the text are optional.
    /// </summary>
    /// <exception cref="ExcelFormulaSyntaxException">The text is not a valid formula.</exception>
    /// <param name="range">The cells the array formula fills.</param>
    /// <param name="text">The formula's text, with or without its braces.</param>
    /// <param name="version">The release whose functions and encoding to use.</param>
    /// <param name="language">The language the text is in; null for the release's own (<see cref="ExcelLanguage.For"/>).</param>
    public void SetArrayFormula(ExcelRange range, string text, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
        => SetArrayFormula(range, text, version, addExternalDocuments: false, language);

    // Enters an array formula, adding the other documents and their names it refers to, as an import's links do.
    internal void SetArrayFormula(ExcelRange range, string text, ExcelVersion version, bool addExternalDocuments, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        range.Validate(nameof(range));

        text = text.Trim();
        if (text.StartsWith('{') && text.EndsWith('}'))
        {
            text = text[1..^1];
        }

        var (expression, fixups) = ExcelFormulaParser.ParseArrayFormula(text, this, version, addExternalDocuments, language);

        // Anchor trailer: 0x4000 and 0, a 10-byte header (range, three unused bytes, expression length), the
        // shared expression and its fix-ups.
        var anchor = new byte[13 + expression.Length + fixups.Length];
        BinaryPrimitives.WriteUInt16BigEndian(anchor, FormulaTokens.SharedAnchorMarker);
        BinaryPrimitives.WriteUInt16BigEndian(anchor.AsSpan(3), (ushort)range.FirstRow);
        BinaryPrimitives.WriteUInt16BigEndian(anchor.AsSpan(5), (ushort)range.LastRow);
        anchor[7] = (byte)range.FirstColumn;
        anchor[8] = (byte)range.LastColumn;
        anchor[12] = (byte)expression.Length;
        expression.CopyTo(anchor, 13);
        fixups.CopyTo(anchor, 13 + expression.Length);

        for (int row = range.FirstRow; row <= range.LastRow; row++)
        {
            for (int column = range.FirstColumn; column <= range.LastColumn; column++)
            {
                byte[] trailer = row == range.FirstRow && column == range.FirstColumn
                    ? anchor
                    : [(byte)(range.FirstRow >> 8), (byte)range.FirstRow, (byte)range.FirstColumn];
                var formula = new ExcelFormula([0x01, 0, 0, 0], trailer);
                formula.SetResult(0);
                Cells[row, column].SetFormula(formula);
            }
        }
    }

    /// <summary>
    /// Grows the cells in use (spec §6.1) to take in each area, with the blank margin after them, as Excel's grid-sizing
    /// does for the format commands and Excel 1.00–1.04's unions in macros: an area running to the last row adds no rows
    /// and one running to the last column no columns. Returns the rows and columns now in use.
    /// </summary>
    internal (int Rows, int Columns) GrowCellsInUse(ReadOnlySpan<ExcelRange> ranges)
    {
        UpdateExtent();
        int rows = State.GridRows, columns = State.GridColumns;
        foreach (var range in ranges)
        {
            rows = Math.Max(rows, range.LastRow == ExcelCellGrid.MaxRows - 1 ? range.FirstRow : range.LastRow + 1);
            columns = Math.Max(columns, range.LastColumn == ExcelCellGrid.MaxColumns - 1 ? range.FirstColumn : range.LastColumn + 1);
        }

        GrowTable(rows + 1, columns + 1);
        return (rows, columns);
    }

    /// <summary>
    /// Grows the cells in use to take in a range a command enters or pastes cells in, with the blank margin after it.
    /// </summary>
    internal void TakeIn(ExcelRange range) => GrowTable(range.LastRow + 2, range.LastColumn + 2);

    /// <summary>
    /// Grows a worksheet's cells in use to take in the cells a formula typed in a cell refers to (spec §6.1), unless they
    /// would not fit in memory. A macro sheet's do not grow, nor a table in the count form.
    /// </summary>
    internal void TakeInReferences(ExcelCellAddress cell)
    {
        int rows = Cells.RowCount, columns = Cells.ColumnCount;
        if (Kind != ExcelDocumentKind.Worksheet || State.HoldsCountForm(rows, columns))
        {
            return;
        }

        var extent = new ExtentVisitor();
        VisitReferences(cell.Row, cell.Column, [], ref extent);
        rows = Math.Max(rows, Math.Min(extent.Rows + 1, ExcelCellGrid.MaxRows + 1));
        columns = Math.Max(columns, Math.Min(extent.Columns + 1, ExcelCellGrid.MaxColumns + 1));
        if (TableFits(rows, columns))
        {
            GrowTable(rows, columns);
        }
    }

    // Grows the table to at least a size as Excel does while a sheet is open: each row it adds takes the formats of the
    // last row and each column those of the last column (`Grow Formats`, `Grow Styles`).
    private void GrowTable(int rows, int columns)
    {
        int oldRows = Cells.RowCount, oldColumns = Cells.ColumnCount;
        if (rows <= oldRows && columns <= oldColumns)
        {
            return;
        }

        // A last row or column that holds something has a blank margin to come after it, so it gives no formats.
        bool countForm = State.HoldsCountForm(oldRows, oldColumns);
        bool copiesRow = oldRows > 0 && (countForm || IsBlankRow(oldRows - 1, oldColumns));
        bool copiesColumn = oldColumns > 0 && (countForm || IsBlankColumn(oldColumns - 1, oldRows));
        rows = Math.Max(rows, oldRows);
        columns = Math.Max(columns, oldColumns);
        Cells.Grow(rows, columns);
        if (copiesRow)
        {
            for (int column = 0; column < oldColumns; column++)
            {
                if (Cells.Find(oldRows - 1, column) is { HasFormats: true } last)
                {
                    for (int row = oldRows; row < rows; row++)
                    {
                        Cells.GetCellPastSheet(row, column).CopyFormatsFrom(last);
                    }
                }
            }
        }

        if (copiesColumn)
        {
            for (int row = 0; row < rows; row++)
            {
                if (Cells.Find(row, oldColumns - 1) is { HasFormats: true } last)
                {
                    for (int column = oldColumns; column < columns; column++)
                    {
                        Cells.GetCellPastSheet(row, column).CopyFormatsFrom(last);
                    }
                }
            }
        }
    }

    /// <summary>
    /// Sets the grid-size words (spec §6.1) from the cells, as Save and the SYLK export need them.
    /// </summary>
    internal void UpdateExtent()
    {
        // Cells untouched since reading keep the table Excel saved them in, whatever size the rules below would give
        // (Excel 1.5 saved `Functions 1.5 Edges` without the column a CELL formula refers to).
        if (Cells.IsUntouched)
        {
            return;
        }

        int rows = Cells.ColumnCount == 0 ? 0 : Cells.RowCount;
        int columns = rows == 0 ? 0 : Cells.ColumnCount;

        // Excel uses rows 0 to word 0x014 - 1 and columns 0 to word 0x274 - 1. In the usual last-index form (word
        // 0x020 = 1) that leaves the table's last row and column as a margin: values there are not drawn, cells
        // in the last column load over one another, a one-row table hangs Excel 1.03, and it can drop rows from
        // the end of the sheet. Every sheet Excel saves in that form has no values in its margin, so keep a blank
        // row and column after the last one in use. A table read in the count form is kept as it is.
        if (rows > 0 && !State.HoldsCountForm(rows, columns))
        {
            // Excel keeps the margin even after the sheet's last row or column: a value in row 16384 makes a
            // 16385-row table, and one in column IV a 257-column table.
            bool padRow = rows <= ExcelCellGrid.MaxRows && !IsBlankRow(rows - 1, columns);
            bool padColumn = columns <= ExcelCellGrid.MaxColumns && !IsBlankColumn(columns - 1, rows);
            if (padRow || padColumn)
            {
                rows += padRow ? 1 : 0;
                columns += padColumn ? 1 : 0;
                Cells.Grow(rows, columns);
            }
        }

        // A worksheet's table also covers every cell a formula refers to, with the margin after it, as Open grows it
        // (spec §6.1): =D20 makes a 21 × 5 table. An area that runs to the sheet's last row does not count for rows
        // (C:D, B2:B16384), one that runs to the last column not for columns, and other documents' cells not at all;
        // a name a formula uses counts with the cells of its definition, from the cell that uses it. A macro sheet's
        // formulas run only as a macro, so they do not grow it, and a table read in the count form is kept as it is.
        // Excel cannot hold a table larger than the Mac's memory and will not open a sheet whose formulas need one
        // (CellTableFitsInMemory), so such a sheet is written at the size of its cells.
        if (rows > 0 && Kind == ExcelDocumentKind.Worksheet && !State.HoldsCountForm(rows, columns))
        {
            var (grownRows, grownColumns) = GrownTable(rows, columns);
            if ((grownRows > rows || grownColumns > columns) && TableFits(grownRows, grownColumns))
            {
                rows = grownRows;
                columns = grownColumns;
                Cells.Grow(rows, columns);
            }
        }

        State.SetExtent(rows, columns);
    }

    /// <summary>
    /// Gets whether Excel 1.x can hold this document's cell table in memory once Open has grown it to every cell the
    /// formulas refer to (spec §6.1). Excel will not open a worksheet for which this is false: OPEN gives #VALUE! for
    /// one with formulas referring to both the last row and the last column (<c>=IV16384</c>), a table of 25 MB.
    /// </summary>
    public bool CellTableFitsInMemory
    {
        get
        {
            int rows = Cells.RowCount, columns = Cells.ColumnCount;
            if (Kind == ExcelDocumentKind.Worksheet)
            {
                (rows, columns) = GrownTable(rows, columns);
            }

            return TableFits(rows, columns);
        }
    }

    // The table Open grows a worksheet's to: the cells its formulas refer to, with the margin after them.
    private (int Rows, int Columns) GrownTable(int rows, int columns)
    {
        var (referencedRows, referencedColumns) = GetReferencedExtent();
        return (Math.Max(rows, Math.Min(referencedRows + 1, ExcelCellGrid.MaxRows + 1)),
            Math.Max(columns, Math.Min(referencedColumns + 1, ExcelCellGrid.MaxColumns + 1)));
    }

    private static bool TableFits(int rows, int columns)
        => (long)rows * columns * ExcelCellGrid.EntrySize <= ExcelCellGrid.MaxTableBytes;

    /// <summary>
    /// Gets how many rows and columns the cells' formulas refer to, as Excel counts them when Open grows a worksheet's
    /// cell table (spec §6.1): through the names they use, with a relative name counted from the cell that uses it,
    /// and leaving out other documents' cells and the rows (or columns) of an area that runs to the last row (or
    /// column). Saving a worksheet makes its table at least this size, plus the blank margin.
    /// </summary>
    /// <returns>The row and column counts: 21 and 5 for a sheet whose only formula is <c>=D20</c>.</returns>
    public (int Rows, int Columns) GetReferencedExtent() => GetReferencedExtent(out _);

    // The referenced extent, and whether a formula refers to an area running to the last row or column, which leaves an
    // imported table with its margin (docs/Import.md).
    internal (int Rows, int Columns) GetReferencedExtent(out bool wholeRowsOrColumns)
    {
        // Kept until a formula or a name's definition changes, as saving and exporting ask again and again.
        int version = Cells.FormulaVersion;
        ulong names = NamesFingerprint();
        if (_referencedExtent is { } kept && kept.Version == version && kept.Names == names)
        {
            wholeRowsOrColumns = kept.WholeRowsOrColumns;
            return (kept.Rows, kept.Columns);
        }

        var extent = new ExtentVisitor();
        VisitReferences(ref extent);
        _referencedExtent = new ReferencedExtent(version, names, extent.Rows, extent.Columns, extent.WholeRowsOrColumns);
        wholeRowsOrColumns = extent.WholeRowsOrColumns;
        return (extent.Rows, extent.Columns);
    }

    // The last extent worked out, and what it was worked out from: one object, replaced whole, so a thread reading it
    // while another replaces it sees one extent or the other.
    private ReferencedExtent? _referencedExtent;

    private sealed record ReferencedExtent(int Version, ulong Names, int Rows, int Columns, bool WholeRowsOrColumns);

    // A fingerprint of the names' definitions, in order, which the references formulas make through them follow.
    internal ulong NamesFingerprint()
    {
        var hash = new Fnv1a();
        foreach (var name in Names)
        {
            hash.Add(name.Definition.Span);
            hash.Add((byte)0);
        }

        return hash.Value;
    }

    // Counts how far references reach: an area running to the last row (or column) does not count for rows (columns).
    private struct ExtentVisitor : IReferenceVisitor
    {
        public int Rows, Columns;
        public bool WholeRowsOrColumns;

        public void Visit(int formulaRow, int formulaColumn, int firstRow, int firstColumn, int lastRow, int lastColumn, bool area)
        {
            if (!area || lastRow < ExcelCellGrid.MaxRows - 1)
            {
                Rows = Math.Max(Rows, lastRow + 1);
            }
            else
            {
                WholeRowsOrColumns = true;
            }

            if (!area || lastColumn < ExcelCellGrid.MaxColumns - 1)
            {
                Columns = Math.Max(Columns, lastColumn + 1);
            }
            else
            {
                WholeRowsOrColumns = true;
            }
        }

        public readonly void VisitName(int formulaRow, int formulaColumn, int index)
        {
        }
    }

    /// <summary>
    /// Visits every cell and area the cells' formulas refer to, as Excel's dependencies count them: through the names
    /// they use, a relative name's references counted from the cell that uses it, leaving out other documents' cells
    /// and every reference of a volatile formula (one starting <c>19 01</c>, spec §15.2), which Excel recalculates
    /// every time rather than through its dependencies (`Grow` samples).
    /// </summary>
    internal void VisitReferences<TVisitor>(ref TVisitor visitor) where TVisitor : struct, IReferenceVisitor
    {
        var following = new HashSet<int>();
        foreach (var entry in Cells.NonEmptyCells)
        {
            if (entry.Type is ExcelCellType.Formula or ExcelCellType.NumericFormula)
            {
                VisitReferences(entry.Row, entry.Column, following, ref visitor);
            }
        }
    }

    // Visits what one cell's formula refers to (VisitReferences); nothing for a cell without a formula.
    internal void VisitReferences<TVisitor>(int row, int column, HashSet<int> following, ref TVisitor visitor) where TVisitor : struct, IReferenceVisitor
    {
        var at = (row, column);
        if (Cells.TryGetRawData(row, column, out var record) && RawFixupsOffset(record) is > 0 and var fixups)
        {
            // Read in place, as the file has it: the expression, then any text result, then the fix-up words.
            var expression = record.Slice(FormulaExpressionOffset, record[FormulaLengthOffset]);
            if (!IsVolatile(expression))
            {
                AddReferences(expression, record[fixups..], definition: false, at, following, ref visitor);
            }
        }
        else if (Cells.Find(row, column)?.Formula is { } formula && !IsVolatile(formula.Expression))
        {
            AddReferences(formula.Expression, formula.Fixups, definition: false, at, following, ref visitor);
            AddReferences(formula.SharedExpression, formula.SharedFixups, definition: false, at, following, ref visitor);
        }
    }

    // Visits what each array formula and table depends on, from its anchor: an array's shared expression's references,
    // and a table's row of formulas above it, its column of values to the left and its input cells. Recalculation
    // follows these; the referenced extent (GetReferencedExtent) does not.
    internal void VisitSharedReferences<TVisitor>(ref TVisitor visitor) where TVisitor : struct, IReferenceVisitor
    {
        var following = new HashSet<int>();
        foreach (var entry in Cells.NonEmptyCells)
        {
            if (entry.Type is ExcelCellType.Formula or ExcelCellType.NumericFormula)
            {
                VisitSharedReferences(entry.Row, entry.Column, following, ref visitor);
            }
        }
    }

    // Visits what one cell's array formula or table depends on (VisitSharedReferences); nothing for any other cell.
    internal void VisitSharedReferences<TVisitor>(int row, int column, HashSet<int> following, ref TVisitor visitor) where TVisitor : struct, IReferenceVisitor
    {
        if (Cells.Find(row, column)?.Formula is not { IsSharedAnchor: true, SharedRange: { } range } formula)
        {
            return;
        }

        if (formula.IsArrayFormula)
        {
            if (!IsVolatile(formula.SharedExpression))
            {
                AddReferences(formula.SharedExpression, formula.SharedFixups, definition: false, (row, column), following, ref visitor);
            }

            return;
        }

        visitor.Visit(row, column, range.FirstRow - 1, range.FirstColumn - 1, range.FirstRow - 1, range.LastColumn, area: true);
        visitor.Visit(row, column, range.FirstRow, range.FirstColumn - 1, range.LastRow, range.FirstColumn - 1, area: true);
        if (formula.TableInputs is var (rowInput, columnInput))
        {
            foreach (var input in (ReadOnlySpan<ExcelCellAddress?>)[rowInput, columnInput])
            {
                if (input is { } cell)
                {
                    visitor.Visit(row, column, cell.Row, cell.Column, cell.Row, cell.Column, area: false);
                }
            }
        }
    }

    internal static bool IsVolatile(ReadOnlySpan<byte> expression) => expression.Length >= 2 && expression[0] == 0x19 && (expression[1] & 0x01) != 0;

    // A formula record's expression length, and where its expression starts (spec §12.3).
    private const int FormulaLengthOffset = 14, FormulaExpressionOffset = 15;

    // Where a formula record's fix-up words start, after its expression and any text result; 0 when the record runs
    // past the data.
    private static int RawFixupsOffset(ReadOnlySpan<byte> record)
    {
        if (record.Length <= FormulaExpressionOffset)
        {
            return 0;
        }

        int at = FormulaExpressionOffset + record[FormulaLengthOffset];
        if (at > record.Length)
        {
            return 0;
        }

        // A text result (FF FF 00 in the value) follows the expression as a Pascal string.
        if (record[0] == 0xFF && record[1] == 0xFF && record[2] == 0)
        {
            at = at < record.Length && at + 1 + record[at] <= record.Length ? at + 1 + record[at] : 0;
        }

        return at;
    }

    // Visits the cells an expression in the cell at `at` refers to. A definition's references are tokens 2C and 2D, laid
    // out like 24 and 25, whose relative rows and columns are offsets from the cell the name is used in (spec §11). A
    // cell formula's name tokens take their index from its fix-up words, a definition's from the token itself.
    // `following` holds the names being followed, so a name that refers to itself through others ends there.
    private void AddReferences<TVisitor>(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> fixups, bool definition, (int Row, int Column) at,
        HashSet<int> following, ref TVisitor visitor) where TVisitor : struct, IReferenceVisitor
    {
        bool external = false;
        int position = 0;
        try
        {
            foreach (var token in FormulaTokens.Enumerate(expression))
            {
                switch (token.Code)
                {
                    case FormulaTokens.ExternalSheet:
                        external = true;
                        if (!definition)
                        {
                            FormulaTokens.Skip(fixups, ref position, 2);
                        }

                        break;
                    case 0x1B:
                        external = false;
                        break;
                    case FormulaTokens.Name:
                        int index;
                        if (definition)
                        {
                            index = token.Offset + 3 <= expression.Length ? BinaryPrimitives.ReadUInt16BigEndian(expression[(token.Offset + 1)..]) : 0;
                        }
                        else
                        {
                            index = FormulaTokens.ReadWord(fixups, ref position);
                        }

                        if (!external && index >= 1 && index <= Names.Count && following.Add(index))
                        {
                            visitor.VisitName(at.Row, at.Column, index);
                            AddReferences(Names[index - 1].Definition.Span, default, definition: true, at, following, ref visitor);
                            following.Remove(index);
                        }

                        break;
                    case FormulaTokens.Array when !definition:
                        // A cell formula's array constants and memory areas sit among its fix-up words.
                        FormulaTokens.SkipArrayBlock(fixups, ref position);
                        break;
                    case FormulaTokens.MemoryArea when !definition:
                        FormulaTokens.Skip(fixups, ref position, FormulaTokens.ReadWord(fixups, ref position) * 6);
                        break;
                    case 0x24 or 0x2C when !external && token.Offset + 4 <= expression.Length:
                    {
                        int rowWord = BinaryPrimitives.ReadUInt16BigEndian(expression[(token.Offset + 1)..]);
                        int row = ResolveRow(rowWord, at.Row, definition);
                        int column = ResolveColumn(expression[token.Offset + 3], rowWord, at.Column, definition);
                        visitor.Visit(at.Row, at.Column, row, column, row, column, area: false);
                        break;
                    }

                    case 0x25 or 0x2D when !external && token.Offset + 7 <= expression.Length:
                    {
                        int firstWord = BinaryPrimitives.ReadUInt16BigEndian(expression[(token.Offset + 1)..]);
                        int lastWord = BinaryPrimitives.ReadUInt16BigEndian(expression[(token.Offset + 3)..]);
                        int firstRow = ResolveRow(firstWord, at.Row, definition), lastRow = ResolveRow(lastWord, at.Row, definition);
                        int firstColumn = ResolveColumn(expression[token.Offset + 5], firstWord, at.Column, definition);
                        int lastColumn = ResolveColumn(expression[token.Offset + 6], lastWord, at.Column, definition);
                        visitor.Visit(at.Row, at.Column, Math.Min(firstRow, lastRow), Math.Min(firstColumn, lastColumn), Math.Max(firstRow, lastRow), Math.Max(firstColumn, lastColumn), area: true);
                        break;
                    }
                }
            }
        }
        catch (ExcelFormatException)
        {
            // A damaged formula refers to nothing Excel could size the table for.
        }
    }

    /// <summary>
    /// Visits each cell and area a cell formula refers to on another document: the 1-based index of the
    /// <see cref="ExternalDocuments"/> entry and the cells. Names it uses are not followed.
    /// </summary>
    internal static void VisitExternalReferences(ExcelFormula formula, Action<int, ExcelRange> visit)
    {
        ReadOnlySpan<byte> expression = formula.Expression, fixups = formula.Fixups;
        int external = 0, position = 0;
        try
        {
            foreach (var token in FormulaTokens.Enumerate(expression))
            {
                switch (token.Code)
                {
                    case FormulaTokens.ExternalSheet:
                        external = FormulaTokens.ReadWord(fixups, ref position);
                        break;
                    case 0x1B:
                        external = 0;
                        break;
                    case FormulaTokens.Name:
                        FormulaTokens.Skip(fixups, ref position, 2);
                        break;
                    case FormulaTokens.Array:
                        FormulaTokens.SkipArrayBlock(fixups, ref position);
                        break;
                    case FormulaTokens.MemoryArea:
                        FormulaTokens.Skip(fixups, ref position, FormulaTokens.ReadWord(fixups, ref position) * 6);
                        break;
                    case 0x24 or 0x2C when external != 0 && token.Offset + 4 <= expression.Length:
                    {
                        int row = BinaryPrimitives.ReadUInt16BigEndian(expression[(token.Offset + 1)..]) & 0x3FFF;
                        int column = expression[token.Offset + 3];
                        visit(external, new ExcelRange(row, column, row, column));
                        break;
                    }

                    case 0x25 or 0x2D when external != 0 && token.Offset + 7 <= expression.Length:
                    {
                        int firstRow = BinaryPrimitives.ReadUInt16BigEndian(expression[(token.Offset + 1)..]) & 0x3FFF;
                        int lastRow = BinaryPrimitives.ReadUInt16BigEndian(expression[(token.Offset + 3)..]) & 0x3FFF;
                        int firstColumn = expression[token.Offset + 5], lastColumn = expression[token.Offset + 6];
                        visit(external, new ExcelRange(Math.Min(firstRow, lastRow), Math.Min(firstColumn, lastColumn),
                            Math.Max(firstRow, lastRow), Math.Max(firstColumn, lastColumn)));
                        break;
                    }
                }
            }
        }
        catch (ExcelFormatException)
        {
            // A damaged formula refers to nothing.
        }
    }

    // A reference's row (from its row word) or column as an index. In a definition a relative one is an offset from
    // the cell the name is used in, and wraps round the sheet: one row up from row 1 is row 16384 (spec §11).
    private static int ResolveRow(int rowWord, int from, bool definition) =>
        !definition || (rowWord & 0x8000) == 0 ? rowWord & 0x3FFF : (from + rowWord) & 0x3FFF;

    private static int ResolveColumn(byte column, int rowWord, int from, bool definition) =>
        !definition || (rowWord & 0x4000) == 0 ? column : (from + column) & 0xFF;

    /// <summary>
    /// Serialises the document.
    /// </summary>
    public byte[] ToArray()
        // Untouched cells write back at the file's size, into a buffer of that size handed back as it is; once they
        // have changed the size is unknown, so the bytes go into a pooled buffer and are copied out once.
        => Serialize(pooled: !Cells.IsUntouched).ToArray();

    /// <summary>
    /// Finds a defined name as Excel matches names: ignoring case and accents, so that <c>Café</c> finds <c>CAFE</c>
    /// (spec §11). Returns null if the document has no such name.
    /// </summary>
    public ExcelDefinedName? FindName(ReadOnlySpan<char> name)
    {
        foreach (var candidate in Names)
        {
            if (NameKey.Equal(name, candidate.Name))
            {
                return candidate;
            }
        }

        return null;
    }

    /// <summary>
    /// Puts <see cref="Names"/> in the alphabetical order Excel keeps them in, ignoring case and accents, renumbering the name
    /// tokens of every formula and definition to match (spec §11). Excel finds a name typed in a formula by searching
    /// that order, so a name out of place gives <c>#NAME?</c> (<c>Names Unsorted</c>). Saving does this first unless
    /// the names are the ones read from the file, unchanged: Excel saves the names it read in the order it read them.
    /// </summary>
    public void SortNames()
    {
        var order = SortedNameOrder();
        if (IsIdentity(order))
        {
            return;
        }

        // map[old 1-based index] = new 1-based index.
        var map = new ushort[Names.Count + 1];
        for (int i = 0; i < order.Length; i++)
        {
            map[order[i] + 1] = (ushort)(i + 1);
        }

        RemapNames(new NameMap(map));
        var names = order.Select(i => Names[i]).ToList();
        Names.Clear();
        Names.AddRange(names);
    }

    // Renumbers the name tokens of every formula and definition.
    private void RemapNames(NameMap map)
    {
        foreach (var entry in Cells.NonEmptyCells)
        {
            if (entry.Type is ExcelCellType.Formula or ExcelCellType.NumericFormula)
            {
                entry.GetCell().Formula!.RemapNames(map);
            }
        }

        foreach (var name in Names)
        {
            if (FormulaTokens.IsRemapped(name.Definition.Span, name.Definition.Span, map, definition: true))
            {
                var definition = name.Definition.ToArray();
                FormulaTokens.RemapNames(definition, definition, map, definition: true);
                name.MoveDefinition(definition);
            }
        }
    }

    // Puts the names used from each external document in name order, renumbering the tokens that use them: Excel finds a
    // name in the list by that order (spec §10). The lists read from the file, unchanged, stay as they came.
    private void SortExternalNames()
    {
        foreach (var external in ExternalDocuments)
        {
            // A zero-length name would end the list early (spec §10).
            if (external.Names.Any(string.IsNullOrEmpty))
            {
                throw new InvalidOperationException($"The names used from external document '{external.Name}' cannot include an empty name.");
            }
        }

        ushort[]?[]? maps = null;
        for (int i = 0; i < ExternalDocuments.Count; i++)
        {
            if (ExternalDocuments[i].SortNames() is { } map)
            {
                (maps ??= new ushort[]?[ExternalDocuments.Count])[i] = map;
            }
        }

        if (maps is not null)
        {
            RemapNames(new NameMap(default, maps));
        }
    }

    /// <summary>
    /// Gets the undefined names, other than the built-in ones, that no formula or definition of this document uses.
    /// </summary>
    internal HashSet<ExcelDefinedName> FindUnusedUndefinedNames(ExcelLanguage language)
    {
        var used = FindUsedNames();
        var unused = new HashSet<ExcelDefinedName>();
        for (int i = 0; i < Names.Count; i++)
        {
            if (Names[i].Definition.Length == 0 && !used[i + 1] && !language.IsBuiltInName(Names[i].Name))
            {
                unused.Add(Names[i]);
            }
        }

        return unused;
    }

    // Whether each name, by its 1-based index, is used by a formula or a name's definition.
    private bool[] FindUsedNames()
    {
        var used = new bool[Names.Count + 1];
        foreach (var entry in Cells.NonEmptyCells)
        {
            if (entry.Type is ExcelCellType.Formula or ExcelCellType.NumericFormula)
            {
                entry.GetCell().Formula!.MarkNames(used);
            }
        }

        foreach (var name in Names)
        {
            if (name.Definition.Length > 0)
            {
                FormulaTokens.MarkNames(name.Definition.Span, name.Definition.Span, definition: true, used);
            }
        }

        return used;
    }

    /// <summary>
    /// Removes every name with no definition that no formula or definition of this document refers to, other than the
    /// built-in names and those in <paramref name="keep"/>, renumbering the name tokens to match. Excel drops a name
    /// when DELETE.NAME leaves it undefined with nothing using it, or when the last formula or definition using an
    /// undefined name goes; an undefined name nothing has used since it opened the document stays (spec §11).
    /// </summary>
    /// <param name="keep">Undefined names to keep though nothing uses them, such as those unused since the document was
    /// opened.</param>
    /// <param name="language">The language whose built-in names stay; null for English.</param>
    /// <returns>How many names were removed.</returns>
    public int RemoveUnusedNames(IReadOnlySet<ExcelDefinedName>? keep = null, ExcelLanguage? language = null)
    {
        language ??= ExcelLanguage.English;
        var used = FindUsedNames();

        // map[old 1-based index] = new 1-based index, 0 for a name removed.
        var map = new ushort[Names.Count + 1];
        var kept = new List<ExcelDefinedName>(Names.Count);
        for (int i = 0; i < Names.Count; i++)
        {
            var name = Names[i];
            if (name.Definition.Length == 0 && !used[i + 1] && !language.IsBuiltInName(name.Name) && keep?.Contains(name) != true)
            {
                continue;
            }

            kept.Add(name);
            map[i + 1] = (ushort)kept.Count;
        }

        int removed = Names.Count - kept.Count;
        if (removed == 0)
        {
            return 0;
        }

        RemapNames(new NameMap(map));
        Names.Clear();
        Names.AddRange(kept);
        return removed;
    }

    /// <summary>
    /// Gets whether <see cref="Names"/> are in the order Excel searches them (see <see cref="SortNames"/>). A file
    /// whose names are not gives <c>#NAME?</c> for some names typed in Excel.
    /// </summary>
    public bool NamesAreSorted => IsIdentity(SortedNameOrder());

    private int[] SortedNameOrder()
    {
        var keys = Names.Select(n => NameKey.Of(n.Name)).ToArray();
        var order = Enumerable.Range(0, Names.Count).ToArray();
        Array.Sort(order, (a, b) =>
        {
            int compared = string.CompareOrdinal(keys[a], keys[b]);
            return compared != 0 ? compared : a.CompareTo(b);
        });

        return order;
    }

    private static bool IsIdentity(int[] order)
    {
        for (int i = 0; i < order.Length; i++)
        {
            if (order[i] != i)
            {
                return false;
            }
        }

        return true;
    }

    // The names as read from the file. Excel never reorders the names it reads, so a document whose names are still
    // these is saved as it came; one whose names changed is sorted first.
    private ExcelDefinedName[]? _namesAsRead;

    private bool NamesUnchanged()
    {
        if (_namesAsRead is null || _namesAsRead.Length != Names.Count)
        {
            return false;
        }

        for (int i = 0; i < Names.Count; i++)
        {
            if (!ReferenceEquals(_namesAsRead[i], Names[i]) || !_namesAsRead[i].IsUnchanged)
            {
                return false;
            }
        }

        return true;
    }

    // Builds the file. A pooled writer, for writing to a stream, must be disposed once its bytes are written.
    private BigEndianWriter Serialize(bool pooled)
    {
        // Excel carries the count of defined names through Open and Save, so names as they were read keep theirs.
        if (!NamesUnchanged())
        {
            SortNames();
            State.DefinedNameCount = checked((ushort)Names.Count(n => n.Definition.Length > 0));
        }

        SortExternalNames();

        UpdateExtent();
        int rows = State.RowCount;
        int columns = State.ColumnCountInTable;
        State.SetNameCounts(
            Names.Count(n => n.Definition.Length > 0 && (n.Flags & ExcelNameFlags.Reference) != 0),
            ExternalDocuments.FindIndex(d => d.Name == "\0") + 1);

        // A document read from a file usually saves to the same size, so a buffer of that size is returned without
        // a copy. Otherwise start with room for the row index and cell table, which a large sheet is mostly made of.
        var writer = new BigEndianWriter(Math.Max(_sourceLength, 4096 + rows * (2 + columns * CellWords.EntrySize)), pooled);
        writer.WriteUInt16(Magic);
        writer.WriteUInt16((ushort)Version);
        writer.WriteUInt16(Signature);
        writer.WriteBytes(HeaderReserved.Span);

        // Always two segments: Excel reads the data offset from header word 22, after two entries (spec §4).
        writer.WriteUInt16(2);
        const int headerSize = 14 + 4 * 2 + 2;
        writer.WriteUInt16(checked((ushort)CodeSegment1.Length));
        writer.WriteUInt16(headerSize);
        writer.WriteUInt16(checked((ushort)CodeSegment2.Length));
        writer.WriteUInt16(checked((ushort)(headerSize + CodeSegment1.Length)));
        writer.WriteUInt16(checked((ushort)(headerSize + CodeSegment1.Length + CodeSegment2.Length)));
        writer.WriteBytes(CodeSegment1.Span);
        writer.WriteBytes(CodeSegment2.Span);

        ValidateExtraFunctionNames();
        writer.WriteUInt16(FunctionCount);
        writer.WriteBytes(State.RawData);
        writer.WriteByte((byte)Kind);
        int sectionTable = writer.Position;
        writer.WriteZeros(32);
        writer.WriteUInt16((ushort)_extraHeader.Length);
        writer.WriteBytes(_extraHeader);

        var sections = new int[8];

        // Section 0: number formats.
        sections[0] = writer.Position;
        writer.WriteByte(BuiltInFormatCount);
        writer.WriteByte(checked((byte)NumberFormats.Count));
        int formatSections = Version >= ExcelFormatVersion.Version18 ? 4 : 3;
        foreach (var format in NumberFormats)
        {
            if (format.Descriptor is null || format.Descriptor.Length != 2 * formatSections + 1)
            {
                throw new InvalidOperationException($"A number-format descriptor must be {2 * formatSections + 1} bytes in a version-{Version} file.");
            }

            int bodyLength = 0;
            for (int section = 0; section < formatSections; section++)
            {
                bodyLength = Math.Max(bodyLength, format.Descriptor[section] + format.Descriptor[formatSections + section]);
            }

            if (format.Body is null || format.Body.Length != bodyLength)
            {
                throw new InvalidOperationException($"A number-format body must be exactly {bodyLength} bytes for its descriptor, not {format.Body?.Length.ToString() ?? "null"}.");
            }

            writer.WriteBytes(format.Descriptor);
            writer.WriteBytes(format.Body);
        }

        // Section 1: external documents, then the row index.
        sections[1] = writer.Position;
        bool writeTable = HasExternalDocumentTable || ExternalDocuments.Count > 0;
        if (writeTable)
        {
            writer.WriteUInt16((ushort)(ExternalDocuments.Count * 12 + 8));
            writer.WriteUInt16((ushort)ExternalDocuments.Count);
            foreach (var external in ExternalDocuments)
            {
                writer.WriteBytes(external.Reserved.Span);
                writer.WritePascalString(external.Name);
            }
        }
        else
        {
            writer.WriteUInt16(0);
        }

        // Untouched, the file's words are copied; rows beyond them get 0.
        int known = 0;
        if (_rowIndex is null && _rowIndexSource is not null)
        {
            known = Math.Min(rows, _rowIndexCount);
            writer.WriteBytes(_rowIndexSource.AsSpan(_rowIndexOffset, 2 * known));
        }
        else if (_rowIndex is not null)
        {
            known = Math.Min(rows, _rowIndex.Count);
            for (int r = 0; r < known; r++)
            {
                writer.WriteUInt16(_rowIndex[r]);
            }
        }

        writer.WriteZeros(2 * (rows - known));

        // Section 2: cell table. It is reserved here and filled in as the cell data is written.
        sections[2] = writer.Position;
        int tableStart = writer.Position;
        writer.WriteZeros(rows * columns * CellWords.EntrySize);

        // Section 3: for each external document, the names used from it and a zero byte. With no external
        // documents the section is empty.
        sections[3] = writer.Position;
        foreach (var external in ExternalDocuments)
        {
            foreach (var name in external.Names)
            {
                writer.WritePascalString(name);
            }

            writer.WriteByte(0);
        }

        // Section 4: defined names.
        sections[4] = writer.Position;
        foreach (var name in Names)
        {
            name.Write(writer);
        }

        writer.WriteByte(0);
        foreach (var name in Names)
        {
            if (name.HasArrayConstants)
            {
                foreach (var block in name.ArrayConstantBlocks!)
                {
                    writer.WriteBytes(block);
                }
            }
        }

        // Section 5: cell data. Cells that were never accessed are copied byte for byte.
        sections[5] = writer.Position;
        WriteCells(writer, tableStart, rows, columns);

        // Section 6: windows.
        sections[6] = writer.Position;
        foreach (var window in Windows)
        {
            window.Write(writer, Version >= ExcelFormatVersion.Version18);
        }

        writer.WriteByte(0);

        // Section 7: Excel 1.00's list of extra function names, then page breaks and print setup.
        sections[7] = writer.Position;
        foreach (string name in ExtraFunctionNames)
        {
            writer.WritePascalString(name);
        }

        WriteChunks(writer, ColumnPageBreaks, (w, b) => w.WriteByte(b));
        WriteChunks(writer, RowPageBreaks, (w, v) => w.WriteUInt16(v));
        if (PrintSetup is null)
        {
            writer.WriteByte(0);
        }
        else
        {
            writer.WriteByte(0xFF);
            writer.WriteBytes(PrintSetup.Record);
            writer.WritePascalString(PrintSetup.Header ?? string.Empty);
            writer.WritePascalString(PrintSetup.Footer ?? string.Empty);
            writer.WritePascalString(PrintSetup.PrinterMessage ?? string.Empty);
        }

        for (int i = 0; i < sections.Length; i++)
        {
            // Excel's 512-byte buffer is written out only when the next byte arrives, so a position on a block
            // boundary is the end of the full block before it: (block - 1, 512) (spec §1.2).
            int block = sections[i] / 512, offset = sections[i] % 512;
            if (offset == 0 && block > 0)
            {
                block--;
                offset = 512;
            }

            writer.PatchUInt32(sectionTable + 4 * i, (uint)((block << 16) | offset));
        }

        return writer;
    }

    private bool IsBlankRow(int row, int columns)
    {
        for (int c = 0; c < columns; c++)
        {
            if (!IsBlankEntry(row, c))
            {
                return false;
            }
        }

        return true;
    }

    private bool IsBlankColumn(int column, int rows)
    {
        for (int r = 0; r < rows; r++)
        {
            if (!IsBlankEntry(r, column))
            {
                return false;
            }
        }

        return true;
    }

    // A cell with no value. Excel's own files can have formatting in the margin, but never a value.
    private bool IsBlankEntry(int row, int column) => Cells.GetCellType(row, column) == ExcelCellType.Empty;

    private void WriteCells(BigEndianWriter writer, int tableStart, int rows, int columns)
    {
        // Cells untouched since reading, with packed cell data: the table and data as they were.
        if (Cells.TryGetSourceSections(rows, columns, out var sourceTable, out var sourceData))
        {
            writer.PatchBytes(tableStart, sourceTable);
            writer.WriteBytes(sourceData);
            return;
        }

        int dataStart = writer.Position;
        for (int r = 0; r < rows; r++)
        {
            int entry = tableStart + r * columns * CellWords.EntrySize;
            int c = 0;

            // A row untouched since reading: its entries are copied in one piece, and only the cells with data get
            // their data copied and its new offset written.
            if (Cells.TryGetSourceRow(r, out var source))
            {
                writer.PatchBytes(entry, source);
                for (; c < source.Length / CellWords.EntrySize; c++, entry += CellWords.EntrySize)
                {
                    var words = source.Slice(c * CellWords.EntrySize);
                    ushort word1 = BinaryPrimitives.ReadUInt16BigEndian(words.Slice(2));
                    var type = CellWords.Type(word1);
                    if (ExcelCellGrid.HasCellData(type))
                    {
                        int offset = writer.Position - dataStart;
                        writer.WriteBytes(Cells.GetSourceData(r, c, BinaryPrimitives.ReadUInt16BigEndian(words), word1, type));
                        PatchDataOffset(writer, entry, offset, word1);
                    }
                }
            }

            for (; c < columns; c++, entry += CellWords.EntrySize)
            {
                int offset = writer.Position - dataStart;
                if (!Cells.TryGetRawCell(r, c, out ushort word0, out ushort word1, out ushort word2, out var raw))
                {
                    // A position no one has made a cell for is blank, and stays without one.
                    Cells.GetWords(r, c, out word0, out word1, out word2);
                    var cell = Cells.FindCreated(r, c);
                    switch (cell?.Type)
                    {
                        case ExcelCellType.Number:
                            writer.WriteDouble(cell!.NumberValue);
                            break;
                        case ExcelCellType.Text:
                            writer.WritePascalString(cell!.TextValue);
                            break;
                        case ExcelCellType.NumericFormula:
                        case ExcelCellType.Formula:
                            cell!.Formula!.Write(writer, r, c);
                            break;
                    }
                }
                else
                {
                    writer.WriteBytes(raw);
                }

                writer.PatchUInt16(entry, word0);
                writer.PatchUInt16(entry + 2, word1);
                writer.PatchUInt16(entry + 4, word2);
                if (ExcelCellGrid.HasCellData(CellWords.Type(word1)))
                {
                    PatchDataOffset(writer, entry, offset, word1);
                }
            }
        }
    }

    // Points a table entry at its cell data: word 0 and the top nibble of word 1 (spec §9).
    private static void PatchDataOffset(BigEndianWriter writer, int entry, int offset, ushort word1)
    {
        if (offset > 0xFFFFF)
        {
            throw new InvalidOperationException("The cell data is larger than the 1 MB the cell table can address.");
        }

        writer.PatchUInt16(entry, (ushort)(offset >> 4));
        writer.PatchUInt16(entry + 2, (ushort)((word1 & 0x0FFF) | ((offset & 0xF) << 12)));
    }

    private static void WriteChunks<T>(BigEndianWriter writer, List<T> values, Action<BigEndianWriter, T> write)
    {
        for (int i = 0; i < values.Count; i += 5)
        {
            int count = Math.Min(5, values.Count - i);
            writer.WriteByte((byte)count);
            for (int j = 0; j < count; j++)
            {
                write(writer, values[i + j]);
            }
        }

        writer.WriteByte(0);
    }

    private void ValidateExtraFunctionNames()
    {
        // Open reads one name per function from 208 up to the count, but only when there is no extra header (spec §14).
        int expected = ExtraHeader.Length == 0 ? Math.Max(0, FunctionCount - ExcelFunctions.Count) : 0;
        if (ExtraFunctionNames.Count != expected)
        {
            throw new InvalidOperationException(ExtraHeader.Length == 0
                ? $"A file without an extra header needs one extra function name per function from {ExcelFunctions.Count} up to the function count ({expected}), not {ExtraFunctionNames.Count}. To save a document using later functions in the form Excel 1.01 and later read, set ExtraHeader to [0]."
                : "Only a file without an extra header can hold extra function names.");
        }
    }
}

/// <summary>Receives the cells and areas a formula refers to (<see cref="ExcelDocument.VisitReferences{TVisitor}(ref TVisitor)"/>).</summary>
internal interface IReferenceVisitor
{
    void Visit(int formulaRow, int formulaColumn, int firstRow, int firstColumn, int lastRow, int lastColumn, bool area);

    /// <summary>Receives a name the formula uses, directly or in another name's definition: its 1-based index.</summary>
    void VisitName(int formulaRow, int formulaColumn, int index);
}
