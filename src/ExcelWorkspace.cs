using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// One document window in a workspace file: which document, where it lives and how its window looked.
/// </summary>
public sealed class ExcelWorkspaceWindow
{
    /// <summary>
    /// Gets or sets the kind of document, with the values of the document-kind byte (Appendix B). A chart window
    /// keeps only its rectangle.
    /// </summary>
    public ExcelDocumentKind Kind { get; set; }

    /// <summary>Gets or sets the document's file name.</summary>
    public string DocumentName
    {
        get => _documentName;
        set => _documentName = PascalText.Check(value, nameof(value));
    }

    private string _documentName = string.Empty;

    /// <summary>Gets or sets the folder holding it: a volume name, or a path of folder names, each ending in ':'.</summary>
    public string Folder
    {
        get => _folder;
        set => _folder = PascalText.Check(value, nameof(value));
    }

    private string _folder = string.Empty;

    /// <summary>
    /// Gets or sets the low word of the directory ID of the document's folder, which Excel writes only on a system
    /// with HFS, and 0 otherwise: 2 (a volume's root directory) for a document at the top of a floppy (spec
    /// Appendix B).
    /// </summary>
    public ushort Directory { get; set; }

    /// <summary>
    /// Gets or sets the window: rectangle, 41-byte state and selection, as in a document's section 6. For a
    /// chart only the rectangle is stored, and the state is all zero.
    /// </summary>
    public ExcelWindow Window { get; set; } = new(0, 0, 0, 0, new byte[ExcelWindow.StateSize]);

    /// <inheritdoc/>
    public override string ToString() => Folder + DocumentName;
}

/// <summary>
/// A workspace file (Finder type <c>XLIN</c>, the "Resume Excel" document): the calculation settings and the
/// open document windows, front to back, that Excel restores when it is opened (spec Appendix B).
/// </summary>
public sealed class ExcelWorkspace
{
    private const int SettingsSize = 20;

    private readonly byte[] _settings = new byte[SettingsSize];

    /// <summary>
    /// Gets the 20 bytes of calculation settings, read-only, laid out as offsets 0x000–0x013 of a sheet's state block
    /// (spec §6); their fields are the properties below.
    /// </summary>
    public ReadOnlySpan<byte> Settings => _settings;

    /// <summary>Gets or sets the reference style (spec §6, 0x006).</summary>
    public ExcelReferenceStyle ReferenceStyle
    {
        get => (ExcelReferenceStyle)BinaryPrimitives.ReadUInt16BigEndian(_settings.AsSpan(6));
        set => BinaryPrimitives.WriteUInt16BigEndian(_settings.AsSpan(6), (ushort)value);
    }

    /// <summary>Gets or sets the maximum number of iterations.</summary>
    public ushort MaxIterations
    {
        get => BinaryPrimitives.ReadUInt16BigEndian(_settings);
        set => BinaryPrimitives.WriteUInt16BigEndian(_settings, value);
    }

    /// <summary>Gets or sets the calculation mode (spec §6, 0x002).</summary>
    public ExcelCalculationMode CalculationMode
    {
        get => (ExcelCalculationMode)BinaryPrimitives.ReadInt16BigEndian(_settings.AsSpan(2));
        set => BinaryPrimitives.WriteInt16BigEndian(_settings.AsSpan(2), (short)value);
    }

    /// <summary>Gets or sets whether calculation uses full precision.</summary>
    public bool FullPrecision
    {
        get => BinaryPrimitives.ReadUInt16BigEndian(_settings.AsSpan(4)) != 0;
        set => BinaryPrimitives.WriteUInt16BigEndian(_settings.AsSpan(4), (ushort)(value ? 1 : 0));
    }

    /// <summary>Gets or sets the maximum change for iteration.</summary>
    public double MaxChange
    {
        get => BinaryPrimitives.ReadDoubleBigEndian(_settings.AsSpan(10));
        set => BinaryPrimitives.WriteDoubleBigEndian(_settings.AsSpan(10), value);
    }

    /// <summary>Gets or sets whether iteration is on.</summary>
    public bool Iteration
    {
        get => BinaryPrimitives.ReadUInt16BigEndian(_settings.AsSpan(18)) != 0;
        set => BinaryPrimitives.WriteUInt16BigEndian(_settings.AsSpan(18), (ushort)(value ? 1 : 0));
    }

    /// <summary>
    /// Gets or sets whether a window was zoomed to fill the screen (the FULL command, or a click in the zoom box).
    /// Resume zooms the front window again. The rectangles are always the windows' normal size.
    /// </summary>
    public bool Zoomed { get; set; }

    /// <summary>Gets the document windows, front to back.</summary>
    public List<ExcelWorkspaceWindow> Windows { get; } = [];

    /// <summary>
    /// Gets or sets the preferred chart format (Chart > Set Preferred Format, applied by Gallery > Preferred): the
    /// chart's data block as it was in memory, whose first word is its length (spec Appendix B). Empty when none has
    /// been set.
    /// </summary>
    public byte[] PreferredChartFormat { get; set; } = [];

    /// <summary>
    /// Gets the offsets, within <see cref="PreferredChartFormat"/>, of its chart structures, main chart first and then
    /// the overlay if there is one, from the chart table at offset 652 (a file stores them the other way round). Each is the 392-byte in-memory form of a chart record (spec §16.5).
    /// </summary>
    public IReadOnlyList<int> PreferredChartOffsets
    {
        get
        {
            var data = PreferredChartFormat;
            if (data.Length < 658)
            {
                return [];
            }

            int count = Math.Min((int)BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(656)), 2);
            return Enumerable.Range(0, count)
                .Select(i => (int)BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(652 + 2 * i)))
                .ToList();
        }
    }

    /// <summary>
    /// Gets the chart types of the preferred chart format's charts, main chart first: the word at
    /// offset 2 of each chart structure.
    /// </summary>
    public IReadOnlyList<Charts.ChartType> PreferredChartTypes =>
        PreferredChartOffsets
            .Where(offset => offset + 4 <= PreferredChartFormat.Length)
            .Select(offset => (Charts.ChartType)BinaryPrimitives.ReadUInt16BigEndian(PreferredChartFormat.AsSpan(offset + 2)))
            .ToList();

    /// <summary>Gets or sets the printer type from Printer Setup: 0 = Macintosh (an ImageWriter), 1 = TTY.</summary>
    public ushort PrinterType { get; set; }

    /// <summary>Gets or sets the TTY printer's baud rate from Printer Setup: 0–5 for 300, 600, 1200, 2400, 4800, 9600.</summary>
    public ushort PrinterBaud { get; set; }

    /// <summary>Gets or sets the TTY printer's port from Printer Setup: 0 = printer port, 1 = modem port.</summary>
    public ushort PrinterPort { get; set; }

    /// <summary>Reads a workspace file (its data fork).</summary>
    /// <exception cref="ExcelFormatException">The data is not a workspace file.</exception>
    public static ExcelWorkspace Read(byte[] data)
    {
        ArgumentNullException.ThrowIfNull(data);
        try
        {
            var reader = new BigEndianReader(data);
            if (reader.ReadUInt16() != 0)
            {
                throw new ExcelFormatException("Not an Excel workspace file: the first word must be 0.");
            }

            var workspace = new ExcelWorkspace();
            reader.ReadBytes(SettingsSize).CopyTo(workspace._settings, 0);
            workspace.Zoomed = reader.ReadUInt16() != 0;
            for (byte kind; (kind = reader.ReadByte()) != 0;)
            {
                var entry = new ExcelWorkspaceWindow
                {
                    Kind = (ExcelDocumentKind)kind,
                    DocumentName = reader.ReadPascalString(),
                    Folder = reader.ReadPascalString(),
                    Directory = reader.ReadUInt16(),
                };
                if ((ExcelDocumentKind)kind == ExcelDocumentKind.Chart)
                {
                    entry.Window = new ExcelWindow(reader.ReadInt16(), reader.ReadInt16(), reader.ReadInt16(), reader.ReadInt16(), new byte[ExcelWindow.StateSize]);
                }
                else
                {
                    entry.Window = ExcelWindow.Read(reader, ExcelWindow.StateSize);
                }

                workspace.Windows.Add(entry);
            }

            workspace.PreferredChartFormat = reader.ReadBytes(reader.ReadUInt16());
            reader.ReadByte();
            workspace.PrinterType = reader.ReadUInt16();
            workspace.PrinterBaud = reader.ReadUInt16();
            workspace.PrinterPort = reader.ReadUInt16();
            reader.ReadByte();
            return workspace;
        }
        catch (Exception exception) when (exception is ArgumentOutOfRangeException or IndexOutOfRangeException or EndOfStreamException)
        {
            throw new ExcelFormatException("The workspace file is truncated.", exception);
        }
    }

    /// <summary>Loads a workspace file.</summary>
    public static ExcelWorkspace Load(string path) => Read(File.ReadAllBytes(path));

    /// <summary>
    /// Loads a workspace file asynchronously.
    /// </summary>
    public static async Task<ExcelWorkspace> LoadAsync(string path, CancellationToken cancellationToken = default)
        => Read(await File.ReadAllBytesAsync(path, cancellationToken).ConfigureAwait(false));

    /// <summary>Writes the workspace to a file (Finder type XLIN, creator XCEL).</summary>
    public void Save(string path) => File.WriteAllBytes(path, ToArray());

    /// <summary>Writes the workspace to a file asynchronously.</summary>
    public Task SaveAsync(string path, CancellationToken cancellationToken = default)
        => File.WriteAllBytesAsync(path, ToArray(), cancellationToken);

    /// <summary>Reads a workspace from its bytes. The bytes are copied.</summary>
    public static ExcelWorkspace Read(ReadOnlySpan<byte> data) => Read(data.ToArray());

    /// <summary>Reads a workspace from a stream, from its current position to its end.</summary>
    public static ExcelWorkspace Read(Stream stream) => Read(StreamBytes.ReadToEnd(stream));

    /// <summary>Reads a workspace from a stream asynchronously, from its current position to its end.</summary>
    public static async Task<ExcelWorkspace> ReadAsync(Stream stream, CancellationToken cancellationToken = default)
        => Read(await StreamBytes.ReadToEndAsync(stream, cancellationToken).ConfigureAwait(false));

    /// <summary>Writes a workspace to a stream.</summary>
    public void Write(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        stream.Write(ToArray());
    }

    /// <summary>Writes a workspace to a stream asynchronously.</summary>
    public async Task WriteAsync(Stream stream, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(stream);
        await stream.WriteAsync(ToArray(), cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Serialises the workspace.</summary>
    public byte[] ToArray()
    {
        var writer = new BigEndianWriter(256);
        writer.WriteUInt16(0);
        writer.WriteBytes(Settings);
        writer.WriteUInt16((ushort)(Zoomed ? 1 : 0));
        foreach (var entry in Windows)
        {
            if (entry.Kind == 0)
            {
                throw new InvalidOperationException("A window's kind cannot be 0, which ends the list.");
            }

            writer.WriteByte((byte)entry.Kind);
            writer.WritePascalString(entry.DocumentName);
            writer.WritePascalString(entry.Folder);
            writer.WriteUInt16(entry.Directory);
            if (entry.Kind == ExcelDocumentKind.Chart)
            {
                writer.WriteInt16(entry.Window.Top);
                writer.WriteInt16(entry.Window.Left);
                writer.WriteInt16(entry.Window.Bottom);
                writer.WriteInt16(entry.Window.Right);
            }
            else
            {
                entry.Window.WriteBody(writer);
            }
        }

        writer.WriteByte(0);
        writer.WriteUInt16(checked((ushort)PreferredChartFormat.Length));
        writer.WriteBytes(PreferredChartFormat);
        writer.WriteByte(0);
        writer.WriteUInt16(PrinterType);
        writer.WriteUInt16(PrinterBaud);
        writer.WriteUInt16(PrinterPort);
        writer.WriteByte(0);
        return writer.ToArray();
    }
}
