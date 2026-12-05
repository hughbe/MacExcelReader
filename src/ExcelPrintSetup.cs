using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// The Page Setup record and its strings (spec §14).
/// </summary>
public sealed class ExcelPrintSetup
{
    /// <summary>The size of the Page Setup record.</summary>
    public const int RecordSize = 122;

    /// <summary>Creates an empty print setup: no print record, zero margins and settings, and no strings.</summary>
    public ExcelPrintSetup()
        : this(new byte[RecordSize])
    {
    }

    /// <summary>
    /// Creates the print setup Page Setup gives a document that has none (docs/Display.md, "Printing and Print
    /// Preview"): the ImageWriter driver's US Letter record, margins of 0.75, 0.75, 1 and 1 inch, headings and
    /// gridlines printed, header <c>&amp;f</c> and footer <c>Page &amp;p</c>, and the TTY settings 9, 80, 4 and 57
    /// (`Print Commands` PS02).
    /// </summary>
    public static ExcelPrintSetup CreateDefault()
    {
        var setup = new ExcelPrintSetup();
        setup.SetPrintRecord(Rendering.ExcelPrintPreview.DefaultPrintRecord);
        (setup.LeftMargin, setup.RightMargin, setup.TopMargin, setup.BottomMargin) = (0.75, 0.75, 1, 1);
        setup.PrintHeadings = setup.PrintGridlines = true;
        (setup.TtyLeftMargin, setup.TtyPrintWidth, setup.TtyTopMargin, setup.TtyPrintLength) = (9, 80, 4, 57);
        (setup.Header, setup.Footer) = ("&f", "Page &p");
        setup.UpdatePrintableArea();
        return setup;
    }

    /// <summary>
    /// Sets the printable area (offset 102) to what the margins leave on the print record's paper, within its page, as
    /// Page Setup does: each margin truncated to the paper's dots (`Print Commands` PS01, PS28–PS30).
    /// </summary>
    /// <returns>False, leaving the area as it was, when the margins leave no room: Page Setup refuses them.</returns>
    public bool UpdatePrintableArea()
    {
        var area = Rendering.ExcelPrintLayout.PrintableRect(PrintRecord, LeftMargin, RightMargin, TopMargin, BottomMargin);
        if (area.Top >= area.Bottom || area.Left >= area.Right)
        {
            return false;
        }

        PrintableArea = ((short)area.Top, (short)area.Left, (short)area.Bottom, (short)area.Right);
        return true;
    }

    /// <summary>
    /// Creates a print setup from a raw 122-byte record.
    /// </summary>
    public ExcelPrintSetup(byte[] record)
    {
        ArgumentNullException.ThrowIfNull(record);
        if (record.Length != RecordSize)
        {
            throw new ArgumentException($"The Page Setup record must be {RecordSize} bytes.", nameof(record));
        }

        _record = record;
    }

    private readonly byte[] _record;

    /// <summary>Gets the record's bytes, read-only; its fields are the properties below (spec §14).</summary>
    public ReadOnlySpan<byte> Record => _record;

    /// <summary>
    /// Gets the first 62 bytes of the Toolbox print record (<c>TPrint</c>), which Excel copies in and out around the
    /// system print dialogs.
    /// </summary>
    public ReadOnlySpan<byte> PrintRecord => _record.AsSpan(0, 62);

    /// <summary>Sets the start of the Toolbox print record.</summary>
    public void SetPrintRecord(ReadOnlySpan<byte> record)
    {
        if (record.Length != 62)
        {
            throw new ArgumentException("The print record's start is 62 bytes.", nameof(record));
        }

        record.CopyTo(_record);
    }

    /// <summary>
    /// Gets or sets the printable area's rectangle (offset 102), from which Excel works out the print width and the
    /// rows on a page.
    /// </summary>
    public (short Top, short Left, short Bottom, short Right) PrintableArea
    {
        get => ((short)GetWord(102), (short)GetWord(104), (short)GetWord(106), (short)GetWord(108));
        set
        {
            SetWord(102, (ushort)value.Top);
            SetWord(104, (ushort)value.Left);
            SetWord(106, (ushort)value.Bottom);
            SetWord(108, (ushort)value.Right);
        }
    }

    /// <summary>Gets or sets the page header, or null if there is none.</summary>
    public string? Header
    {
        get => _header;
        set => _header = PascalText.CheckOptional(value, nameof(value));
    }

    private string? _header;

    /// <summary>Gets or sets the page footer, or null if there is none.</summary>
    public string? Footer
    {
        get => _footer;
        set => _footer = PascalText.CheckOptional(value, nameof(value));
    }

    private string? _footer;

    /// <summary>Gets or sets the printer set-up message for serial printers, or null if there is none.</summary>
    public string? PrinterMessage
    {
        get => _printerMessage;
        set => _printerMessage = PascalText.CheckOptional(value, nameof(value));
    }

    private string? _printerMessage;

    /// <summary>Gets or sets the left margin in inches (spec §14, offset 62).</summary>
    public double LeftMargin { get => GetDouble(62); set => SetDouble(62, value); }

    /// <summary>Gets or sets the right margin in inches (offset 70).</summary>
    public double RightMargin { get => GetDouble(70); set => SetDouble(70, value); }

    /// <summary>Gets or sets the top margin in inches (offset 78).</summary>
    public double TopMargin { get => GetDouble(78); set => SetDouble(78, value); }

    /// <summary>Gets or sets the bottom margin in inches (offset 86).</summary>
    public double BottomMargin { get => GetDouble(86); set => SetDouble(86, value); }

    private double GetDouble(int offset) => BinaryPrimitives.ReadDoubleBigEndian(_record.AsSpan(offset));

    private void SetDouble(int offset, double value) => BinaryPrimitives.WriteDoubleBigEndian(_record.AsSpan(offset), value);

    /// <summary>Gets or sets whether row and column headings are printed.</summary>
    public bool PrintHeadings { get => _record[97] != 0; set => _record[97] = (byte)(value ? 1 : 0); }

    /// <summary>Gets or sets whether gridlines are printed.</summary>
    public bool PrintGridlines { get => _record[101] != 0; set => _record[101] = (byte)(value ? 1 : 0); }

    private ushort GetWord(int offset) => BinaryPrimitives.ReadUInt16BigEndian(_record.AsSpan(offset));

    private void SetWord(int offset, ushort value) => BinaryPrimitives.WriteUInt16BigEndian(_record.AsSpan(offset), value);

    /// <summary>Gets or sets the serial-printer left margin in characters.</summary>
    public ushort TtyLeftMargin { get => GetWord(110); set => SetWord(110, value); }

    /// <summary>Gets or sets the serial-printer print width in characters.</summary>
    public ushort TtyPrintWidth { get => GetWord(112); set => SetWord(112, value); }

    /// <summary>Gets or sets the serial-printer top margin in lines.</summary>
    public ushort TtyTopMargin { get => GetWord(114); set => SetWord(114, value); }

    /// <summary>Gets or sets the serial-printer print length in lines.</summary>
    public ushort TtyPrintLength { get => GetWord(116); set => SetWord(116, value); }
}
