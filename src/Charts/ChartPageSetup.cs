namespace MacExcelReader.Charts;

/// <summary>
/// A chart's page setup (spec §16.6): the start of the Toolbox print record, the margins as decimal numbers, and the
/// page header and footer in fixed 256-byte fields.
/// </summary>
public sealed class ChartPageSetup
{
    /// <summary>The size of the page setup's body in the file, after the word that says it is there.</summary>
    public const int BodySize = 664;

    /// <summary>The size of the Toolbox print record's start that the page setup holds.</summary>
    public const int PrintRecordSize = 62;

    private const int MarginsOffset = 120, HeaderOffset = 152, FooterOffset = 408, FieldSize = 256;

    private readonly byte[] _data;

    /// <summary>Creates an empty page setup: no print record, zero margins, and no header or footer.</summary>
    public ChartPageSetup()
        : this(new byte[BodySize])
    {
    }

    internal ChartPageSetup(byte[] body) => _data = body;

    /// <summary>
    /// Gets the first 62 bytes of the Toolbox print record (<c>TPrint</c>), which Excel copies in and out around the
    /// system print dialogs.
    /// </summary>
    public ReadOnlySpan<byte> PrintRecord => _data.AsSpan(0, PrintRecordSize);

    /// <summary>Sets the start of the Toolbox print record.</summary>
    public void SetPrintRecord(ReadOnlySpan<byte> record)
    {
        if (record.Length != PrintRecordSize)
        {
            throw new ArgumentException($"The print record's start is {PrintRecordSize} bytes.", nameof(record));
        }

        record.CopyTo(_data);
    }

    /// <summary>
    /// Gets or sets whether the chart is printed as large as the page allows (Page Setup's Fit to Page) rather than at
    /// its window's size (Screen Size): byte 32, where Save writes the flag over the print record (spec §16.6).
    /// </summary>
    public bool FitToPage { get => _data[32] != 0; set => _data[32] = (byte)(value ? 1 : 0); }

    /// <summary>Gets or sets the top margin in inches.</summary>
    public double TopMargin { get => GetMargin(0); set => SetMargin(0, value); }

    /// <summary>
    /// Gets or sets the height in inches the chart prints in, below the top margin: Page Setup's Print Height, in the
    /// place of a sheet's bottom margin (spec §16.6).
    /// </summary>
    public double PrintHeight { get => GetMargin(1); set => SetMargin(1, value); }

    /// <summary>Gets or sets the left margin in inches.</summary>
    public double LeftMargin { get => GetMargin(2); set => SetMargin(2, value); }

    /// <summary>
    /// Gets or sets the width in inches the chart prints in, right of the left margin: Page Setup's Print Width, in the
    /// place of a sheet's right margin (spec §16.6).
    /// </summary>
    public double PrintWidth { get => GetMargin(3); set => SetMargin(3, value); }

    /// <summary>Gets or sets the page header, at most 255 characters.</summary>
    public string Header { get => GetString(HeaderOffset); set => SetString(HeaderOffset, value); }

    /// <summary>Gets or sets the page footer, at most 255 characters.</summary>
    public string Footer { get => GetString(FooterOffset); set => SetString(FooterOffset, value); }

    /// <summary>Gets a copy of the body's bytes as the file holds them.</summary>
    public byte[] ToArray() => (byte[])_data.Clone();

    internal ReadOnlySpan<byte> Bytes => _data;

    private double GetMargin(int index) => MicrosoftDecimal.FromBytes(_data.AsSpan(MarginsOffset + 8 * index, 8)).ToDouble();

    private void SetMargin(int index, double value) => MicrosoftDecimal.FromDouble(value).ToBytes().CopyTo(_data, MarginsOffset + 8 * index);

    private string GetString(int offset) => MacRoman.GetString(_data.AsSpan(offset + 1, _data[offset]));

    private void SetString(int offset, string value)
    {
        ArgumentNullException.ThrowIfNull(value);
        if (value.Length > FieldSize - 1)
        {
            throw new ArgumentException("A page header or footer is at most 255 characters.", nameof(value));
        }

        var field = _data.AsSpan(offset, FieldSize);
        field.Clear();
        field[0] = (byte)MacRoman.GetBytes(value, field[1..]);
    }
}
