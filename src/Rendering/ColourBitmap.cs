using System.Buffers.Binary;
using System.IO.Compression;

namespace MacExcelReader.Rendering;

/// <summary>
/// A picture in Excel 1.5's eight colours, as a colour Macintosh screen shows a chart (<see
/// cref="ChartRenderer.RenderColour"/>).
/// </summary>
public sealed class ColourBitmap
{
    private readonly byte[] _pixels;

    internal ColourBitmap(int width, int height, byte[] pixels)
    {
        Width = width;
        Height = height;
        _pixels = pixels;
    }

    /// <summary>Gets the width in pixels.</summary>
    public int Width { get; }

    /// <summary>Gets the height in pixels.</summary>
    public int Height { get; }

    /// <summary>Gets a pixel's colour. Pixels outside the picture read as white.</summary>
    public ExcelColor this[int x, int y]
        => (uint)x < (uint)Width && (uint)y < (uint)Height ? (ExcelColor)_pixels[y * Width + x] : ExcelColor.White;

    /// <summary>
    /// Gets the red, green and blue a Macintosh II at 256 colours shows a colour in (0xRRGGBB): the entry of its
    /// standard colour table that the Color Manager picks for the QuickDraw colour Excel 1.5 sets, as Excel's screen
    /// shows it (docs/Display.md, "Excel 1.5 in colour").
    /// </summary>
    public static int ScreenRgb(ExcelColor colour) => colour switch
    {
        ExcelColor.Black => 0x000000,
        ExcelColor.White => 0xFFFFFF,
        ExcelColor.Red => 0xDD0000,
        ExcelColor.Green => 0x008800,
        ExcelColor.Blue => 0x0000DD,
        ExcelColor.Yellow => 0xFFFF00,
        ExcelColor.Magenta => 0xFF0099,
        ExcelColor.Cyan => 0x0099FF,
        _ => throw new ArgumentOutOfRangeException(nameof(colour)),
    };

    /// <summary>Writes the picture as an indexed-colour PNG, each colour as <see cref="ScreenRgb"/> gives it.</summary>
    public void WritePng(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        Span<byte> header = stackalloc byte[13];
        BinaryPrimitives.WriteInt32BigEndian(header, Width);
        BinaryPrimitives.WriteInt32BigEndian(header[4..], Height);
        header[8] = 8;   // bit depth
        header[9] = 3;   // indexed colour
        header[10] = 0;  // deflate
        header[11] = 0;  // adaptive filtering
        header[12] = 0;  // no interlace

        const int Colours = 8;
        Span<byte> palette = stackalloc byte[3 * Colours];
        for (int i = 0; i < Colours; i++)
        {
            int rgb = ScreenRgb((ExcelColor)i);
            palette[3 * i] = (byte)(rgb >> 16);
            palette[3 * i + 1] = (byte)(rgb >> 8);
            palette[3 * i + 2] = (byte)rgb;
        }

        var data = new MemoryStream();
        using (var zlib = new ZLibStream(data, CompressionLevel.Optimal, leaveOpen: true))
        {
            for (int y = 0; y < Height; y++)
            {
                zlib.WriteByte(0);
                zlib.Write(_pixels.AsSpan(y * Width, Width));
            }
        }

        stream.Write([0x89, (byte)'P', (byte)'N', (byte)'G', 0x0D, 0x0A, 0x1A, 0x0A]);
        MonoBitmap.WriteChunk(stream, "IHDR"u8, header);
        MonoBitmap.WriteChunk(stream, "PLTE"u8, palette);
        MonoBitmap.WriteChunk(stream, "IDAT"u8, data.GetBuffer().AsSpan(0, (int)data.Length));
        MonoBitmap.WriteChunk(stream, "IEND"u8, []);
    }

    /// <summary>Gets the picture as an indexed-colour PNG.</summary>
    public byte[] ToPng()
    {
        var stream = new MemoryStream();
        WritePng(stream);
        return stream.ToArray();
    }
}
