using System.Buffers.Binary;
using System.IO.Compression;

namespace MacExcelReader.Rendering;

/// <summary>
/// A picture in Excel 1.5's eight colours, as a Macintosh II's screen shows a window at its depth (<see
/// cref="ChartRenderer.RenderColour"/>, <see cref="ExcelRenderer.RenderColour"/>). On a screen of fewer than 4 bits a
/// pixel Excel draws in black and white only.
/// </summary>
public sealed class ColourBitmap
{
    /// <summary>The screen's depth in bits a pixel that the colour renderers take by default: 256 colours.</summary>
    public const int DefaultDepth = 8;

    /// <summary>
    /// The least depth at which Excel 1.5 draws in colour: on a screen of 1 or 2 bits a pixel (black and white, or 4
    /// greys) it draws as on the Mac Plus (docs/Display.md, "Excel 1.5 in colour").
    /// </summary>
    public const int ColourDepth = 4;

    private readonly byte[] _pixels;

    internal ColourBitmap(int width, int height, byte[] pixels, int depth)
    {
        Width = width;
        Height = height;
        _pixels = pixels;
        Depth = depth;
    }

    /// <summary>Gets the width in pixels.</summary>
    public int Width { get; }

    /// <summary>Gets the height in pixels.</summary>
    public int Height { get; }

    /// <summary>Gets the depth of the screen the picture is drawn for, in bits a pixel: 1, 2, 4 or 8.</summary>
    public int Depth { get; }

    /// <summary>Gets a pixel's colour. Pixels outside the picture read as white.</summary>
    public ExcelColor this[int x, int y]
        => (uint)x < (uint)Width && (uint)y < (uint)Height ? (ExcelColor)_pixels[y * Width + x] : ExcelColor.White;

    /// <summary>
    /// Gets the red, green and blue a Macintosh II at 256 colours shows a colour in (0xRRGGBB): the entry of its
    /// standard colour table that the Color Manager picks for the QuickDraw colour Excel 1.5 sets, as Excel's screen
    /// shows it (docs/Display.md, "Excel 1.5 in colour").
    /// </summary>
    public static int ScreenRgb(ExcelColor colour) => ScreenRgb(colour, DefaultDepth);

    /// <summary>
    /// Gets the red, green and blue a Macintosh II's screen of a depth shows a colour in (0xRRGGBB): the entry of the
    /// depth's standard colour table that the Color Manager picks for the QuickDraw colour Excel 1.5 sets. At 4 bits a
    /// pixel the 16-colour table has colours of its own, such as a dark green for green; at 1 and 2 bits Excel draws only
    /// black and white (docs/Display.md, "Excel 1.5 in colour").
    /// </summary>
    /// <param name="colour">The colour.</param>
    /// <param name="depth">The screen's depth in bits a pixel: 1, 2, 4 or 8.</param>
    /// <exception cref="ArgumentOutOfRangeException">The depth is not 1, 2, 4 or 8, or below 4 bits the colour is
    /// neither black nor white, which Excel does not draw there.</exception>
    public static int ScreenRgb(ExcelColor colour, int depth)
    {
        CheckDepth(depth);
        return colour switch
        {
            ExcelColor.Black => 0x000000,
            ExcelColor.White => 0xFFFFFF,
            _ when depth < ColourDepth => throw new ArgumentOutOfRangeException(nameof(colour), colour, "Excel 1.5 draws only black and white on a screen of fewer than 4 bits a pixel."),
            ExcelColor.Red => depth == ColourDepth ? 0xDD0806 : 0xDD0000,
            ExcelColor.Green => depth == ColourDepth ? 0x006411 : 0x008800,
            ExcelColor.Blue => depth == ColourDepth ? 0x0000D4 : 0x0000DD,
            ExcelColor.Yellow => depth == ColourDepth ? 0xFCF305 : 0xFFFF00,
            ExcelColor.Magenta => depth == ColourDepth ? 0xF20884 : 0xFF0099,
            ExcelColor.Cyan => depth == ColourDepth ? 0x02ABEA : 0x0099FF,
            _ => throw new ExcelFormatException($"The colour {(int)colour} is not one Excel defines."),
        };
    }

    internal static void CheckDepth(int depth)
    {
        if (depth is not (1 or 2 or ColourDepth or DefaultDepth))
        {
            throw new ArgumentOutOfRangeException(nameof(depth), depth, "A Macintosh II's screen has 1, 2, 4 or 8 bits a pixel.");
        }
    }

    /// <summary>
    /// Writes the picture as an indexed-colour PNG, each colour as <see cref="ScreenRgb(ExcelColor, int)"/> gives it at
    /// the picture's depth: a palette of black and white below 4 bits a pixel.
    /// </summary>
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

        int colours = Depth < ColourDepth ? 2 : ExcelColours;
        Span<byte> palette = stackalloc byte[3 * colours];
        for (int i = 0; i < colours; i++)
        {
            int rgb = ScreenRgb((ExcelColor)i, Depth);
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

    // Excel 1.5's colours, black and white first.
    private const int ExcelColours = 8;

    /// <summary>Gets the picture as an indexed-colour PNG.</summary>
    public byte[] ToPng()
    {
        var stream = new MemoryStream();
        WritePng(stream);
        return stream.ToArray();
    }
}
