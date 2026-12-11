using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader.Rendering;

/// <summary>
/// A Macintosh bitmap font of one family and size, read from a <c>FONT</c> resource (Inside Macintosh, "The Font
/// Manager"), drawn as QuickDraw draws text in its plain, bold and italic styles.
/// </summary>
public sealed class MacBitmapFont
{
    // Each glyph's rows as bits from the top of a ulong (glyphs are at most 64 pixels wide), Height rows per glyph,
    // in Mac Roman order; characters the font lacks use its missing-character glyph.
    private readonly ulong[] _rows;
    private readonly byte[] _imageWidths = new byte[256];
    private readonly sbyte[] _origins = new sbyte[256];

    // Advance widths in 16.16 fixed point: whole pixels for a real size, fractions for a scaled one.
    private readonly int[] _advances = new int[256];

    private MacBitmapFont(int family, int size, int ascent, int descent, int leading, int height, ulong[] rows, bool isReal)
    {
        Family = family;
        Size = size;
        Ascent = ascent;
        Descent = descent;
        Leading = leading;
        Height = height;
        _rows = rows;
        IsReal = isReal;
    }

    /// <summary>Gets the font family number: 0 Chicago, 2 New York, 3 Geneva, 4 Monaco and so on.</summary>
    public int Family { get; }

    /// <summary>Gets the size in points.</summary>
    public int Size { get; }

    /// <summary>Gets the ascent: how many pixels the font reaches above its baseline.</summary>
    public int Ascent { get; }

    /// <summary>Gets the descent: how many pixels the font reaches below its baseline.</summary>
    public int Descent { get; }

    /// <summary>Gets the leading: the pixels the font asks for between lines.</summary>
    public int Leading { get; }

    /// <summary>Gets the widest character's width in pixels (the font's <c>widMax</c>, as <c>GetFontInfo</c> gives it).</summary>
    public int WidMax { get; private init; }

    /// <summary>Gets whether the size came from a bitmap of its own, rather than being scaled from another size.</summary>
    public bool IsReal { get; }

    // Rows in each glyph's image: the font rectangle's height.
    private int Height { get; }

    // The font's kernMax: how far left of the pen its glyphs reach, at most 0.
    private int KernMax { get; init; }

    /// <summary>
    /// Reads a <c>FONT</c> or <c>NFNT</c> resource.
    /// </summary>
    /// <param name="family">The family number (the resource ID ÷ 128 for a <c>FONT</c>).</param>
    /// <param name="size">The size (the resource ID mod 128 for a <c>FONT</c>).</param>
    /// <param name="resource">The resource's data.</param>
    /// <param name="rom">The ROM whose QuickDraw draws the font: the Mac II's slants italic from further left.</param>
    public static MacBitmapFont Read(int family, int size, ReadOnlySpan<byte> resource, MacRom rom = MacRom.Rom128K)
    {
        if (resource.Length < 26)
        {
            throw new ExcelFormatException("A FONT resource has a 26-byte header.");
        }

        int firstChar = Word(resource, 2), lastChar = Word(resource, 4);
        int widMax = Word(resource, 6), kernMax = Word(resource, 8);
        int rectHeight = Word(resource, 14);
        int owTableOffset = 16 + 2 * (Word(resource, 16) & 0xFFFF);
        int ascent = Word(resource, 18), descent = Word(resource, 20), leading = Word(resource, 22), rowWords = Word(resource, 24);
        if (firstChar < 0 || lastChar > 255 || lastChar < firstChar || rectHeight is <= 0 or > 255 || rowWords <= 0)
        {
            throw new ExcelFormatException("A FONT resource's header is not valid.");
        }

        int strikeOffset = 26;
        int rowBytes = 2 * rowWords;
        int locOffset = strikeOffset + rowBytes * rectHeight;
        int glyphs = lastChar - firstChar + 2;   // the characters and the missing-character glyph
        if (locOffset + 2 * (glyphs + 1) > resource.Length || owTableOffset + 2 * glyphs > resource.Length)
        {
            throw new ExcelFormatException("A FONT resource's tables run past its end.");
        }

        var font = new MacBitmapFont(family, size, ascent, descent, leading, rectHeight, new ulong[256 * rectHeight], isReal: true) { WidMax = widMax, KernMax = kernMax, _rom = rom };
        var strike = resource.Slice(strikeOffset, rowBytes * rectHeight);
        int missing = glyphs - 1;
        for (int c = 0; c < 256; c++)
        {
            int glyph = c >= firstChar && c <= lastChar && Word(resource, owTableOffset + 2 * (c - firstChar)) != -1 ? c - firstChar : missing;
            int offsetWidth = Word(resource, owTableOffset + 2 * glyph);
            if (offsetWidth == -1)
            {
                continue;   // no missing-character glyph either: nothing drawn, no advance
            }

            int location = Word(resource, locOffset + 2 * glyph) & 0xFFFF;
            int imageWidth = (Word(resource, locOffset + 2 * glyph + 2) & 0xFFFF) - location;
            if (imageWidth is < 0 or > 64 || location + imageWidth > rowBytes * 8)
            {
                throw new ExcelFormatException("A FONT resource's glyph lies outside its strike.");
            }

            font._imageWidths[c] = (byte)imageWidth;
            font._origins[c] = (sbyte)(kernMax + ((offsetWidth >> 8) & 0xFF));
            font._advances[c] = (offsetWidth & 0xFF) << 16;
            for (int row = 0; row < rectHeight; row++)
            {
                font._rows[c * rectHeight + row] = ReadStrikeBits(strike.Slice(row * rowBytes, rowBytes), location, imageWidth);
            }
        }

        return font;
    }

    private static int Word(ReadOnlySpan<byte> resource, int offset) => (uint)offset + 2 <= (uint)resource.Length
        ? BinaryPrimitives.ReadInt16BigEndian(resource[offset..])
        : throw new ExcelFormatException("A FONT resource runs past its end.");

    // Reads `count` bits of a strike row from bit `location`, into the top of a ulong.
    private static ulong ReadStrikeBits(ReadOnlySpan<byte> row, int location, int count)
    {
        ulong bits = 0;
        for (int i = 0; i < count; i++)
        {
            int bit = location + i;
            if ((row[bit >> 3] & (0x80 >> (bit & 7))) != 0)
            {
                bits |= 1UL << (63 - i);
            }
        }

        return bits;
    }

    /// <summary>
    /// Makes a size the System has no bitmap for from this one, as the Mac Plus ROM does (docs/Display.md): the Font
    /// Manager's scale is numer ÷ 256 (<see cref="MacFontScale"/>), the ascent, descent and leading scale to the nearest
    /// pixel, widths add up at this size before they are scaled, and text is drawn at this size and stretched.
    /// </summary>
    internal MacBitmapFont Scale(int size, MacRom rom = MacRom.Rom128K)
    {
        int numer = MacFontScale.Numer(size, Size, rom);
        return new MacBitmapFont(Family, size, MacFontScale.Metric(Ascent, numer, rom), MacFontScale.Metric(Descent, numer, rom),
            MacFontScale.Metric(Leading, numer, rom), Height, _rows, isReal: false)
        {
            WidMax = MacFontScale.Metric(WidMax, numer, rom),
            _source = this,
            _numer = numer,
            _rom = rom,
        };
    }

    // The bitmap font a scaled size is drawn from, and the Font Manager's numer for it (over 256).
    private MacBitmapFont? _source;
    private int _numer;

    // The ROM whose DrText draws the font: how it slants italic, and how it stretches a scaled size.
    private MacRom _rom;

    // Draws text in a scaled size as QuickDraw's DrText does when the Font Manager asks for stretching.
    private int DrawScaled(MacBitmapFont source, MonoBitmap target, int x, int baseline, ReadOnlySpan<char> text, bool bold, bool italic,
        int clipLeft, int clipTop, int clipRight, int clipBottom)
        => source.DrawStretched(target, x, baseline, text, bold, italic, _numer, _numer, clipLeft, clipTop, clipRight, clipBottom, _rom);

    /// <summary>
    /// Draws text in this font stretched by <paramref name="numerH"/> ÷ 256 across and <paramref name="numerV"/> ÷ 256
    /// down, as QuickDraw's DrText does when the Font Manager's scale is not 1 (Mac Plus ROM; DrawText.a in Apple's
    /// QuickDraw source), and returns the pen's advance. DrText draws the text at this size, from the pen, into a buffer
    /// as tall as the font's rectangle and as wide as the text plus 32 pixels of slop for bold and italic; maps that
    /// rectangle to the new size with MapRect; and copies the buffer into the mapped rectangle with StretchBits, which
    /// ORs together the source rows, and the source columns, that fall into one destination row or column. The 64K ROM's
    /// StretchBits steps across as it steps down; the Mac II's DrText stretches only the text's own rectangle, from
    /// kernMax left of the pen to its width right of it (<paramref name="rom"/>).
    /// </summary>
    internal int DrawStretched(MonoBitmap target, int x, int baseline, ReadOnlySpan<char> text, bool bold, bool italic, int numerH, int numerV,
        int clipLeft, int clipTop, int clipRight, int clipBottom, MacRom rom = MacRom.Rom128K)
    {
        // StdTxMeas: this font's widths, a pixel more each for bold, added up unscaled.
        int unscaled = MeasureText(text, bold);
        int advance = MacFontScale.Width(unscaled, numerH);
        // The source rectangle, from the pen: the Mac II's DrText takes the text's own, widened for italic's slant
        // ((ascent − 1) ÷ 2 right of the width, descent ÷ 2 further left); the others take the width and 32 pixels.
        int srcLeft = 0, srcWidth = unscaled + 32, srcHeight = Height;
        if (rom == MacRom.MacII)
        {
            srcLeft = KernMax - (italic ? Descent >> 1 : 0);
            srcWidth = unscaled + (italic ? (Ascent - 1) >> 1 : 0) - srcLeft;
        }

        int srcTop = baseline - Ascent;

        // MapRect moves each edge's distance from the pen by numer ÷ 256, rounded to the nearest pixel.
        int dstLeft = x + MacFontScale.Round(srcLeft, numerH), dstRight = x + MacFontScale.Round(srcLeft + srcWidth, numerH);
        int dstTop = baseline + MacFontScale.Round(srcTop - baseline, numerV);
        int dstBottom = baseline + MacFontScale.Round(srcTop + srcHeight - baseline, numerV);
        int dstWidth = dstRight - dstLeft, dstHeight = dstBottom - dstTop;

        // StretchBits draws only inside the destination rectangle, the clip rectangle and the target.
        int minLeft = Math.Max(Math.Max(clipLeft, 0), dstLeft), minRight = Math.Min(Math.Min(clipRight, target.Width), dstRight);
        int minTop = Math.Max(Math.Max(clipTop, 0), dstTop), minBottom = Math.Min(Math.Min(clipBottom, target.Height), dstBottom);
        if (minLeft >= minRight || minTop >= minBottom || dstWidth <= 0 || dstHeight <= 0)
        {
            return advance;
        }

        // The buffer, with column 0 at the pen: pixels kerned left of the pen are not copied.
        const int margin = 64;
        var buffer = new MonoBitmap(srcWidth + margin, srcHeight);
        DrawText(buffer, margin - srcLeft, Ascent, text, bold, italic);

        // Horizontally StretchBits picks a routine from FixRatio's fraction of the smaller width over the larger
        // (SetupStretch). The general ones step a 16-bit error term, starting at half the fraction, by the fraction:
        // when shrinking (SHRINK) each source column goes to the destination column the carries have reached, and when
        // stretching (STRETCH) each destination column takes the source column they have reached. The fast routines for
        // exact ratios repeat each source column 2, 3, 4, 6, 8, 16 or any multiple of 8 times, and stretch to 1.5 times
        // by giving each 4 source columns 1, 2, 1 and 2 destination columns (ONE.5). Shrinking to ½, ¼ and ¾ has fast
        // routines too, which give what SHRINK gives.
        bool shrinking = dstWidth < srcWidth;
        int ratio = (int)(shrinking ? MacFontScale.FixRatio(dstWidth, srcWidth) : MacFontScale.FixRatio(srcWidth, dstWidth)) & 0xFFFF;
        int repeat = dstWidth == srcWidth ? 1 : shrinking ? 0 : ratio switch
        {
            0x8000 => 2,
            0x5555 => 3,
            0x4000 => 4,
            0x2AAA => 6,
            0x2000 => 8,
            0x1000 => 16,
            _ => dstWidth % srcWidth == 0 && dstWidth / srcWidth % 8 == 0 ? dstWidth / srcWidth : 0,
        };
        int[]? columns = rom == MacRom.Rom64K ? ColumnsOf64KRom(srcWidth, dstWidth) : null;
        int Step(int i) => columns is not null ? columns[i]
            : repeat > 0 ? i / repeat
            : !shrinking && ratio == 0xAAAA ? i / 6 * 4 + (0b11_11_10_01_01_00 >> (i % 6 * 2) & 3)
            : (int)(((ratio >> 1) + (long)i * ratio) >> 16);

        // Vertically a DDA with an error term starting at minus half the source height: each destination row is the
        // OR of the source rows read since the last, and is repeated while the error stays at or above zero. Rows are
        // packed bits, the leftmost pixel in a byte's top bit, as the bitmaps hold them.
        int srcBytes = (srcWidth + 7) >> 3, dstBytes = (dstWidth + 7) >> 3;
        byte[]? rented = srcBytes + dstBytes > 512 ? System.Buffers.ArrayPool<byte>.Shared.Rent(srcBytes + dstBytes) : null;
        Span<byte> scratch = rented is null ? stackalloc byte[srcBytes + dstBytes] : rented.AsSpan(0, srcBytes + dstBytes);
        Span<byte> row = scratch[..srcBytes], dstRow = scratch[srcBytes..];
        var source = buffer.Bits.AsSpan();
        int stride = buffer.Stride;
        int error = -(srcHeight >> 1), sourceRow = 0, vertical = dstTop;
        try
        {
            while (sourceRow < srcHeight)
            {
                row.Clear();
                do
                {
                    // The buffer's column `margin` is the pen, a whole number of bytes in.
                    var bits = source.Slice(sourceRow * stride + (margin >> 3), srcBytes);
                    for (int b = 0; b < srcBytes; b++)
                    {
                        row[b] |= bits[b];
                    }

                    sourceRow++;
                    error += dstHeight;
                }
                while (error <= 0 && sourceRow < srcHeight);

                dstRow.Clear();
                if (shrinking)
                {
                    for (int b = 0; b < srcBytes; b++)
                    {
                        for (int bits = row[b]; bits != 0; bits &= bits - 1)
                        {
                            int i = (b << 3) + 7 - System.Numerics.BitOperations.TrailingZeroCount(bits);
                            if (i < srcWidth)
                            {
                                int column = Step(i);
                                dstRow[column >> 3] |= (byte)(0x80 >> (column & 7));
                            }
                        }
                    }
                }
                else
                {
                    for (int i = minLeft - dstLeft; i < minRight - dstLeft; i++)
                    {
                        int column = Step(i);
                        if (column < srcWidth && (row[column >> 3] & (0x80 >> (column & 7))) != 0)
                        {
                            dstRow[i >> 3] |= (byte)(0x80 >> (i & 7));
                        }
                    }
                }

                do
                {
                    if (vertical >= minTop)
                    {
                        for (int start = minLeft - dstLeft; start < minRight - dstLeft; start += 64)
                        {
                            int count = Math.Min(64, minRight - dstLeft - start);
                            target.OrBits(dstLeft + start, vertical, ReadBits(dstRow, start, count), count, minLeft, minRight);
                        }
                    }

                    if (++vertical >= minBottom)
                    {
                        return advance;
                    }

                    error -= srcHeight;
                }
                while (error >= 0);
            }
        }
        finally
        {
            if (rented is not null)
            {
                System.Buffers.ArrayPool<byte>.Shared.Return(rented);
            }
        }

        return advance;
    }

    // How the 64K ROM's StretchBits maps columns across a row: for shrinking, the destination column of each source
    // column; for stretching, the source column of each destination column. Equal widths copy, and a third ORs each
    // three source columns; otherwise an error term starts at minus half the source width (rounded down) and each
    // source column adds the destination width: columns are ORed while it is below 0, then a destination column is
    // written, and written again while subtracting the source width leaves it above 0. A double gives the same.
    private static int[] ColumnsOf64KRom(int srcWidth, int dstWidth)
    {
        bool shrinking = dstWidth < srcWidth;
        var columns = new int[shrinking ? srcWidth : dstWidth];
        if (dstWidth * 3 == srcWidth)
        {
            for (int i = 0; i < columns.Length; i++)
            {
                columns[i] = i / 3;
            }

            return columns;
        }

        int error = -(srcWidth >> 1), source = 0, destination = 0;
        while (source < srcWidth && destination < dstWidth)
        {
            int first = source;
            do
            {
                if (shrinking)
                {
                    columns[source] = destination;
                }

                source++;
                error += dstWidth;
            }
            while (error < 0 && source < srcWidth);

            do
            {
                if (!shrinking)
                {
                    columns[destination] = first;
                }

                destination++;
                error -= srcWidth;
            }
            while (error > 0 && destination < dstWidth);
        }

        return columns;
    }

    // Up to 64 bits of a packed row from bit `start`, into the top bits of the result.
    private static ulong ReadBits(ReadOnlySpan<byte> row, int start, int count)
    {
        ulong bits = 0;
        int index = start >> 3, shift = start & 7;
        for (int i = 0; i < 9 && index + i < row.Length; i++)
        {
            int at = 56 - 8 * i + shift;
            bits |= at >= 0 ? (ulong)row[index + i] << at : (ulong)row[index + i] >> -at;
        }

        return count >= 64 ? bits : bits & (ulong.MaxValue << (64 - count));
    }

    /// <summary>
    /// Gets the width of text in pixels, as QuickDraw's <c>TextWidth</c> gives it: bold adds a pixel per character, and
    /// in a scaled size the bitmap's widths add up before the total is scaled and rounded down.
    /// </summary>
    public int MeasureText(ReadOnlySpan<char> text, bool bold = false)
        => MeasureTextCore(text, bold);

    /// <summary>A character's advance width in whole pixels, as the font's width table has it.</summary>
    internal int AdvanceWidth(byte c) => _advances[c] >> 16;

    private int MeasureTextCore(ReadOnlySpan<char> text, bool bold)
    {
        if (_source is { } source)
        {
            // TextWidth adds up the bitmap's widths (a pixel more each for bold) and scales the total, rounding down.
            return MacFontScale.Width(source.MeasureText(text, bold), _numer);
        }

        int width = 0;
        foreach (char c in text)
        {
            width += _advances[MacRoman.GetByte(c)];
        }

        return (width >> 16) + (bold ? text.Length : 0);
    }

    /// <summary>
    /// Draws text with its baseline at <paramref name="baseline"/>, starting at <paramref name="x"/>, and returns the
    /// width it advanced. Pixels outside the clip rectangle (left and top inclusive, right and bottom exclusive) stay
    /// as they were. Bold smears each glyph a pixel to the right and widens it by one; italic slants each row right
    /// by half its height above the bottom of the font's rectangle (on the Mac II, less half the descent).
    /// </summary>
    public int DrawText(MonoBitmap target, int x, int baseline, ReadOnlySpan<char> text, bool bold = false, bool italic = false)
        => DrawText(target, x, baseline, text, bold, italic, 0, 0, target.Width, target.Height);

    /// <inheritdoc cref="DrawText(MonoBitmap, int, int, ReadOnlySpan{char}, bool, bool)"/>
    public int DrawText(MonoBitmap target, int x, int baseline, ReadOnlySpan<char> text, bool bold, bool italic,
        int clipLeft, int clipTop, int clipRight, int clipBottom)
    {
        ArgumentNullException.ThrowIfNull(target);
        if (_source is { } source)
        {
            return DrawScaled(source, target, x, baseline, text, bold, italic, clipLeft, clipTop, clipRight, clipBottom);
        }

        int top = baseline - Ascent;
        int firstRow = Math.Max(0, clipTop - top);
        int lastRow = Math.Min(Height, clipBottom - top);
        int pen = x << 16;
        foreach (char ch in text)
        {
            byte c = MacRoman.GetByte(ch);
            int glyphX = (pen >> 16) + _origins[c];
            int width = _imageWidths[c];
            for (int row = firstRow; row < lastRow; row++)
            {
                ulong bits = _rows[c * Height + row];
                if (bits == 0)
                {
                    continue;
                }

                int count = width;
                if (bold)
                {
                    bits |= bits >> 1;
                    count++;
                }

                // QuickDraw's italic: a row moves right by half its distance from the bottom row of the font's
                // rectangle, rounded down. The Mac II's DrText starts the text half the descent, rounded down, further
                // left, so the descent's rows lean left of the pen.
                int slant = italic ? ((Height - 1 - row) >> 1) - (_rom == MacRom.MacII ? Descent >> 1 : 0) : 0;
                target.OrBits(glyphX + slant, top + row, bits, Math.Min(64, count), clipLeft, clipRight);
            }

            pen += _advances[c] + (bold ? 1 << 16 : 0);
        }

        return (pen >> 16) - x;
    }
}
