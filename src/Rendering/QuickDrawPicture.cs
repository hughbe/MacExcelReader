using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader.Rendering;

/// <summary>A QuickDraw rectangle: top and left inclusive, bottom and right exclusive.</summary>
internal readonly record struct QdRect(int Top, int Left, int Bottom, int Right)
{
    public int Width => Right - Left;

    public int Height => Bottom - Top;

    public bool IsEmpty => Bottom <= Top || Right <= Left;

    public QdRect Intersect(QdRect other) => new(Math.Max(Top, other.Top), Math.Max(Left, other.Left), Math.Min(Bottom, other.Bottom), Math.Min(Right, other.Right));

    public QdRect Offset(int dh, int dv) => new(Top + dv, Left + dh, Bottom + dv, Right + dh);

    public QdRect Inset(int dh, int dv) => new(Top + dv, Left + dh, Bottom - dv, Right - dh);
}

/// <summary>
/// Plays a version 1 QuickDraw picture into a black-and-white bitmap as the Mac Plus ROM's <c>DrawPicture</c> does
/// when the destination rectangle differs from the picture's frame (docs/Display.md, "Printing and Print Preview"): points are
/// mapped with <c>MapPt</c>, rectangles and clip regions with <c>MapRect</c>, a recorded pen size with <c>ScalePt</c>,
/// and text is drawn through the System's <c>StdText</c> with the frame and destination sizes as its scale, which the
/// Font Manager turns into a bitmap size and a stretch.
/// </summary>
internal sealed class QuickDrawPicture
{
    // Pen modes.
    private const int PatCopy = 8, PatOr = 9, PatXor = 10, PatBic = 11;

    private readonly MonoBitmap _target;
    private readonly int _offsetX, _offsetY, _patternX, _patternY;
    private readonly MacFontSet _fonts;
    private readonly QdRect _from, _to, _userClip;

    // The port's state as the picture sets it, starting from DrawPicture's defaults. The clip starts as an empty
    // region, so nothing is drawn until the picture's first clip.
    private QdRect _clip;
    private int _txFont, _txFace, _txMode = 1, _txSize, _pnMode = PatCopy;
    private int _penWidth = 1, _penHeight = 1;
    private ulong _pnPat = ulong.MaxValue, _fillPat = ulong.MaxValue, _bkPat;

    // The play state: the pen and text locations in the picture's coordinates, and the last rectangle.
    private int _penH, _penV, _textH, _textV;
    private QdRect _lastRect;

    private QuickDrawPicture(MonoBitmap target, int offsetX, int offsetY, int patternX, int patternY, MacFontSet fonts, QdRect from, QdRect to, QdRect userClip)
    {
        _target = target;
        _offsetX = offsetX;
        _offsetY = offsetY;
        _patternX = patternX;
        _patternY = patternY;
        _fonts = fonts;
        _from = from;
        _to = to;
        _userClip = userClip;
    }

    /// <summary>
    /// Draws a picture into <paramref name="destination"/>, a rectangle in local coordinates, clipped to
    /// <paramref name="clip"/>. A local point (h, v) is the target's pixel (h + offsetX, v + offsetY), and a pattern's
    /// top left corner falls on the local point (−patternX, −patternY): QuickDraw lines patterns up with the port's
    /// coordinates, which SetOrigin moves.
    /// </summary>
    public static void Draw(ReadOnlySpan<byte> picture, MonoBitmap target, int offsetX, int offsetY, int patternX, int patternY,
        QdRect destination, QdRect clip, MacFontSet fonts)
    {
        if (picture.Length < 10 || destination.IsEmpty)
        {
            return;
        }

        var frame = new QdRect(Word(picture, 2), Word(picture, 4), Word(picture, 6), Word(picture, 8));
        if (frame.IsEmpty)
        {
            return;
        }

        new QuickDrawPicture(target, offsetX, offsetY, patternX, patternY, fonts, frame, destination, clip).Play(picture[10..]);
    }

    private static short Word(ReadOnlySpan<byte> data, int offset) => BinaryPrimitives.ReadInt16BigEndian(data[offset..]);

    private void Play(ReadOnlySpan<byte> data)
    {
        int p = 0;
        while (p < data.Length)
        {
            int op = data[p++];
            switch (op)
            {
                case 0xFF:
                    return;
                case 0x00:
                    break;
                case 0x11:
                    p++;
                    break;
                case 0x01:
                {
                    // A region: its size, its bounding box and, for a region that is not a rectangle, its inversion
                    // points. Excel clips only to rectangles.
                    int size = (ushort)Word(data, p);
                    var box = new QdRect(Word(data, p + 2), Word(data, p + 4), Word(data, p + 6), Word(data, p + 8));
                    _clip = MapRect(box).Intersect(_userClip);
                    p += size;
                    break;
                }

                case 0x02:
                    _bkPat = BinaryPrimitives.ReadUInt64BigEndian(data[p..]);
                    p += 8;
                    break;
                case 0x03:
                    _txFont = Word(data, p);
                    p += 2;
                    break;
                case 0x04:
                    _txFace = data[p++];
                    break;
                case 0x05:
                    _txMode = Word(data, p);
                    p += 2;
                    break;
                case 0x06:
                    p += 4;
                    break;
                case 0x07:
                    _penHeight = ScalePt(Word(data, p), _from.Height, _to.Height);
                    _penWidth = ScalePt(Word(data, p + 2), _from.Width, _to.Width);
                    p += 4;
                    break;
                case 0x08:
                    _pnMode = Word(data, p);
                    p += 2;
                    break;
                case 0x09:
                    _pnPat = BinaryPrimitives.ReadUInt64BigEndian(data[p..]);
                    p += 8;
                    break;
                case 0x0A:
                    _fillPat = BinaryPrimitives.ReadUInt64BigEndian(data[p..]);
                    p += 8;
                    break;
                case 0x0B or 0x0C or 0x0E or 0x0F:
                    p += 4;
                    break;
                case 0x0D:
                    _txSize = Word(data, p);
                    p += 2;
                    break;
                case 0x10:
                    p += 8;
                    break;
                case >= 0x20 and <= 0x23:
                {
                    // Lines: from a recorded point or from where the last ended, to a point or by two signed bytes.
                    if ((op & 1) == 0)
                    {
                        _penV = Word(data, p);
                        _penH = Word(data, p + 2);
                        p += 4;
                    }

                    int toV, toH;
                    if ((op & 2) == 0)
                    {
                        toV = Word(data, p);
                        toH = Word(data, p + 2);
                        p += 4;
                    }
                    else
                    {
                        toH = _penH + (sbyte)data[p];
                        toV = _penV + (sbyte)data[p + 1];
                        p += 2;
                    }

                    Line(MapH(_penH), MapV(_penV), MapH(toH), MapV(toV));
                    _penH = toH;
                    _penV = toV;
                    break;
                }

                case >= 0x28 and <= 0x2B:
                {
                    switch (op)
                    {
                        case 0x28:
                            _textV = Word(data, p);
                            _textH = Word(data, p + 2);
                            p += 4;
                            break;
                        case 0x29:
                            _textH += data[p++];
                            break;
                        case 0x2A:
                            _textV += data[p++];
                            break;
                        default:
                            _textH += data[p++];
                            _textV += data[p++];
                            break;
                    }

                    int count = data[p++];
                    Text(MapH(_textH), MapV(_textV), MacRoman.GetString(data.Slice(p, count)));
                    p += count;
                    break;
                }

                case >= 0x30 and <= 0x34:
                    _lastRect = new QdRect(Word(data, p), Word(data, p + 2), Word(data, p + 4), Word(data, p + 6));
                    p += 8;
                    Rect(op - 0x30, MapRect(_lastRect));
                    break;
                case >= 0x38 and <= 0x3C:
                    Rect(op - 0x38, MapRect(_lastRect));
                    break;
                case >= 0x40 and <= 0x44 or >= 0x50 and <= 0x54:
                    // Rounded rectangles and ovals, which Excel's pages do not use.
                    p += 8;
                    break;
                case >= 0x60 and <= 0x64:
                    p += 12;
                    break;
                case >= 0x68 and <= 0x6C:
                    p += 4;
                    break;
                case >= 0x70 and <= 0x74 or >= 0x80 and <= 0x84:
                    p += (ushort)Word(data, p);
                    break;
                case 0xA0:
                    p += 2;
                    break;
                case 0xA1:
                    p += 4 + (ushort)Word(data, p + 2);
                    break;
                default:
                    // An opcode Excel's pages never hold, such as a bitmap: stop rather than misread what follows.
                    return;
            }
        }
    }

    // MapPt: a coordinate's distance from the frame's edge times the destination's size over the frame's, rounded to
    // the nearest whole number (halves away from the edge).
    private int MapH(int h) => Map(h, _from.Left, _from.Width, _to.Left, _to.Width);

    private int MapV(int v) => Map(v, _from.Top, _from.Height, _to.Top, _to.Height);

    private static int Map(int value, int fromStart, int fromSize, int toStart, int toSize)
    {
        int d = value - fromStart;
        if (fromSize == toSize)
        {
            return d + toStart;
        }

        int magnitude = (int)(((uint)Math.Abs(d) * (uint)toSize + (uint)(fromSize >> 1)) / (uint)fromSize);
        return (d < 0 ? -magnitude : magnitude) + toStart;
    }

    private QdRect MapRect(QdRect r) => new(MapV(r.Top), MapH(r.Left), MapV(r.Bottom), MapH(r.Right));

    // ScalePt: a pen size scaled the same way, but never below 1 unless it was 0.
    private static int ScalePt(int value, int fromSize, int toSize)
    {
        if (fromSize == toSize)
        {
            return value;
        }

        if (value <= 0)
        {
            return 0;
        }

        return Math.Max(1, (int)(((uint)value * (uint)toSize + (uint)(fromSize >> 1)) / (uint)fromSize));
    }

    // StdLine with the pen: Excel's lines are all horizontal or vertical, each covering the pen's rectangle at every
    // point from one end to the other.
    private void Line(int h1, int v1, int h2, int v2)
    {
        if (h1 == h2 || v1 == v2)
        {
            PenRect(new QdRect(Math.Min(v1, v2), Math.Min(h1, h2), Math.Max(v1, v2) + _penHeight, Math.Max(h1, h2) + _penWidth), _pnPat, _pnMode);
            return;
        }

        // A sloping line, stepped along its longer axis.
        int steps = Math.Max(Math.Abs(h2 - h1), Math.Abs(v2 - v1));
        for (int i = 0; i <= steps; i++)
        {
            int h = h1 + (int)Math.Round((h2 - h1) * (double)i / steps, MidpointRounding.AwayFromZero);
            int v = v1 + (int)Math.Round((v2 - v1) * (double)i / steps, MidpointRounding.AwayFromZero);
            PenRect(new QdRect(v, h, v + _penHeight, h + _penWidth), _pnPat, _pnMode);
        }
    }

    // StdRect's verbs: frame, paint, erase, invert, fill.
    private void Rect(int verb, QdRect r)
    {
        switch (verb)
        {
            case 0:
                if (r.Width < 2 * _penWidth || r.Height < 2 * _penHeight)
                {
                    PenRect(r, _pnPat, _pnMode);
                    break;
                }

                PenRect(r with { Bottom = r.Top + _penHeight }, _pnPat, _pnMode);
                PenRect(r with { Top = r.Bottom - _penHeight }, _pnPat, _pnMode);
                PenRect(new QdRect(r.Top + _penHeight, r.Left, r.Bottom - _penHeight, r.Left + _penWidth), _pnPat, _pnMode);
                PenRect(new QdRect(r.Top + _penHeight, r.Right - _penWidth, r.Bottom - _penHeight, r.Right), _pnPat, _pnMode);
                break;
            case 1:
                PenRect(r, _pnPat, _pnMode);
                break;
            case 2:
                PenRect(r, _bkPat, PatCopy);
                break;
            case 3:
                PenRect(r, ulong.MaxValue, PatXor);
                break;
            default:
                PenRect(r, _fillPat, PatCopy);
                break;
        }
    }

    // Transfers a pattern into a rectangle, clipped, in one of the pattern modes.
    private void PenRect(QdRect r, ulong pattern, int mode)
    {
        var c = r.Intersect(_clip);
        for (int v = c.Top; v < c.Bottom; v++)
        {
            byte row = (byte)(pattern >> (8 * (7 - ((v + _patternY) & 7))));
            for (int h = c.Left; h < c.Right; h++)
            {
                bool bit = (row & (0x80 >> ((h + _patternX) & 7))) != 0;
                int x = h + _offsetX, y = v + _offsetY;
                switch (mode & 3)
                {
                    case PatCopy & 3:
                        _target[x, y] = bit;
                        break;
                    case PatOr & 3:
                        if (bit)
                        {
                            _target[x, y] = true;
                        }

                        break;
                    case PatXor & 3:
                        if (bit)
                        {
                            _target[x, y] = !_target[x, y];
                        }

                        break;
                    default:
                        if (bit)
                        {
                            _target[x, y] = false;
                        }

                        break;
                }
            }
        }
    }

    // DrawPicture calls StdText with the destination's size as numer and the frame's as denom, through the patch the
    // System on Excel 1.00's Data disk puts in front of it. The patch draws nothing at all for a size of 8 or less
    // that the scale shrinks to half or less across, and draws text of more than 16 characters in pieces of 48 (16
    // from size 14 up), each from where the last ended by its scaled width, skipping pieces outside the clip.
    private void Text(int h, int v, string text)
    {
        if (text.Length == 0 || _clip.IsEmpty)
        {
            return;
        }

        int numerH = _to.Width, denomH = _from.Width;
        if (_txSize is > 0 and <= 8 && (ushort)denomH / _txSize / (ushort)numerH >= 2)
        {
            return;
        }

        var (font, scaleH, scaleV) = SwapFont(_txFont, _txSize);
        if (font is null)
        {
            return;
        }

        bool bold = (_txFace & 1) != 0, italic = (_txFace & 2) != 0;
        if (text.Length <= 16)
        {
            DrText(font, scaleH, scaleV, h, v, text, bold, italic);
            return;
        }

        int piece = _txSize >= 14 ? 16 : 48;
        for (int start = 0; start < text.Length; start += piece)
        {
            var part = text.AsSpan(start, Math.Min(piece, text.Length - start));
            int end = h + MacFontScale.Width(font.MeasureText(part, bold), scaleH);
            if (Math.Min(end, _clip.Right) >= Math.Max(h, _clip.Left))
            {
                DrText(font, scaleH, scaleV, h, v, part, bold, italic);
            }

            h = end;
        }
    }

    // FMSwapFont for a scaled request: the size it looks for is the text size times numer.h ÷ denom.h,
    // rounded, and it draws from the bitmap MacFontSet.FindBitmap gives for that; the scale it returns down and across
    // is FixRatio(numer, denom) for that direction times FixRatio(text size, bitmap size), with FixMul's rounding, as a
    // numerator over 256 the way the ROM makes one (MacFontScale.Numer).
    private (MacBitmapFont? Font, int ScaleH, int ScaleV) SwapFont(int family, int size)
    {
        if (size <= 0)
        {
            size = 12;
        }

        long ratioH = MacFontScale.FixRatio(_to.Width, _from.Width), ratioV = MacFontScale.FixRatio(_to.Height, _from.Height);
        long wanted = ratioH * size;
        int wantedSize = (int)(wanted >> 16) + ((wanted & 0x8000) != 0 ? 1 : 0);
        var font = _fonts.FindBitmap(family, Math.Max(1, wantedSize));
        if (font is null)
        {
            return (null, 0, 0);
        }

        long sizeRatio = MacFontScale.FixRatio(size, font.Size);
        return (font, MacFontScale.Numer(FixMul(ratioH, sizeRatio), _fonts.Rom), MacFontScale.Numer(FixMul(ratioV, sizeRatio), _fonts.Rom));
    }

    // The Toolbox's FixMul for positive numbers: the product rounded to the nearest 1/65536.
    private static long FixMul(long a, long b) => (a * b + 0x8000) >> 16;

    // DrText at the pen, clipped to the clip rectangle: unscaled when the Font Manager's scale is 1 both ways.
    private void DrText(MacBitmapFont font, int scaleH, int scaleV, int h, int v, ReadOnlySpan<char> text, bool bold, bool italic)
    {
        int x = h + _offsetX, y = v + _offsetY;
        int clipLeft = _clip.Left + _offsetX, clipTop = _clip.Top + _offsetY, clipRight = _clip.Right + _offsetX, clipBottom = _clip.Bottom + _offsetY;
        if (scaleH == MacFontScale.Denom && scaleV == MacFontScale.Denom)
        {
            font.DrawText(_target, x, y, text, bold, italic, clipLeft, clipTop, clipRight, clipBottom);
        }
        else
        {
            font.DrawStretched(_target, x, y, text, bold, italic, scaleH, scaleV, clipLeft, clipTop, clipRight, clipBottom, _fonts.Rom);
        }
    }
}
