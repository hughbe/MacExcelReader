using System.Buffers.Binary;

namespace MacExcelReader.Rendering;

/// <summary>
/// A QuickDraw port that records what is drawn in it as a version 1 picture, as the Mac Plus ROM's <c>OpenPicture</c>
/// does (docs/Display.md, "Printing and Print Preview"): each drawing call first records the clip region if it changed, then the
/// text or pen settings it uses if they changed, then the call itself in its shortest form, against what the
/// picture last recorded. Only what Excel's page and chart drawing use is supported: rectangular clips, text, lines,
/// framed and filled rectangles and arcs, and filled polygons.
/// </summary>
internal sealed class PictureRecorder
{
    // Pen modes and patterns.
    public const int PatCopy = 8, PatOr = 9;
    public const ulong Black = ulong.MaxValue, White = 0, Gray = 0xAA55AA55AA55AA55;

    private readonly List<byte> _data = [];

    // The port.
    private QdRect _clip;
    private int _txFont, _txFace, _txMode = 1, _txSize, _pnMode = PatCopy;
    private ulong _pnPat = Black;
    private int _penH, _penV, _penWidth = 1, _penHeight = 1;

    // What the picture last recorded: DrawPicture's defaults to begin with, and no clip.
    private QdRect? _savedClip;
    private int _savedFont, _savedFace, _savedMode = 1, _savedSize, _savedPnMode = PatCopy;
    private ulong _savedPnPat = Black, _savedFillPat = Black;
    private int _savedPenWidth = 1, _savedPenHeight = 1;
    private int _textH, _textV, _lineEndH, _lineEndV;
    private QdRect _lastRect;

    public PictureRecorder()
    {
        _data.Add(0x11);
        _data.Add(0x01);
    }

    // Where the drawing's (0, 0) lies in the picture: what follows is moved by it, as SetOrigin(-h, -v) would.
    private int _originH, _originV;

    /// <summary>Moves what is drawn from now on by <paramref name="h"/> and <paramref name="v"/> in the picture.</summary>
    public void SetOrigin(int h, int v) => (_originH, _originV) = (h, v);

    // A page the printer driver spools (SpoolPage): a clip goes in only where it changes what is drawn, and text has the
    // page's scale.
    private (int V, int H)? _textRatio;
    private (int V, int H) _savedTextRatio = (1, 1);
    private bool _spooling;
    private QdRect _page;

    // How far text reaches above and below its baseline, for what a clip cuts of it when spooling.
    private int _textAscent, _textDescent;

    /// <summary>
    /// Records the page as the ImageWriter driver spools a printed page (docs/Display.md, "Printing and Print Preview"):
    /// the page's clip first, then a clip only before a drawing it cuts differently from the clip last recorded, and a
    /// text ratio of the page's height and width over themselves with the first text.
    /// </summary>
    public void SpoolPage(QdRect page)
    {
        _clip = page;
        _page = page;
        _spooling = true;
        _textRatio = (page.Height, page.Width);
        _ = RecordClip(page);
    }

    /// <summary>Sets how far the text drawn from now on reaches above and below its baseline.</summary>
    public void TextMetrics(int ascent, int descent) => (_textAscent, _textDescent) = (ascent, descent);

    public void ClipRect(QdRect r) => _clip = r.Offset(_originH, _originV);

    public QdRect Clip => _clip.Offset(-_originH, -_originV);

    public int PenH => _penH - _originH;

    public int PenV => _penV - _originV;

    public void TextFont(int font) => _txFont = font;

    public void TextSize(int size) => _txSize = size;

    public void TextFace(int face) => _txFace = face;

    public void TextMode(int mode) => _txMode = mode;

    public void PenMode(int mode) => _pnMode = mode;

    public void PenPat(ulong pattern) => _pnPat = pattern;

    public void PenNormal()
    {
        _pnMode = PatCopy;
        _pnPat = Black;
        (_penWidth, _penHeight) = (1, 1);
    }

    public void PenSize(int width, int height) => (_penWidth, _penHeight) = (width, height);

    public void MoveTo(int h, int v)
    {
        _penH = h + _originH;
        _penV = v + _originV;
    }

    public void Line(int dh, int dv) => LineTo(PenH + dh, PenV + dv);

    // StdLine: from the pen, in the "from" form when the pen is where the last line ended, and in the short form when
    // both distances fit a signed byte.
    public void LineTo(int h, int v)
    {
        h += _originH;
        v += _originV;
        if (!RecordClip(new QdRect(Math.Min(v, _penV), Math.Min(h, _penH), Math.Max(v, _penV) + _penHeight, Math.Max(h, _penH) + _penWidth)))
        {
            (_penH, _penV) = (h, v);
            return;
        }

        RecordPen();
        int dh = h - _penH, dv = v - _penV;
        bool from = _penH == _lineEndH && _penV == _lineEndV;
        bool small = dh == (sbyte)dh && dv == (sbyte)dv;
        _data.Add((byte)(0x20 | (from ? 1 : 0) | (small ? 2 : 0)));
        if (!from)
        {
            Point(_penV, _penH);
        }

        if (small)
        {
            _data.Add((byte)dh);
            _data.Add((byte)dv);
        }
        else
        {
            Point(v, h);
        }

        _lineEndH = h;
        _lineEndV = v;
        _penH = h;
        _penV = v;
    }

    // StdRect's frame verb, in the "same" form when the rectangle is the one last recorded.
    public void FrameRect(QdRect r)
    {
        r = r.Offset(_originH, _originV);
        if (!RecordClip(r))
        {
            return;
        }

        RecordPen();
        if (r == _lastRect)
        {
            _data.Add(0x38);
            return;
        }

        _lastRect = r;
        _data.Add(0x30);
        Rect(r);
    }

    // StdRect's fill verb with the pattern given, in the "same" form when the rectangle is the one last recorded.
    public void FillRect(QdRect r, ulong pattern)
    {
        r = r.Offset(_originH, _originV);
        if (!RecordClip(r))
        {
            return;
        }

        RecordFillPattern(pattern);

        if (r == _lastRect)
        {
            _data.Add(0x3C);
            return;
        }

        _lastRect = r;
        _data.Add(0x34);
        Rect(r);
    }

    // StdArc's frame verb, in the "same" form when the rectangle is the one last recorded: the oval's rectangle and the
    // start and arc angles as given.
    public void FrameArc(QdRect r, int startAngle, int arcAngle)
    {
        r = r.Offset(_originH, _originV);
        if (!RecordClip(r))
        {
            return;
        }

        RecordPen();
        Arc(0x60, r, startAngle, arcAngle);
    }

    // StdArc's fill verb with the pattern given.
    public void FillArc(QdRect r, int startAngle, int arcAngle, ulong pattern)
    {
        r = r.Offset(_originH, _originV);
        if (!RecordClip(r))
        {
            return;
        }

        RecordFillPattern(pattern);
        Arc(0x64, r, startAngle, arcAngle);
    }

    private void Arc(byte verb, QdRect r, int startAngle, int arcAngle)
    {
        if (r == _lastRect)
        {
            _data.Add((byte)(verb | 0x08));
        }
        else
        {
            _lastRect = r;
            _data.Add(verb);
            Rect(r);
        }

        Word(startAngle);
        Word(arcAngle);
    }

    // StdPoly's fill verb with the pattern given: the polygon's size, its bounding box (to its highest point, not a
    // pixel past it) and its points, v before h.
    public void FillPoly(ReadOnlySpan<(int H, int V)> points, ulong pattern)
    {
        int top = int.MaxValue, left = int.MaxValue, bottom = int.MinValue, right = int.MinValue;
        foreach (var (h, v) in points)
        {
            (top, left, bottom, right) = (Math.Min(top, v + _originV), Math.Min(left, h + _originH), Math.Max(bottom, v + _originV), Math.Max(right, h + _originH));
        }

        if (!RecordClip(new QdRect(top, left, bottom + _penHeight, right + _penWidth)))
        {
            return;
        }

        RecordFillPattern(pattern);

        _data.Add(0x74);
        Word(10 + 4 * points.Length);
        Rect(new QdRect(top, left, bottom, right));
        foreach (var (h, v) in points)
        {
            Point(v + _originV, h + _originH);
        }
    }

    /// <summary>
    /// Records a CopyBits from a bitmap a byte of pixels wide and as many rows high as <paramref name="rows"/> has
    /// (<c>BitsRect</c>, as Excel's chart markers are copied, <c>53.08</c>): rowBytes 2, the bitmap's bounds and the
    /// source rectangle the eight pixels from 8 across, each row its byte and a zero byte, into <paramref name="destination"/>
    /// in the transfer mode given (1 srcOr, 3 srcBic).
    /// </summary>
    public void CopyBits(ReadOnlySpan<byte> rows, QdRect destination, int mode)
    {
        if (!RecordClip(destination.Offset(_originH, _originV)))
        {
            return;
        }

        _data.Add(0x90);
        Word(MarkerRowBytes);
        var bounds = new QdRect(0, MarkerLeft, rows.Length, MarkerLeft + 8);
        Rect(bounds);
        Rect(bounds);
        Rect(destination.Offset(_originH, _originV));
        Word(mode);
        foreach (byte row in rows)
        {
            _data.Add(row);
            _data.Add(0);
        }
    }

    // The bitmap Excel copies a marker from: two bytes a row, its pixels starting 8 across.
    private const int MarkerRowBytes = 2;

    private const int MarkerLeft = 8;

    private void RecordFillPattern(ulong pattern)
    {
        if (pattern != _savedFillPat)
        {
            _savedFillPat = pattern;
            _data.Add(0x0A);
            Pattern(pattern);
        }
    }

    // StdText: the text's settings that changed, then the pen's place against where the last text started, as a
    // horizontal or vertical step or both when each fits an unsigned byte, and the characters. The pen moves on by
    // the text's width.
    public void DrawText(ReadOnlySpan<char> text, int width)
    {
        if (text.IsEmpty)
        {
            return;
        }

        if (!RecordClip(TextBounds(width)))
        {
            _penH += width;
            return;
        }

        if (_txFont != _savedFont)
        {
            _savedFont = _txFont;
            _data.Add(0x03);
            Word(_txFont);
        }

        if (_txFace != _savedFace)
        {
            _savedFace = _txFace;
            _data.Add(0x04);
            _data.Add((byte)_txFace);
        }

        if (_txMode != _savedMode)
        {
            _savedMode = _txMode;
            _data.Add(0x05);
            Word(_txMode);
        }

        if (_txSize != _savedSize)
        {
            _savedSize = _txSize;
            _data.Add(0x0D);
            Word(_txSize);
        }

        if (_textRatio is { } ratio && ratio != _savedTextRatio)
        {
            _savedTextRatio = ratio;
            _data.Add(0x10);
            Point(ratio.V, ratio.H);
            Point(ratio.V, ratio.H);
        }

        // The step is worked out as one 32-bit subtraction of the packed points, so a step back in h borrows from v.
        uint step = (uint)(((_penV << 16) | (_penH & 0xFFFF)) - ((_textV << 16) | (_textH & 0xFFFF)));
        if ((step & 0xFF00FF00) != 0)
        {
            _data.Add(0x28);
            Point(_penV, _penH);
        }
        else if ((step & 0x00FF0000) == 0)
        {
            _data.Add(0x29);
            _data.Add((byte)step);
        }
        else if ((step & 0xFF) == 0)
        {
            _data.Add(0x2A);
            _data.Add((byte)(step >> 16));
        }
        else
        {
            _data.Add(0x2B);
            _data.Add((byte)step);
            _data.Add((byte)(step >> 16));
        }

        _textH = _penH;
        _textV = _penV;
        int count = Math.Min(text.Length, 255);
        _data.Add((byte)count);
        foreach (char c in text[..count])
        {
            _data.Add(MacRoman.GetByte(c));
        }

        _penH += width;
    }

    /// <summary>Ends the picture and returns it, framed by <paramref name="frame"/>.</summary>
    public byte[] ToPicture(QdRect frame)
    {
        var picture = new byte[10 + _data.Count + 1];
        BinaryPrimitives.WriteUInt16BigEndian(picture, (ushort)picture.Length);
        BinaryPrimitives.WriteInt16BigEndian(picture.AsSpan(2), (short)frame.Top);
        BinaryPrimitives.WriteInt16BigEndian(picture.AsSpan(4), (short)frame.Left);
        BinaryPrimitives.WriteInt16BigEndian(picture.AsSpan(6), (short)frame.Bottom);
        BinaryPrimitives.WriteInt16BigEndian(picture.AsSpan(8), (short)frame.Right);
        _data.CopyTo(picture, 10);
        picture[^1] = 0xFF;
        return picture;
    }

    // Records the clip before a drawing, and says whether to record the drawing. QuickDraw records the clip whenever it
    // has changed and every drawing. The ImageWriter driver's bottleneck procs (PDEF 1) leave out a drawing whose bounds
    // miss the page or the clip, and when the clip the picture already has cuts the bounds to the same region, put
    // that clip back for the drawing, so QuickDraw records no change. Bounds that wrap round reach across the page and
    // always record the clip.
    private bool RecordClip(QdRect drawing)
    {
        bool wrapped = false;
        if (_spooling)
        {
            if (drawing.Right < drawing.Left)
            {
                drawing = drawing with { Left = _page.Left, Right = _page.Right };
                wrapped = true;
            }

            if (drawing.Bottom < drawing.Top)
            {
                drawing = drawing with { Top = _page.Top, Bottom = _page.Bottom };
                wrapped = true;
            }

            if (drawing.Intersect(_page).IsEmpty || (!wrapped && Cut(drawing, _clip).IsEmpty))
            {
                return false;
            }
        }

        if (_savedClip == _clip)
        {
            return true;
        }

        if (_spooling && !wrapped && _savedClip is { } saved && Cut(drawing, _clip) == Cut(drawing, saved))
        {
            return true;
        }

        _savedClip = _clip;
        _data.Add(0x01);
        Word(10);
        Rect(_clip);
        return true;
    }

    // The box the driver gives text (PDEF 1's text bounds): from the ascent above the pen to the descent below it and as
    // wide as the text, 8 dots more for italic, 2 round it for outline or shadow and 2 more below and right for shadow,
    // which underline adds again on the right. The page's text ratio scales nothing.
    private QdRect TextBounds(int width)
    {
        const int Italic = 2, Underline = 4, Outline = 8, Shadow = 16;
        int around = (_txFace & (Outline | Shadow)) != 0 ? 2 : 0;
        int beyond = around + ((_txFace & Shadow) != 0 ? 2 : 0);
        int right = _penH + width + ((_txFace & Italic) != 0 ? 8 : 0) + beyond + ((_txFace & Underline) != 0 ? beyond : 0);
        return new QdRect(_penV - _textAscent - around, _penH - around, _penV + _textDescent + beyond, right);
    }

    // What of a drawing's bounds a clip leaves, any empty rest alike.
    private static QdRect Cut(QdRect drawing, QdRect clip) => drawing.Intersect(clip) is { IsEmpty: false } left ? left : default;

    // The pen's settings a line or a frame uses: its size, mode and pattern.
    private void RecordPen()
    {
        if (_penWidth != _savedPenWidth || _penHeight != _savedPenHeight)
        {
            (_savedPenWidth, _savedPenHeight) = (_penWidth, _penHeight);
            _data.Add(0x07);
            Point(_penHeight, _penWidth);
        }

        if (_pnMode != _savedPnMode)
        {
            _savedPnMode = _pnMode;
            _data.Add(0x08);
            Word(_pnMode);
        }

        if (_pnPat != _savedPnPat)
        {
            _savedPnPat = _pnPat;
            _data.Add(0x09);
            Pattern(_pnPat);
        }
    }

    private void Pattern(ulong pattern)
    {
        for (int i = 7; i >= 0; i--)
        {
            _data.Add((byte)(pattern >> (8 * i)));
        }
    }

    private void Word(int value)
    {
        _data.Add((byte)(value >> 8));
        _data.Add((byte)value);
    }

    private void Point(int v, int h)
    {
        Word(v);
        Word(h);
    }

    private void Rect(QdRect r)
    {
        Word(r.Top);
        Word(r.Left);
        Word(r.Bottom);
        Word(r.Right);
    }
}
