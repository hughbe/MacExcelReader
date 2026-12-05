using System.Buffers.Binary;

namespace MacExcelReader.Rendering;

/// <summary>
/// A QuickDraw port that records what is drawn in it as a version 1 picture, as the Mac Plus ROM's <c>OpenPicture</c>
/// does (docs/Display.md, "Printing and Print Preview"): each drawing call first records the clip region if it changed, then the
/// text or pen settings it uses if they changed, then the call itself in its shortest form, against what the
/// picture last recorded. Only what Excel's page and chart drawing use is supported: rectangular clips, text, lines and
/// framed and filled rectangles.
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

    // A page the printer driver spools: its clip stays the page and its text has the page's scale (SpoolPage).
    private (int V, int H)? _textRatio;
    private (int V, int H) _savedTextRatio = (1, 1);
    private bool _clipFixed;

    /// <summary>
    /// Records the page as the ImageWriter driver spools a chart's printed page (docs/Display.md, "Printing a chart"):
    /// the clip is the page throughout, and the first text records a text ratio of the page's height and width over
    /// themselves.
    /// </summary>
    public void SpoolPage(QdRect page)
    {
        _clip = page;
        _clipFixed = true;
        _textRatio = (page.Height, page.Width);
    }

    public void ClipRect(QdRect r)
    {
        if (!_clipFixed)
        {
            _clip = r.Offset(_originH, _originV);
        }
    }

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
        RecordClip();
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
        RecordClip();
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
        RecordClip();
        if (pattern != _savedFillPat)
        {
            _savedFillPat = pattern;
            _data.Add(0x0A);
            Pattern(pattern);
        }

        if (r == _lastRect)
        {
            _data.Add(0x3C);
            return;
        }

        _lastRect = r;
        _data.Add(0x34);
        Rect(r);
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

        RecordClip();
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

    private void RecordClip()
    {
        if (_savedClip == _clip)
        {
            return;
        }

        _savedClip = _clip;
        _data.Add(0x01);
        Word(10);
        Rect(_clip);
    }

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
