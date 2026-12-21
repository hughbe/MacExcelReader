using MacExcelReader.Charts;

namespace MacExcelReader.Rendering;

/// <summary>
/// Draws a chart's window as Excel 1.00 shows it on a Macintosh screen (docs/Display.md, "Drawing a chart"): the frame,
/// the axes and their ticks, labels and titles, the legend and the series, laid out as
/// <see cref="ChartDocument.LayOut(Chart, MacFontSet, ExcelVersion, ExcelLanguage?)"/> gives.
/// </summary>
public static class ChartRenderer
{
    // The twips Excel adds for a pixel whatever the device: pens, gaps and offsets it gives in twips.
    private const int ScreenPixel = 20;

    /// <summary>
    /// Draws a chart document's window at the size it was saved, as Excel 1.00 draws it.
    /// </summary>
    /// <param name="document">The chart.</param>
    /// <param name="fonts">The System's fonts.</param>
    /// <param name="frame">Whether to draw the window's frame and title bar.</param>
    /// <param name="title">The window's title.</param>
    /// <param name="version">The release that draws it: from 1.03 on, a chart titled automatically is titled in
    /// Geneva 10 rather than 1.00's Geneva 9, and the window has a zoom box (docs/Display.md).</param>
    /// <param name="language">The language whose built-in formats its numbers are shown in; null for the release's own.</param>
    public static MonoBitmap Render(ChartDocument document, MacFontSet fonts, bool frame = true, string? title = null, ExcelVersion version = ExcelVersion.Excel100,
        ExcelLanguage? language = null)
        => Draw(document, fonts, frame, title, version, language ?? ExcelLanguage.For(version), colour: false);

    /// <summary>
    /// Draws a chart's window as Excel 1.5 shows it on a Macintosh II's screen, of 256 colours by default (docs/Display.md,
    /// "Excel 1.5 in colour"): areas and columns in their colours, automatic series in Excel's colours in turn, and text
    /// in its colour on the background <see cref="ChartTextColours"/> gives it. On a screen of fewer than 4 bits a pixel
    /// Excel draws the chart in black and white, as <see cref="Render"/> does for Excel 1.5.
    /// </summary>
    /// <param name="document">The chart.</param>
    /// <param name="fonts">The System's fonts.</param>
    /// <param name="frame">Whether to draw the window's frame and title bar.</param>
    /// <param name="title">The window's title.</param>
    /// <param name="depth">The screen's depth in bits a pixel: 1, 2, 4 or 8 (<see cref="ColourBitmap.DefaultDepth"/>).</param>
    /// <exception cref="ArgumentOutOfRangeException">The depth is not 1, 2, 4 or 8.</exception>
    public static ColourBitmap RenderColour(ChartDocument document, MacFontSet fonts, bool frame = true, string? title = null, int depth = ColourBitmap.DefaultDepth)
    {
        ColourBitmap.CheckDepth(depth);
        var bitmap = Draw(document, fonts, frame, title, ExcelVersion.Excel150, ExcelLanguage.English, colour: depth >= ColourBitmap.ColourDepth);
        if (bitmap.Colours is null)
        {
            bitmap.KeepColours();
        }

        return new ColourBitmap(bitmap.Width, bitmap.Height, bitmap.Colours!, depth);
    }

    private static MonoBitmap Draw(ChartDocument document, MacFontSet fonts, bool frame, string? title, ExcelVersion version, ExcelLanguage language, bool colour)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(fonts);
        var (width, height) = WindowSize(document);
        int x0 = frame ? 1 : 0, y0 = frame ? 19 : 0;
        var bitmap = new MonoBitmap(width + (frame ? 3 : 0), height + (frame ? 21 : 0));
        if (colour)
        {
            bitmap.KeepColours();
        }

        var canvas = new Canvas(bitmap, x0, y0, document, width, height);
        // The main chart, then the overlay over it.
        new ChartPainter(document, document.MainChart, fonts, canvas, version, ChartDevice.Screen, language).Paint();
        if (document.OverlayChart is { } overlay && document.GetSeries(overlay).Count > 0)
        {
            new ChartPainter(document, overlay, fonts, canvas, version, ChartDevice.Screen, language).Paint();
        }

        DrawGrowBox(canvas, width, height);
        if (frame)
        {
            ExcelRenderer.DrawWindowFrame(bitmap, width, height, title ?? "Chart", fonts.GetFont(0, 12)!, zoomBox: version >= ExcelVersion.Excel103);
        }

        return bitmap;
    }

    /// <summary>
    /// Records a chart as Excel 1.00 draws it for the printer, as the QuickDraw picture COPY.CHART(2) puts on the
    /// Clipboard (docs/Display.md, "Printing a chart"): the chart laid out for the printer (<see
    /// cref="ChartDocument.UpdateLayout(MacFontSet, ChartPrinting, ExcelVersion, ExcelLanguage?)"/>, on a copy) and drawn in the dots of
    /// <see cref="ChartPrinting.Rectangle"/>, its fonts at the sizes <see cref="ChartPrinting.FontSize"/> gives. The
    /// picture's frame is the rectangle moved to 0, 0.
    /// </summary>
    /// <param name="document">The chart.</param>
    /// <param name="fonts">The System's fonts.</param>
    /// <param name="printing">The printer and page, from <see cref="ChartPrinting.Create"/>.</param>
    /// <param name="version">The release that draws it.</param>
    /// <param name="language">The language whose built-in formats its numbers are shown in; null for the release's own.</param>
    public static byte[] GetPrintedPicture(ChartDocument document, MacFontSet fonts, ChartPrinting printing, ExcelVersion version = ExcelVersion.Excel100,
        ExcelLanguage? language = null)
    {
        var (_, picture) = DrawPrinted(document, fonts, printing, version, language ?? ExcelLanguage.For(version));
        return picture;
    }

    /// <summary>
    /// Draws a chart as Excel 1.00 prints it (docs/Display.md, "Printing a chart"), one pixel of the bitmap a printer
    /// dot: the picture of <see cref="GetPrintedPicture"/>, as the printer draws it.
    /// </summary>
    /// <param name="document">The chart.</param>
    /// <param name="fonts">The System's fonts.</param>
    /// <param name="printing">The printer and page, from <see cref="ChartPrinting.Create"/>.</param>
    /// <param name="version">The release that draws it.</param>
    /// <param name="language">The language whose built-in formats its numbers are shown in; null for the release's own.</param>
    public static MonoBitmap RenderPrinted(ChartDocument document, MacFontSet fonts, ChartPrinting printing, ExcelVersion version = ExcelVersion.Excel100,
        ExcelLanguage? language = null)
    {
        var (bitmap, _) = DrawPrinted(document, fonts, printing, version, language ?? ExcelLanguage.For(version));
        return bitmap;
    }

    /// <summary>
    /// Records the page Excel 1.00 prints for a chart (<c>51.34</c>; docs/Display.md, "Printing a chart") as a QuickDraw
    /// picture framed by the print record's page rectangle, in the printer's dots: the header in the application font
    /// at its default size, the chart drawn as <see cref="GetPrintedPicture"/> draws it in <see
    /// cref="ChartPrinting.Rectangle"/>, then the footer. Excel prints a chart on one page, so <c>&amp;p</c> is 1.
    /// </summary>
    /// <param name="document">The chart.</param>
    /// <param name="fonts">The System's fonts.</param>
    /// <param name="printing">The printer and page, from <see cref="ChartPrinting.Create"/>.</param>
    /// <param name="title">The window title the header and footer print for <c>&amp;f</c>.</param>
    /// <param name="time">The time they print for <c>&amp;d</c> and <c>&amp;t</c>.</param>
    /// <param name="version">The release that draws it.</param>
    /// <param name="language">The language whose built-in formats its numbers, and the header's and footer's date and
    /// time, are shown in; null for the release's own.</param>
    public static byte[] GetPrintedPage(ChartDocument document, MacFontSet fonts, ChartPrinting printing, string title, DateTime time, ExcelVersion version = ExcelVersion.Excel100,
        ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(title);
        language ??= ExcelLanguage.For(version);
        var recorder = new PictureRecorder();
        var (page, paper, horizontal, vertical) = ExcelPrintLayout.Geometry(printing.PrintRecord);
        recorder.SpoolPage(page);

        // 51.34 sets the application font at size 0, Geneva 12, before the header and again before the footer, which
        // go where a sheet's do.
        ArgumentNullException.ThrowIfNull(fonts);
        var font = fonts.GetFont(Geneva, DefaultFontSize);
        var headerFooter = new PrintHeaderFooter(paper.Inset(horizontal * 3 / 4, vertical / 2).Intersect(page), font?.Ascent ?? 0, font?.Descent ?? 0,
            DefaultFontSize, (text, face) => font?.MeasureText(text, (face & 1) != 0) ?? 0, language);
        recorder.TextFont(ApplicationFont);
        recorder.TextSize(0);
        headerFooter.Draw(recorder, printing.Header, true, 1, title, time);
        var (top, left, _, _) = printing.Rectangle;
        recorder.SetOrigin(left, top);
        DrawPrinted(document, fonts, printing, version, language, recorder);
        recorder.SetOrigin(0, 0);
        recorder.TextFont(ApplicationFont);
        recorder.TextSize(0);
        headerFooter.Draw(recorder, printing.Footer, false, 1, title, time);
        return recorder.ToPicture(page);
    }

    // The application font, Geneva, and the size 0 stands for.
    private const int ApplicationFont = 1, Geneva = 3, DefaultFontSize = 12;

    private static (MonoBitmap Bitmap, byte[] Picture) DrawPrinted(ChartDocument document, MacFontSet fonts, ChartPrinting printing, ExcelVersion version, ExcelLanguage language)
    {
        var recorder = new PictureRecorder();
        var bitmap = DrawPrinted(document, fonts, printing, version, language, recorder);
        return (bitmap, recorder.ToPicture(new QdRect(0, 0, bitmap.Height, bitmap.Width)));
    }

    private static MonoBitmap DrawPrinted(ChartDocument document, MacFontSet fonts, ChartPrinting printing, ExcelVersion version, ExcelLanguage language, PictureRecorder recorder)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(fonts);
        ArgumentNullException.ThrowIfNull(printing);
        var copy = ChartDocument.Read(document.ToArray());
        copy.NumberFormatSource = document.NumberFormatSource;
        copy.UpdateLayout(fonts, printing.Device, version, language);
        var (top, left, bottom, right) = printing.Rectangle;
        int width = Math.Max(1, right - left), height = Math.Max(1, bottom - top);
        var bitmap = new MonoBitmap(width, height);
        var canvas = new Canvas(bitmap, 0, 0, width, height, copy.ChartWidth, copy.ChartHeight) { Recorder = recorder };
        new ChartPainter(copy, copy.MainChart, fonts, canvas, version, printing.Device, language).Paint();
        if (copy.OverlayChart is { } overlay && copy.GetSeries(overlay).Count > 0)
        {
            new ChartPainter(copy, overlay, fonts, canvas, version, printing.Device, language).Paint();
        }

        return bitmap;
    }

    // The window's content size, from the chart file's window block (spec §16.1): its size words.
    private static (int Width, int Height) WindowSize(ChartDocument document)
    {
        return (Math.Clamp((int)document.WindowWidth, 64, 2048), Math.Clamp((int)document.WindowHeight, 64, 2048));
    }

    // A chart window has no scroll bars, only the grow box in the corner where they would meet.
    private static void DrawGrowBox(Canvas canvas, int width, int height)
        => ExcelRenderer.DrawGrowBox(canvas.Bitmap, canvas.OriginX + width - 15, canvas.OriginY + height - 15);

    // The window's contents: the chart's drawing, the window less 16 pixels each way, mapped from twips to pixels
    // as 32.04 maps points (truncating; vertical coordinates run upwards) and 32.02 lengths.
    internal sealed class Canvas
    {
        private readonly MonoBitmap _bitmap;
        private readonly int _x, _y;
        private readonly int _pixelWidth, _pixelHeight, _twipWidth, _twipHeight;

        public Canvas(MonoBitmap bitmap, int x, int y, ChartDocument document, int width, int height)
            : this(bitmap, x, y, width - 16, height - 16, document.ChartWidth, document.ChartHeight)
        {
        }

        public Canvas(MonoBitmap bitmap, int x, int y, int dotsWide, int dotsHigh, int twipsWide, int twipsHigh)
        {
            _bitmap = bitmap;
            _x = x;
            _y = y;
            _pixelWidth = dotsWide;
            _pixelHeight = dotsHigh;
            _twipWidth = Math.Max(1, twipsWide);
            _twipHeight = Math.Max(1, twipsHigh);
        }

        public MonoBitmap Bitmap => _bitmap;

        /// <summary>Whether the canvas is a colour screen's, where drawing takes the port's colours.</summary>
        public bool Colour => _bitmap.Colours is not null;

        /// <summary>
        /// Sets the port's foreground and background colours (ForeColor and BackColor, 11.16 and 11.17 in 1.5), which
        /// set and cleared pixels take from here on; a black-and-white canvas ignores them.
        /// </summary>
        public void SetColours(ExcelColor fore, ExcelColor back)
        {
            _bitmap.ForeColour = fore;
            _bitmap.BackColour = back;
        }

        /// <summary>Sets the port's colours back to black on white, as Excel 1.5 starts a chart (30.06).</summary>
        public void ResetColours() => SetColours(ExcelColor.Black, ExcelColor.White);

        public int OriginX => _x;

        public int OriginY => _y;

        /// <summary>A drawing point in twips (from the drawing's lower left) as a window pixel.</summary>
        public (int X, int Y) Point(int x, int y)
            => ((int)((long)x * _pixelWidth / _twipWidth), (int)((long)(_twipHeight - y) * _pixelHeight / _twipHeight));

        /// <summary>A horizontal length in pixels as twips (32.01).</summary>
        public int TwipsAcross(int pixels) => (int)((long)pixels * _twipWidth / _pixelWidth);

        /// <summary>A horizontal length in twips as pixels.</summary>
        public int Across(int twips) => (int)((long)twips * _pixelWidth / _twipWidth);

        /// <summary>A vertical length in twips as pixels.</summary>
        public int Down(int twips) => (int)((long)twips * _pixelHeight / _twipHeight);

        // The clip rectangle, in window pixels.
        private (int Left, int Top, int Right, int Bottom) _clip = NoClip;

        private static readonly (int, int, int, int) NoClip = (int.MinValue / 2, int.MinValue / 2, int.MaxValue / 2, int.MaxValue / 2);

        /// <summary>Clips what follows to a rectangle, or (with no rectangle) stops clipping.</summary>
        public void Clip((int Left, int Top, int Right, int Bottom)? clip)
        {
            _clip = clip ?? NoClip;
            if (Recorder is { } recorder)
            {
                var (left, top, right, bottom) = clip ?? Unclipped;
                recorder.ClipRect(new QdRect(top, left, bottom, right));
            }
        }

        /// <summary>A port that records each QuickDraw call the canvas is given, as Excel's drawing makes it.</summary>
        public PictureRecorder? Recorder { get; init; }

        /// <summary>The clip a recorded drawing has when the canvas does not clip: the chart area's rectangle.</summary>
        public (int Left, int Top, int Right, int Bottom) Unclipped { get; set; }

        // How deep the canvas is in one of its own calls, which record themselves and not the calls they make.
        private int _inner;

        private PictureRecorder? Recording => _inner == 0 ? Recorder : null;

        private bool Clipped(ref int left, ref int top, ref int right, ref int bottom)
        {
            left = Math.Max(left, _clip.Left);
            top = Math.Max(top, _clip.Top);
            right = Math.Min(right, _clip.Right);
            bottom = Math.Min(bottom, _clip.Bottom);
            return right <= left || bottom <= top;
        }

        public void Fill(int left, int top, int right, int bottom, bool black)
        {
            Recording?.FillRect(new QdRect(top, left, bottom, right), black ? PictureRecorder.Black : PictureRecorder.White);
            if (!Clipped(ref left, ref top, ref right, ref bottom))
            {
                _bitmap.FillRect(_x + left, _y + top, _x + right, _y + bottom, black);
            }
        }

        /// <summary>
        /// Copies an 8-pixel-wide bitmap twice into the rectangle at its top left corner, as Excel copies a marker with
        /// CopyBits (53.08): the mask in srcBic, clearing its pixels, then the image in srcOr, setting its pixels.
        /// </summary>
        public void CopyMarker(int left, int top, ReadOnlySpan<byte> mask, ReadOnlySpan<byte> image)
        {
            var destination = new QdRect(top, left, top + mask.Length, left + 8);
            Recording?.CopyBits(mask, destination, SourceBic);
            Recording?.CopyBits(image, destination, SourceOr);
            _inner++;
            for (int row = 0; row < mask.Length; row++)
            {
                for (int column = 0; column < 8; column++)
                {
                    int bit = 0x80 >> column;
                    if ((mask[row] & bit) != 0)
                    {
                        Fill(left + column, top + row, left + column + 1, top + row + 1, false);
                    }

                    if ((image[row] & bit) != 0)
                    {
                        Fill(left + column, top + row, left + column + 1, top + row + 1, true);
                    }
                }
            }

            _inner--;
        }

        // QuickDraw's transfer modes srcOr and srcBic.
        private const int SourceOr = 1;

        private const int SourceBic = 3;

        /// <summary>QuickDraw's FrameRect with a one-pixel black pen: the rectangle's edge pixels inside it.</summary>
        public void Frame(int left, int top, int right, int bottom)
        {
            if (right <= left || bottom <= top)
            {
                return;
            }

            if (Recording is { } recorder)
            {
                recorder.PenNormal();
                recorder.FrameRect(new QdRect(top, left, bottom, right));
            }

            _inner++;
            Fill(left, top, right, top + 1, true);
            Fill(left, bottom - 1, right, bottom, true);
            Fill(left, top, left + 1, bottom, true);
            Fill(right - 1, top, right, bottom, true);
            _inner--;
        }

        public void Pattern(int left, int top, int right, int bottom, ulong pattern)
        {
            Recording?.FillRect(new QdRect(top, left, bottom, right), pattern);
            if (!Clipped(ref left, ref top, ref right, ref bottom))
            {
                _bitmap.FillPattern(_x + left, _y + top, _x + right, _y + bottom, pattern, -_x, -_y);
            }
        }

        /// <summary>A QuickDraw line with a one-pixel pen, both ends included.</summary>
        public const ulong Solid = 0xFFFFFFFFFFFFFFFF;

        // The last polygon's region, as runs; while ClipToRegion is set, lines draw only inside it.
        private List<(int Y, int Left, int Right)>? _region;

        public bool ClipToRegion { get; set; }

        // The pen's pattern in QuickDraw's patCopy mode, aligned to the window's contents.
        private void PenFill(int left, int top, int right, int bottom, ulong pen)
        {
            if (ClipToRegion && _region is { } region)
            {
                ClipToRegion = false;
                for (int y = top; y < bottom; y++)
                {
                    foreach (var (ry, rl, rr) in region)
                    {
                        if (ry == y && Math.Max(rl, left) < Math.Min(rr, right))
                        {
                            PenFill(Math.Max(rl, left), y, Math.Min(rr, right), y + 1, pen);
                        }
                    }
                }

                ClipToRegion = true;
                return;
            }

            if (pen == Solid)
            {
                Fill(left, top, right, bottom, true);
            }
            else
            {
                Pattern(left, top, right, bottom, pen);
            }
        }

        /// <summary>The pen's size, in pixels: each point of a line is the pen's rectangle down and right of it.</summary>
        public (int Width, int Height) PenSize { get; set; } = (1, 1);

        public void Line(int x1, int y1, int x2, int y2, ulong? pen = Solid)
        {
            if (Recording is { } recorder)
            {
                recorder.PenSize(PenSize.Width, PenSize.Height);
                if (pen is { } pattern)
                {
                    recorder.PenPat(pattern);
                }

                recorder.MoveTo(x1, y1);
                recorder.LineTo(x2, y2);
            }

            // With no pattern the pen keeps the one it had; a line drawn so has a pen of no size.
            _inner++;
            DrawLine(x1, y1, x2, y2, pen ?? Solid);
            _inner--;
        }

        private void DrawLine(int x1, int y1, int x2, int y2, ulong pen)
        {
            if (PenSize.Width <= 0 || PenSize.Height <= 0)
            {
                return;
            }

            if (x1 == x2)
            {
                LineFill(x1, Math.Min(y1, y2), x1 + 1, Math.Max(y1, y2) + 1, pen);
                return;
            }

            if (y1 == y2)
            {
                LineFill(Math.Min(x1, x2), y1, Math.Max(x1, x2) + 1, y1 + 1, pen);
                return;
            }

            // QuickDraw's DrawLine (DrawLine.a): from the top end down, one horizontal slab a scanline, its edges
            // in 16.16 fixed point starting half a pixel in and half a slope along, stepping by the slope.
            if (y1 > y2)
            {
                (x1, x2) = (x2, x1);
                (y1, y2) = (y2, y1);
            }

            int slope = FixRatio(x2 - x1, y2 - y1);
            long leftEdge = ((long)x1 << 16) + 0x8000, rightEdge = leftEdge + 0x10000;
            leftEdge += slope >> 1;
            rightEdge += slope >> 1;
            if (slope >= 0)
            {
                leftEdge -= slope;
                if (slope >= 0x10000)
                {
                    rightEdge -= 0x10000;
                }
                else
                {
                    leftEdge += slope;
                }
            }
            else
            {
                rightEdge -= slope;
                if (slope < -0x10000)
                {
                    leftEdge += 0x10000;
                }
                else
                {
                    rightEdge += slope;
                }
            }

            // Only the slabs that reach the clip and the bitmap are filled; the edges step on over the rest. A damaged
            // file can put a point millions of pixels out, and its line would otherwise be walked a scanline at a time.
            int first = Math.Max(y1, Math.Max(_clip.Top, -_y) - PenSize.Height + 1);
            int last = Math.Min(y2, Math.Min(_clip.Bottom, _bitmap.Height - _y) - 1);
            leftEdge += (long)slope * (first - y1);
            rightEdge += (long)slope * (first - y1);
            int minX = Math.Min(x1, x2), maxX = Math.Max(x1, x2) + 1;
            for (int y = first; y <= last; y++)
            {
                int left = Math.Max((int)(leftEdge >> 16), minX), right = Math.Min((int)(rightEdge >> 16), maxX);
                if (right > left)
                {
                    LineFill(left, y, right, y + 1, pen);
                }

                leftEdge += slope;
                rightEdge += slope;
            }
        }

        // A slab of a line, widened by the pen's size.
        private void LineFill(int left, int top, int right, int bottom, ulong pen)
            => PenFill(left, top, right + PenSize.Width - 1, bottom + PenSize.Height - 1, pen);

        /// <summary>
        /// QuickDraw's FillPoly: the region the polygon's edges make. Each edge that is not upright adds PutLine's
        /// inversion points, one step a scanline where its left edge (as DrawLine works it out) moves to another
        /// pixel; a pixel is inside when an odd number of points lie at or above and left of it. With no pattern it
        /// only works out the region, which <see cref="ClipToRegion"/> then clips lines to.
        /// </summary>
        public void FillPolygon(ReadOnlySpan<(int X, int Y)> points, ulong? pattern)
        {
            if (pattern is { } fill && Recording is { } recorder && points.Length > 0)
            {
                // FillPoly records the polygon closed: its first point again at the end.
                Span<(int, int)> closed = points.Length < 256 ? stackalloc (int, int)[points.Length + 1] : new (int, int)[points.Length + 1];
                points.CopyTo(closed);
                closed[^1] = points[0];
                recorder.FillPoly(closed, fill);
            }

            _inner++;
            FillPolygonCore(points, pattern);
            _inner--;
        }

        private void FillPolygonCore(ReadOnlySpan<(int X, int Y)> points, ulong? pattern)
        {
            _region = new List<(int Y, int Left, int Right)>();
            if (points.Length < 3)
            {
                return;
            }

            int top = int.MaxValue, bottom = int.MinValue, left = int.MaxValue, right = int.MinValue;
            foreach (var (x, y) in points)
            {
                top = Math.Min(top, y);
                bottom = Math.Max(bottom, y);
                left = Math.Min(left, x);
                right = Math.Max(right, x);
            }

            // Only the rows and columns inside the clip and the bitmap are drawn, so only they are filled: a chart
            // drawn far larger than its window, as a damaged file's tiny drawing size gives, has points millions of
            // pixels out.
            top = Math.Max(top, Math.Max(_clip.Top, -_y));
            bottom = Math.Min(bottom, Math.Min(_clip.Bottom, _bitmap.Height - _y) - 1);
            left = Math.Max(left, Math.Max(_clip.Left, -_x));
            right = Math.Min(right, Math.Min(_clip.Right, _bitmap.Width - _x));
            if (top > bottom || left > right)
            {
                return;
            }

            int width = right - left + 1;
            var flips = new List<(int Y, int X)>();
            for (int i = 0; i < points.Length; i++)
            {
                var (x1, y1) = points[i];
                var (x2, y2) = points[(i + 1) % points.Length];
                PutLine(x1, y1, x2, y2, flips, top, bottom);
            }

            var parity = new bool[width + 1];
            for (int y = top; y <= bottom; y++)
            {
                foreach (var (fy, fx) in flips)
                {
                    if (fy == y)
                    {
                        for (int x = Math.Max(fx, left) - left; x <= width; x++)
                        {
                            parity[x] = !parity[x];
                        }
                    }
                }

                int run = -1;
                for (int x = 0; x <= width; x++)
                {
                    bool inside = x < width && parity[x];
                    if (inside && run < 0)
                    {
                        run = x;
                    }
                    else if (!inside && run >= 0)
                    {
                        if (pattern is { } fill)
                        {
                            Pattern(left + run, y, left + x, y + 1, fill);
                        }

                        _region.Add((y, left + run, left + x));
                        run = -1;
                    }
                }
            }
        }

        // PutLine: a line as inversion points, in pairs on the scanlines where it steps, kept only on the rows from
        // `first` to `last`.
        private static void PutLine(int h1, int v1, int h2, int v2, List<(int Y, int X)> flips, int first, int last)
        {
            if (h1 == h2)
            {
                return;
            }

            if (v1 == v2)
            {
                if (v1 >= first && v1 <= last)
                {
                    flips.Add((v1, h1));
                    flips.Add((v2, h2));
                }

                return;
            }

            if (v2 < v1)
            {
                (h1, h2) = (h2, h1);
                (v1, v2) = (v2, v1);
            }

            int slope = FixRatio(h2 - h1, v2 - v1);
            long h = ((long)h1 << 16) + 0x8000 + (slope >> 1);
            if (slope >= 0 && slope < 0x10000)
            {
                h += slope;
            }
            else if (slope < -0x10000)
            {
                h += 0x10000;
            }

            int old = h1;
            int v = v1;
            if (first - 1 > v1)
            {
                // The rows above the first are passed over: where the line stood on the row before it is where the
                // walk would have left it.
                h += (long)slope * (first - 1 - v1);
                old = (int)(h >> 16);
                h += slope;
                v = first;
            }

            for (int end = Math.Min(v2, last + 1); v < end; v++)
            {
                int now = (int)(h >> 16);
                if (now != old)
                {
                    flips.Add((v, old));
                    flips.Add((v, now));
                    old = now;
                }

                h += slope;
            }

            if (v2 <= last && old != h2)
            {
                flips.Add((v2, old));
                flips.Add((v2, h2));
            }
        }

        /// <summary>
        /// QuickDraw's DrawArc (FrameArc, FillArc and the ovals) with a one-pixel pen. Each scanline's oval runs
        /// from the centre out by half pixels while (2x/w)² + (2y/h)² stays within 1, y measured to the row's middle
        /// (InitOval, BumpOval); a frame takes away the oval a pixel inside. An arc keeps what lies between the rays
        /// at its start and stop angles, clockwise from 12 o'clock, each ray's position on a row worked out in 16.16
        /// fixed point from its slope.
        /// </summary>
        public void Arc(int left, int top, int right, int bottom, int startAngle, int arcAngle, bool hollow, ulong pattern)
        {
            if (Recording is { } recorder)
            {
                var rect = new QdRect(top, left, bottom, right);
                if (hollow)
                {
                    recorder.FrameArc(rect, startAngle, arcAngle);
                }
                else
                {
                    recorder.FillArc(rect, startAngle, arcAngle, pattern);
                }
            }

            _inner++;
            ArcCore(left, top, right, bottom, startAngle, arcAngle, hollow, pattern);
            _inner--;
        }

        private void ArcCore(int left, int top, int right, int bottom, int startAngle, int arcAngle, bool hollow, ulong pattern)
        {
            int width = right - left, height = bottom - top;
            if (width <= 0 || height <= 0 || arcAngle == 0)
            {
                return;
            }

            if (width > QuickDrawPlane || height > QuickDrawPlane)
            {
                // QuickDraw's coordinates are 16-bit, so no oval is wider or taller than its plane. Only a damaged
                // file's tiny drawing size, scaled up to the window, gives one, and it is not drawn.
                return;
            }

            if (arcAngle < 0)
            {
                startAngle += arcAngle;
                arcAngle = -arcAngle;
            }

            bool arc = arcAngle < 360;
            startAngle %= 360;
            if (startAngle < 0)
            {
                startAngle += 360;
            }

            int stopAngle = startAngle + arcAngle;
            if (stopAngle >= 360)
            {
                stopAngle -= 360;
            }

            bool inner = hollow && right - left > 2 && bottom - top > 2;
            var outer = OvalRows(left, width, height);
            var innerRows = inner ? OvalRows(left + 1, width - 2, height - 2) : [];
            int midH = (left + right) >> 1, midV = (top + bottom) >> 1;
            int aspect = FixRatio(width, height);
            long slope1 = FixMul(SlopeFromAngle(startAngle), aspect), slope2 = FixMul(SlopeFromAngle(stopAngle), aspect);
            long line1 = ((long)midH << 16) - slope1 * (height >> 1), line2 = ((long)midH << 16) - slope2 * (height >> 1);
            int flag1 = startAngle < 180 ? startAngle - 90 : 270 - startAngle;
            int flag2 = stopAngle < 180 ? stopAngle - 90 : 270 - stopAngle;
            bool obtuse = arcAngle >= 180;
            for (int v = top; v < bottom; v++)
            {
                if (arc && v == midV)
                {
                    // Below the middle the rays' roles swap.
                    (flag1, flag2) = (-flag2, -flag1);
                    (line1, line2) = (line2, line1);
                    (slope1, slope2) = (slope2, slope1);
                }

                var (outerLeft, outerRight) = outer[v - top];
                bool hasInner = inner && v >= top + 1 && v < bottom - 1;
                var (innerLeft, innerRight) = hasInner ? innerRows[v - top - 1] : (0, 0);
                if (!arc)
                {
                    Slabs(v, outerLeft, outerRight, hasInner, innerLeft, innerRight, pattern);
                }
                else
                {
                    int x1 = (int)(line1 >> 16), x2 = (int)(line2 >> 16);
                    bool active1 = flag1 < 0, active2 = flag2 < 0;
                    if (active1 && active2 && obtuse)
                    {
                        // Both rays in this half of an arc of 180° or more: everything but the wedge between them.
                        ArcSlabs(v, outerLeft, Math.Min(outerRight, x2), hasInner, innerLeft, Math.Min(innerRight, x2), pattern);
                        ArcSlabs(v, Math.Max(outerLeft, x1), outerRight, hasInner, Math.Max(innerLeft, x1), innerRight, pattern);
                    }
                    else if (active1 || active2 || obtuse)
                    {
                        int l = active1 ? Math.Max(outerLeft, x1) : outerLeft, r = active2 ? Math.Min(outerRight, x2) : outerRight;
                        int il = active2 ? Math.Min(innerLeft, x2) : innerLeft, ir = active1 ? Math.Max(innerRight, x1) : innerRight;
                        ArcSlabs(v, l, r, hasInner, il, ir, pattern);
                    }
                }

                line1 += slope1;
                line2 += slope2;
            }
        }

        private void ArcSlabs(int v, int left, int right, bool hasInner, int innerLeft, int innerRight, ulong pattern)
        {
            if (left >= right)
            {
                return;
            }

            if (hasInner)
            {
                PenFill(left, v, Math.Min(innerLeft, right), v + 1, pattern);
                PenFill(Math.Max(innerRight, left), v, right, v + 1, pattern);
            }
            else
            {
                PenFill(left, v, right, v + 1, pattern);
            }
        }

        private void Slabs(int v, int left, int right, bool hasInner, int innerLeft, int innerRight, ulong pattern)
        {
            if (hasInner)
            {
                PenFill(left, v, innerLeft, v + 1, pattern);
                PenFill(innerRight, v, right, v + 1, pattern);
            }
            else
            {
                PenFill(left, v, right, v + 1, pattern);
            }
        }

        // An oval's pixels on each scanline (InitOval, BumpOval): from the centre, half-pixel steps out while the sum of
        // the odd multiples of (h/w)² (16.16 squared to 32.32) has an integer part below h² − (2y)², then back while
        // it is above; y is twice the distance from the centre to the row's middle.
        // The width and height of QuickDraw's coordinate plane, from -32768 to 32767.
        private const int QuickDrawPlane = 65535;

        private static (int Left, int Right)[] OvalRows(int left, int width, int height)
        {
            var rows = new (int, int)[Math.Max(0, height)];
            long ratio = FixRatio(height, width);
            long odd = ratio * ratio, bump = 2 * odd, square = 0;
            long leftEdge = ((long)left << 16) + width * 32768L, rightEdge = leftEdge + 0x8000;
            long y = 1 - height, limit = 2L * height - 1;
            for (int row = 0; row < height; row++)
            {
                while ((square >> 32) < limit)
                {
                    rightEdge += 0x8000;
                    leftEdge -= 0x8000;
                    square += odd;
                    odd += bump;
                }

                while ((square >> 32) > limit)
                {
                    rightEdge -= 0x8000;
                    leftEdge += 0x8000;
                    odd -= bump;
                    square -= odd;
                }

                rows[row] = ((int)(leftEdge >> 16), (int)(rightEdge >> 16));
                limit -= 4 * (y + 1);
                y += 2;
            }

            return rows;
        }

        // SlopeFromAngle: −tan(angle) in 16.16, the run across for each row down along a ray from the centre.
        private static int SlopeFromAngle(int angle)
        {
            angle %= 180;
            if (angle == 90)
            {
                return -0x7FFFFFFF;
            }

            return (int)Math.Round(-Math.Tan(angle * Math.PI / 180) * 65536);
        }

        private static long FixMul(long a, long b) => (a * b + 0x8000) >> 16;

        // FixRatio, truncating.
        private static int FixRatio(int numerator, int denominator) => (int)(((long)numerator << 16) / denominator);

        public int Text(MacBitmapFont font, int x, int baseline, ReadOnlySpan<char> text, bool bold, bool italic = false)
        {
            int width = font.DrawText(_bitmap, _x + x, _y + baseline, text, bold, italic);
            if (Recording is { } recorder)
            {
                recorder.TextFont(font.Family);
                recorder.TextSize(font.Size);
                recorder.TextFace((bold ? 1 : 0) | (italic ? 2 : 0));
                recorder.MoveTo(x, baseline);
                recorder.TextMetrics(font.Ascent, font.Descent);
                recorder.DrawText(text, width);
            }

            return width;
        }
    }

    // Draws one chart (the main chart or the overlay) into the canvas.
    private sealed class ChartPainter(ChartDocument document, Chart chart, MacFontSet fonts, Canvas canvas, ExcelVersion version, ChartDevice device, ExcelLanguage language)
    {
        // Chart coordinates are the chart area's, inside the drawing's margins.
        private readonly int _left = chart.DrawingMargins.Left;
        // The chart area's foot stands the top margin up from the drawing's, so an odd twip the drawing leaves is above
        // the chart area (the Geneva 9 windows' screens).
        private readonly int _bottom = chart.DrawingMargins.Top;

        public void Paint()
        {
            // Excel draws the chart clipped to the chart area's rectangle (31.03).
            canvas.Unclipped = AreaRectangle(document.MainChart.ChartArea.Box);
            canvas.Clip(null);
            if (chart.Type == ChartType.Pie)
            {
                _engine = new ChartLayoutEngine(document, chart, fonts, version, device, language);
                DrawChartAndPlotAreas();
                DrawPie();
                DrawLegend();
                DrawTexts();
                DrawLabels();
                return;
            }

            _engine = new ChartLayoutEngine(document, chart, fonts, version, device, language);
            DrawChartAndPlotAreas();
            DrawGridlines();
            DrawAxes();
            DrawColumns();
            DrawAreaSeries();
            DrawSeries();
            DrawValueLabels();
            DrawCategoryLabels();
            DrawLegend();
            DrawTexts();
            DrawLabels();
        }

        // The titles and other text objects in their saved boxes: each line centred (or aligned) a pixel inside the
        // box, the first line's baseline a pixel and an ascent below its top. A chart without a title of its own but with
        // one named series has its name as the title, centred over the plot area at the top of the chart area.
        private void DrawTexts()
        {
            bool titled = false;
            foreach (var text in chart.Texts)
            {
                if (text.Kind == ChartTextKind.FreeText && text.IsArrow)
                {
                    DrawArrow(text);
                }
                else if (text.Kind is ChartTextKind.ChartTitle or ChartTextKind.ValueAxisTitle or ChartTextKind.CategoryAxisTitle or ChartTextKind.FreeText
                    && !text.IsAutomaticText && text.Text is { Length: > 0 } content)
                {
                    DrawArea(text.Area, text.Area.Box);
                    bool erase = UseTextColours(text, text.Area.Box) ?? (text.Area.BackgroundPattern is not (ChartPattern.Solid or ChartPattern.White) && !IsTransparent(text));
                    DrawTextBox(content, text.Area.Box, _engine.TextFont(text), text.HorizontalAlignment, text.IsVertical,
                        text.Kind == ChartTextKind.FreeText ? text.VerticalAlignment : ChartVerticalAlignment.Top,
                        text.Area.Border.Pattern != ChartPattern.None ? PenSize(text.Area.Border.Weight).Width : 0,
                        erase, WrapRoom(text));
                    canvas.ResetColours();
                }

                titled |= text.Kind == ChartTextKind.ChartTitle;
            }

            var series = document.GetSeries(chart);
            if (!titled && chart == document.MainChart && document.OverlayChart is null && series.Count == 1 && series[0].Name.Length > 0)
            {
                var style = _engine.TextFont(null);
                var font = style.Font;
                var area = chart.ChartArea.Box;
                var plot = chart.PlotArea.Box;
                Span<Range> lines = stackalloc Range[16];
                var (count, width) = ChartLayoutEngine.Wrap(series[0].Name, device.DotsAcross(area.Width * 4 / 5), style, lines);
                int boxWidth = device.TwipsAcross(width + 2), boxHeight = device.TwipsDown(count * (font.Ascent + font.Descent + font.Leading) + 2);
                // Below the chart area's border, which takes its weight and two pixels off the top (37.04).
                var border = chart.ChartArea.Border;
                int inset = border.Pattern != ChartPattern.None ? ((int)border.Weight + 2) * ScreenPixel : 0;
                // Centred over the plot area as 33.05 centres a title.
                var box = new ChartBox((short)(area.Height - inset - boxHeight), (short)((2 * plot.Left + plot.Width) / 2 - (boxWidth >> 1)), (short)boxHeight, (short)boxWidth);
                DrawTextBox(series[0].Name, box, style, ChartHorizontalAlignment.Center, wrapRoom: device.DotsAcross(area.Width * 4 / 5));
            }
        }

        // The room, in pixels, a title's lines were wrapped in when it was laid out (37.05–37.07): four-fifths of the
        // chart area's width for the chart title, a fifth beside the plot area or half below it for an axis title (the
        // other for vertical text); free text wraps in its box.
        private int WrapRoom(ChartText text)
        {
            int width = chart.ChartArea.Box.Width;
            return text.Kind switch
            {
                ChartTextKind.ChartTitle => device.DotsAcross(width * 4 / 5),
                ChartTextKind.ValueAxisTitle or ChartTextKind.CategoryAxisTitle
                    => device.DotsAcross(width / (((text.Kind == ChartTextKind.ValueAxisTitle) ^ chart.IsBar ^ text.IsVertical) ? 5 : 2)),
                _ => -1,
            };
        }

        // The chart area (the main chart's) and the plot area, before anything else (31.03).
        private void DrawChartAndPlotAreas()
        {
            if (chart == document.MainChart)
            {
                DrawArea(chart.ChartArea, chart.ChartArea.Box);
            }

            DrawArea(chart.PlotArea, chart.PlotArea.Box);
        }

        // An area (31.07–31.09): its box mapped as 38.04 maps it; a shadow (bits 11–8 = 4) a fortieth of the chart
        // area's smaller side down and right in black; the box filled with its background, or white under a shadow;
        // then framed with its border's pen.
        private void DrawArea(ChartAreaFormat format, ChartBox box)
        {
            bool shadow = format.HasShadow;
            if (format.BackgroundPattern == ChartPattern.None && format.Border.Pattern == ChartPattern.None && !shadow)
            {
                return;
            }

            var (left, top, right, bottom) = AreaRectangle(box);
            if (shadow)
            {
                var (areaLeft, areaTop, areaRight, areaBottom) = AreaRectangle(document.MainChart.ChartArea.Box);
                int offset = Math.Min((areaRight - areaLeft) / 40, (areaBottom - areaTop) / 40);
                canvas.Pattern(left + offset, top + offset, right + offset, bottom + offset, Patterns[0]);
            }

            // In colour the area's pattern takes its foreground colour for set pixels and its background colour for
            // clear ones, the background white where the two are the same or there is no pattern (31.07, 3a.00, 3a.01).
            var fore = format.ForegroundColor;
            canvas.SetColours(fore, format.BackgroundPattern == ChartPattern.None || format.BackgroundColor == fore ? ExcelColor.White : format.BackgroundColor);
            if (shadow || format.BackgroundPattern != ChartPattern.None)
            {
                var background = format.BackgroundPattern == ChartPattern.None ? ChartPattern.White : format.BackgroundPattern;
                canvas.Pattern(left, top, right, bottom, PatternBits(background));
            }

            // The border's pen takes its line's colour (38.00).
            canvas.SetColours(format.Border.Color, ExcelColor.White);
            if (format.Border.Pattern != ChartPattern.None)
            {
                // FrameRect with the border's pen (38.00): bands as wide and high as the pen, inside the box.
                var pen = PatternBits(format.Border.Pattern);
                var (width, height) = PenSize(format.Border.Weight);
                for (int i = 0; i < height; i++)
                {
                    canvas.Line(left, top + i, right - 1, top + i, pen);
                    canvas.Line(left, bottom - 1 - i, right - 1, bottom - 1 - i, pen);
                }

                for (int i = 0; i < width; i++)
                {
                    canvas.Line(left + i, top, left + i, bottom - 1, pen);
                    canvas.Line(right - 1 - i, top, right - 1 - i, bottom - 1, pen);
                }
            }

            canvas.ResetColours();
        }

        // A box as a pixel rectangle (38.04): its lower left corner mapped, and its size and 19 twips more mapped as
        // lengths up and across.
        private (int Left, int Top, int Right, int Bottom) AreaRectangle(ChartBox box)
        {
            var (left, bottom) = TextPoint(box.Left, box.Top);
            return (left, bottom - canvas.Down(box.Height + 19), left + canvas.Across(box.Width + 19), bottom);
        }

        // A text object (33.1b): each line aligned a pixel inside its box, the first baseline a pixel and an ascent
        // below the top, each erasing behind itself (33.0a) unless the box is filled solid or white. Vertical text
        // stacks its characters a line apart in a column an M wide (33.09).
        private void DrawTextBox(string content, ChartBox box, LabelFont style, ChartHorizontalAlignment alignment, bool vertical = false, ChartVerticalAlignment verticalAlignment = ChartVerticalAlignment.Top, int pen = 0, bool erase = true, int wrapRoom = -1)
        {
            var clip = AreaRectangle(box);
            canvas.Clip(clip);
            DrawTextInBox(content, box, style, alignment, vertical, verticalAlignment, pen, erase, wrapRoom, clip.Right);
            canvas.Clip(null);
        }

        // The text of a text object, its lines as they were wrapped when the object was laid out (in its room in pixels;
        // free text in its box), each aligned in the box's pixels.
        private void DrawTextInBox(string content, ChartBox box, LabelFont style, ChartHorizontalAlignment alignment, bool vertical, ChartVerticalAlignment verticalAlignment, int pen, bool erase, int wrapRoom, int clipRight)
        {
            var (font, bold, italic) = style;
            var (left, top) = TextPoint(box.Left, box.Top + box.Height);

            // A border moves the text in by its pen and narrows its room (33.1b).
            left += pen;
            top += pen;
            int inner = device.DotsAcross(box.Width) - 2 - 2 * pen;
            int lineHeight = font.Ascent + font.Descent + font.Leading;
            Span<Range> lines = stackalloc Range[64];
            int count = vertical ? content.Length : ChartLayoutEngine.Wrap(content, wrapRoom >= 0 ? wrapRoom : inner, style, lines).Lines;
            // Free text is aligned up and down in its room, the box less a pixel and the border (33.03).
            int room = canvas.Down(box.Height) - 1 - 2 * pen, textHeight = count * lineHeight;
            top += verticalAlignment switch
            {
                ChartVerticalAlignment.Center => (room - textHeight + 1) / 2,
                ChartVerticalAlignment.Bottom => room - textHeight,
                _ => 0,
            };
            if (vertical)
            {
                // As wide as an M, or a W from 1.01 on (33.1b in 1.00 and 1.01, 31.1b in 1.03, 33.1d in 1.5).
                int column = font.MeasureText(_engine.VerticalColumnCharacter, bold);
                int x = alignment switch
                {
                    ChartHorizontalAlignment.Left => left + 1,
                    ChartHorizontalAlignment.Right => left + 1 + inner - column,
                    _ => left + 1 + (inner - column) / 2,
                };

                // A column of characters erases one rectangle, as wide as the widest (33.0a).
                int widest = 0;
                foreach (char c in content)
                {
                    widest = Math.Max(widest, font.MeasureText([c], bold));
                }

                int baseline = top + 2 + font.Ascent;
                if (erase)
                {
                    canvas.Fill(x - 1, baseline - font.Ascent, Math.Min(x + widest, clipRight), baseline + font.Descent + (content.Length - 1) * lineHeight + 1, false);
                }

                for (int i = 0; i < content.Length; i++)
                {
                    canvas.Text(font, x, baseline + i * lineHeight, content.AsSpan(i, 1), bold, italic);
                }

                return;
            }

            for (int i = 0; i < Math.Min(count, lines.Length); i++)
            {
                var line = content.AsSpan()[lines[i]].TrimEnd(' ');
                int width = ChartLayoutEngine.MeasureLine(line, style) + style.ItalicExtra;
                int x = alignment switch
                {
                    ChartHorizontalAlignment.Left => left + 1,
                    ChartHorizontalAlignment.Right => left + 1 + inner - width,
                    _ => left + 1 + (inner + 1 - width) / 2,
                };

                TextLine(style, x, top + 1 + font.Ascent + i * lineHeight, line, erase, clipRight);
            }
        }

        // A line of text (33.09), on a rectangle erased from a pixel left of it to its end and from its ascent to a pixel
        // below its descent (33.0a), unless the text's box is filled solid or white.
        // Italic text erases half its ascent further right, and Excel 1.5 an eighth of the line height more (33.0a), but
        // no further than the right edge of the text's box, which the drawing is clipped to (31.06).
        private void TextLine(LabelFont style, int x, int baseline, ReadOnlySpan<char> line, bool erase = true, int clipRight = int.MaxValue)
        {
            var (font, bold, italic) = style;
            if (erase)
            {
                int extra = version >= ExcelVersion.Excel150 ? (font.Ascent + font.Descent + font.Leading) / 8 : 0;
                int right = Math.Min(x + font.MeasureText(line, bold) + style.ItalicExtra + extra, clipRight);
                canvas.Fill(x - 1, baseline - font.Ascent, right, baseline + font.Descent + 1, false);
            }

            canvas.Text(font, x, baseline, line, bold, italic);
        }

        // An arrow (52.00–52.04): its head at its tip (record offsets 42 and 44, mem 46 and 48) and its tail at the
        // point of its box nearest the tip. The head's barbs stand (length + 1) × 100 twips back along the arrow and
        // (width + 1) × 50 either side, worked out in pixels over the arrow's length (an integer Newton square root).
        // The shaft runs from the tail to the middle of the barbs, or to the tip when the head is open or there is
        // none; a filled head is a polygon filled with the arrow's pattern, an open one two lines.
        private void DrawArrow(ChartText arrow)
        {
            var line = arrow.ArrowLine;
            if (line.Pattern == ChartPattern.None)
            {
                return;
            }

            var pen = PatternBits(line.Pattern);
            var (tipH, tipV) = arrow.ArrowTip;
            var box = arrow.Area.Box;
            int tailH = tipH > box.Left + box.Width ? box.Left + box.Width : tipH < box.Left ? box.Left : box.Width / 2 + box.Left;
            int tailV = tipV > box.Top + box.Height ? box.Top + box.Height : tipV < box.Top ? box.Top : box.Height / 2 + box.Top;
            int back = canvas.Across(((int)arrow.HeadLength + 1) * 100);
            int side = -canvas.Down(((int)arrow.HeadWidth + 1) * 50);
            var tip = TextPoint(tipH, tipV);
            var tail = TextPoint(tailH, tailV);
            int dx = tip.X - tail.X, dy = tip.Y - tail.Y;
            int length = ArrowLength(dx, dy);
            if (length == 0)
            {
                length = 1;
            }

            long alongX = (long)back * dx, alongY = (long)back * dy, acrossX = (long)side * -dy, acrossY = (long)side * dx;
            var barb1 = ((int)(tip.X - (acrossX + alongX) / length), (int)(tip.Y - (acrossY + alongY) / length));
            var barb2 = ((int)(tip.X - (alongX - acrossX) / length), (int)(tip.Y - (alongY - acrossY) / length));
            bool hasHead = arrow.HeadStyle != ArrowHeadStyle.None, open = arrow.HeadStyle == ArrowHeadStyle.Open;
            // Under a filled head the shaft stops halfway between the barbs' middle and the tip (52.00).
            var end = hasHead && !open ? (((barb1.Item1 + barb2.Item1) / 2 + tip.X) / 2, ((barb1.Item2 + barb2.Item2) / 2 + tip.Y) / 2) : (tip.X, tip.Y);
            int weight = (int)line.Weight;
            // The pen is the weight's twips square (38.01), and every line starts half of it left and up (38.06).
            int offsetX = canvas.Across(-(ScreenPixel * (weight + 1) >> 1)), offsetY = -canvas.Down(ScreenPixel * (weight + 1) >> 1);
            canvas.PenSize = (canvas.Across(ScreenPixel * (weight + 1)), canvas.Down(ScreenPixel * (weight + 1)));
            canvas.Line(tail.X + offsetX, tail.Y + offsetY, end.Item1 + offsetX, end.Item2 + offsetY, pen);
            if (hasHead && open)
            {
                canvas.Line(barb1.Item1 + offsetX, barb1.Item2 + offsetY, tip.X + offsetX, tip.Y + offsetY, pen);
                canvas.Line(barb2.Item1 + offsetX, barb2.Item2 + offsetY, tip.X + offsetX, tip.Y + offsetY, pen);
            }
            else if (hasHead)
            {
                canvas.FillPolygon([(tip.X, tip.Y), barb2, barb1], pen);
            }

            canvas.PenSize = (1, 1);
        }

        // 52.02: a length by Newton's method in integers, from the larger side up.
        private static int ArrowLength(int dx, int dy)
        {
            if (dx == 0 && dy == 0)
            {
                return 0;
            }

            int estimate = Math.Max(Math.Abs(dy), Math.Abs(dx));
            while (true)
            {
                int next = (int)((long)dy * dy / estimate) / 2 + (int)((long)dx * dx / estimate) / 2 + estimate / 2;
                if (next <= estimate)
                {
                    return next;
                }

                estimate = next;
            }
        }

        private ChartLayoutEngine _engine = null!;

        // A chart point (twips) as a pixel, as text is placed: no pen offset.
        private (int X, int Y) TextPoint(int x, int y) => canvas.Point(_left + x, _bottom + y);

        // The value at a fraction of the way up the value axis's scale.
        private double Fraction(double value)
        {
            var scale = chart.ValueScale;
            double range = scale.Maximum - scale.Minimum;
            // A logarithmic scale holds its ends as powers of ten.
            if (scale.IsLogarithmic)
            {
                value = value > 0 ? Math.Log10(value) : scale.Minimum;
            }

            double f = range == 0 ? 0 : (value - scale.Minimum) / range;
            return scale.ValuesInReverseOrder ? 1 - f : f;
        }

        // Value labels at each major unit. Up an upright axis each is right-aligned a pixel inside the widest label's
        // box (37.09), which ends two tick lengths left of the plot area, and the box (lines and a pixel's margin) is
        // centred on the tick; along an axis across, each label's box is centred under its tick, its top two tick
        // lengths below the axis.
        private void DrawValueLabels()
        {
            var scale = chart.ValueScale;
            if (chart.ValueAxis.TickLabelPosition == TickLabelPosition.None || chart.ValueAxis.Line.Pattern == ChartPattern.None
                || scale.MajorUnit <= 0 || scale.Maximum <= scale.Minimum)
            {
                return;
            }

            var plot = chart.PlotArea.Box;
            var style = _engine.ValueFont;
            int room = _engine.ValueLabelRoom(chart.ChartArea.Box, plot.Width);
            Span<char> text = stackalloc char[256];
            int format = _engine.NumberLabelFormatFor(xAxis: false);
            int count = TickCount(value: true);
            if (count == 0)
            {
                // A major unit more than twice the range, which only a damaged file holds, leaves no labels.
                return;
            }

            double unit = ChartAutomaticScale.LimitUnit(scale, scale.MajorUnit);
            for (int i = 0; i <= count; i++)
            {
                double value = scale.Minimum + i * unit;
                int length = ChartLayoutEngine.FormatNumberLabel(scale.IsLogarithmic ? Math.Pow(10, value) : value, room, style, format, text, document.NumberFormatSource, language);
                if (chart.IsBar)
                {
                    DrawLabelBelow(text[..length], plot.Left + (int)((long)plot.Width * i / count), chart.ValueAxis, style);
                }
                else
                {
                    DrawLabelBeside(text[..length], plot.Top + (int)((long)plot.Height * i / count), ChartAxisKind.Value, style);
                }
            }
        }

        // Category labels, centred on their categories: under them in a column chart, beside them in a bar chart.
        private void DrawCategoryLabels()
        {
            if (chart.CategoryAxis.TickLabelPosition == TickLabelPosition.None || chart.CategoryAxis.Line.Pattern == ChartPattern.None)
            {
                return;
            }

            var series = document.GetSeries(chart);
            if (series.Count == 0)
            {
                return;
            }

            var style = _engine.CategoryFont;
            if (chart.XScale is { } xScale)
            {
                // A scatter chart's X labels, at each major unit, as the value labels are.
                var plot = chart.PlotArea.Box;
                int ticks = TickCount(value: false);
                Span<char> number = stackalloc char[256];
                int format = _engine.NumberLabelFormatFor(xAxis: true);
                double unit = ticks > 0 ? ChartAutomaticScale.LimitUnit(xScale, xScale.MajorUnit) : 0;
                for (int i = 0; i <= ticks && ticks > 0; i++)
                {
                    int length = ChartLayoutEngine.FormatNumberLabel(xScale.Minimum + i * unit, device.DotsAcross(plot.Width / Math.Max(1, ticks)), style, format, number, document.NumberFormatSource, language);
                    DrawLabelBelow(number[..length], plot.Left + (int)((long)plot.Width * i / ticks), chart.CategoryAxis, style);
                }

                return;
            }

            int categories = Math.Max(1, _engine.CategoryCount());
            int step = Math.Max(1, (int)chart.CategoriesBetweenTickLabels);
            for (int i = 0; i < categories; i += step)
            {
                string label = _engine.CategoryTickLabel(i, chart.PlotArea.Box.Width, chart.ChartArea.Box, out int slot);
                if (chart.IsBar)
                {
                    DrawLabelBeside(label, CategoryAt(i, categories), ChartAxisKind.Category, style);
                }
                else
                {
                    DrawLabelBelow(label, CategoryAt(i, categories), chart.CategoryAxis, style, slot);
                }
            }
        }

        // A label beside an upright axis: right-aligned a pixel inside the axis's widest label box, which ends two tick
        // lengths left of the plot area, the box a line and a pixel's margin high, centred on the label's place.
        private void DrawLabelBeside(ReadOnlySpan<char> label, int y, ChartAxisKind axis, LabelFont style)
        {
            var font = style.Font;
            var plot = chart.PlotArea.Box;
            int tick = (axis == ChartAxisKind.Value ? chart.ValueAxis : chart.CategoryAxis).TickLength;
            // The label's box is as wide as its text, trailing spaces included, and a pixel each side, ending two tick
            // lengths left of the plot area; its line is centred in the box's pixels by its width without them (33.1d,
            // 33.1f), so a trailing space moves the text right by half its width.
            int whole = ChartLayoutEngine.MeasureLine(label, style), trimmed = ChartLayoutEngine.MeasureLine(label.TrimEnd(' '), style);
            int boxWidth = device.TwipsAcross(whole + style.ItalicExtra + 2);
            int boxHeight = device.TwipsDown(font.Ascent + font.Descent + font.Leading + 2);
            // Centred on the label's place as 33.08 centres a box: half its height, truncated, below.
            var box = new ChartBox((short)(y - boxHeight / 2), (short)(plot.Left - 2 * tick - boxWidth), (short)boxHeight, (short)boxWidth);
            var (left, top) = TextPoint(box.Left, box.Top + boxHeight);
            var clip = AreaRectangle(box);
            canvas.Clip(clip);
            int inner = device.DotsAcross(boxWidth) - 2;
            bool erase = UseAxisColours(axis == ChartAxisKind.Value ? chart.ValueAxis : chart.CategoryAxis);
            TextLine(style, left + 1 + (inner + 1 - trimmed - style.ItalicExtra) / 2, top + 1 + font.Ascent, label, erase, clip.Right);
            canvas.Clip(null);
            canvas.ResetColours();
        }

        // A label along an axis across: its box (the text and a pixel's margin) centred on its place, the text a pixel
        // inside, the box's top two tick lengths below the axis.
        private void DrawLabelBelow(ReadOnlySpan<char> label, int x, ChartAxis axis, LabelFont style, int slot = int.MaxValue / 2)
        {
            var font = style.Font;
            // Next to the axis, the box's top stands two tick lengths below its line; low, below the plot area; high,
            // its foot two tick lengths above the plot area.
            var plot = chart.PlotArea.Box;
            Span<Range> lines = stackalloc Range[16];
            var (count, width) = ChartLayoutEngine.Wrap(label, slot, style, lines);
            count = Math.Max(1, Math.Min(count, lines.Length));
            int lineHeight = font.Ascent + font.Descent + font.Leading;
            int boxHeight = device.TwipsDown(count * lineHeight + 2);
            int topAt = axis.TickLabelPosition switch
            {
                TickLabelPosition.Low => plot.Top - 2 * axis.TickLength,
                TickLabelPosition.High => plot.Top + plot.Height + 2 * axis.TickLength + boxHeight,
                _ => axis.LineAt - 2 * axis.TickLength,
            };
            int boxWidth = device.TwipsAcross(width + 2);
            var box = new ChartBox((short)(topAt - boxHeight), (short)(x - boxWidth / 2), (short)boxHeight, (short)boxWidth);
            var (boxLeft, top) = TextPoint(box.Left, topAt);
            var clip = AreaRectangle(box);
            canvas.Clip(clip);
            int inner = device.DotsAcross(boxWidth) - 2;
            bool erase = UseAxisColours(axis);
            for (int i = 0; i < count; i++)
            {
                var line = label[lines[i]].TrimEnd(' ');
                int lineWidth = ChartLayoutEngine.MeasureLine(line, style) + style.ItalicExtra;
                TextLine(style, boxLeft + 1 + (inner - lineWidth + 1) / 2, top + 1 + font.Ascent + i * lineHeight, line, erase, clip.Right);
            }

            canvas.Clip(null);
            canvas.ResetColours();
        }

        // The middle of a category along the category axis: centred in its share when the value axis crosses between
        // categories, otherwise at its share's edges.
        private int CategoryAt(int index, int categories)
        {
            var plot = chart.PlotArea.Box;
            int start = chart.IsBar ? plot.Top : plot.Left, length = chart.IsBar ? plot.Height : plot.Width;
            return chart.ValueAxisCrossesBetweenCategories
                ? start + (int)((long)length * (2 * index + 1) / (2 * categories))
                : start + (categories <= 1 ? 0 : (int)((long)length * index / (categories - 1)));
        }

        // The 15 patterns, as QuickDraw patterns (spec §16.4).
        private static ReadOnlySpan<ulong> Patterns =>
        [
            0xFFFFFFFFFFFFFFFF, 0xEEBBEEBBEEBBEEBB, 0x55AA55AA55AA55AA, 0x8822882288228822, 0x0000000000000000,
            0xFFFF0000FFFF0000, 0xCCCCCCCCCCCCCCCC, 0xCC663399CC663399, 0x993366CC993366CC, 0x808080FF80808080,
            0x8041221408142241, 0xFCF9F3E7CF9F3F7E, 0x03060C183060C081, 0x3F9FCFE7F3F9FC7E, 0xC06030180C060381,
        ];

        // A pattern's bits; a damaged file can hold a number past the 15 patterns.
        private static ulong PatternBits(ChartPattern pattern)
            => pattern is > ChartPattern.None and <= ChartPattern.ThinDiagonalDown
                ? Patterns[(int)pattern - 1]
                : throw new ExcelFormatException($"The chart uses pattern {(int)pattern}, which Excel does not define.");

        private ChartPointFormat SeriesFormat(int series) => ChartAutomaticFormat.FormatOf(chart, series);

        private int AutomaticIndex(Chart owner, int series) => ChartAutomaticFormat.Index(document, owner, series);

        // In Excel 1.00 and 1.03 a column or area chart with drop lines starts its automatic patterns 2 on, or 4 with
        // 50% grey drop lines (3c.03); Excel 1.5 starts them at black whatever the drop lines.
        private int PatternStart(Chart owner)
            => version < ExcelVersion.Excel150 && owner.Type is ChartType.ColumnOrBar or ChartType.Area && owner.DropLines.Pattern != ChartPattern.None
                ? (owner.DropLines.Pattern == (ChartPattern)3 ? 4 : 2) : 0;

        // An automatic area takes the patterns in turn, series by series (3c.03, 3c.09). On a colour screen a pattern
        // lasts for as many series as there are colours less one, 7, and skips white: series 1 to 7 are solid.
        private ChartPattern AreaPattern(int series)
        {
            var format = SeriesFormat(series);
            if (!format.AutomaticArea)
            {
                return format.AreaPattern;
            }

            int index = AutomaticIndex(chart, series);
            return canvas.Colour ? AutomaticPattern(index) : (ChartPattern)((PatternStart(chart) + index) % PatternCount + 1);
        }

        private const int ExcelColours = ChartAutomaticFormat.ExcelColours;

        private const int AutomaticColours = ChartAutomaticFormat.AutomaticColours;

        private const int PatternCount = ChartAutomaticFormat.PatternCount;

        // A series' area colours on a colour screen, for its pattern's set and clear pixels (3c.04): its own, or for an
        // automatic area Excel's colours in turn after white, skipping the colour of the drop lines (for the first eight
        // series) or of a plot or chart area with the same pattern, else white itself (3c.03, 3c.08). The clear pixels
        // are white, or black behind a white series. Two colours the same leave the clear pixels white.
        private (ExcelColor Fore, ExcelColor Back) AreaColours(int series) => AreaColours(chart, series, SeriesFormat(series));

        private (ExcelColor Fore, ExcelColor Back) AreaColours(Chart owner, int series, ChartPointFormat format)
        {
            if (!canvas.Colour)
            {
                return (ExcelColor.Black, ExcelColor.White);
            }

            if (!format.AutomaticArea)
            {
                var fore = format.AreaForegroundColor;
                return (fore, format.AreaBackgroundColor == fore ? ExcelColor.White : format.AreaBackgroundColor);
            }

            int index = AutomaticIndex(owner, series);
            var skip = index <= ExcelColours && owner.DropLines.Pattern != ChartPattern.None ? owner.DropLines.Color : AvoidedColour(owner, index);
            var colour = AutomaticColour(index, skip);
            return (colour, colour == ExcelColor.White ? ExcelColor.Black : ExcelColor.White);
        }

        private static ExcelColor AvoidedColour(Chart owner, int index) => ChartAutomaticFormat.AvoidedColour(owner, index);

        // A series' line, its pattern and colour (3c.03 in 1.5). In Excel 1.5 a line chart of more than one series whose
        // lines are automatic and which has no markers tells its series apart by their lines: on a colour screen each
        // takes Excel's colours in turn, avoiding as an area does, and for each round of seven the next line pattern; in
        // black and white, where Excel counts two colours, each series takes the next pattern. Otherwise the line is its
        // own, black while automatic.
        private (ChartPattern Pattern, ExcelColor Colour) SeriesLine(Chart owner, int series, ChartPointFormat format)
        {
            if (version >= ExcelVersion.Excel150 && owner.Type == ChartType.Line && format.AutomaticLine && !format.AutomaticMarker
                && format.Marker == ChartMarker.None && document.GetSeries(owner).Count > 1)
            {
                int index = AutomaticIndex(owner, series);
                return canvas.Colour
                    ? ((ChartPattern)(index / AutomaticColours % PatternCount + 1), AutomaticColour(index, AvoidedColour(owner, index)))
                    : ((ChartPattern)(index % PatternCount + 1), ExcelColor.Black);
            }

            return (format.Line.Pattern, LineColour(format));
        }

        private static ExcelColor AutomaticColour(int index, ExcelColor skip) => ChartAutomaticFormat.Colour(index, skip);

        private static ChartPattern AutomaticPattern(int index) => ChartAutomaticFormat.ColourPattern(index);

        // An automatic marker (3c.03): the markers in turn, series by series, the first eight in Excel 1.00 to 1.04 and
        // all nine, the dash too, in Excel 1.5 (whose screen record counts them, g29ae); on a colour screen each lasts
        // for a round of colours.
        private ChartMarker AutomaticMarker(Chart owner, int series)
        {
            int index = AutomaticIndex(owner, series);
            int markers = version >= ExcelVersion.Excel150 ? MarkerCount15 : MarkerCount;
            return (ChartMarker)((canvas.Colour ? index / AutomaticColours : index) % markers + 1);
        }

        private const int MarkerCount = ChartAutomaticFormat.MarkerCount;

        private const int MarkerCount15 = ChartAutomaticFormat.MarkerCount15;

        // A marker's colours on a colour screen, of its set pixels and of its mask's (3c.03 in 1.5): a line chart's
        // automatic marker takes Excel's colours in turn after white, on white, a scatter chart's its series' area
        // colours, and any other its point format's.
        private (ExcelColor Fore, ExcelColor Back) MarkerColours(Chart owner, int series, ChartPointFormat format)
        {
            if (!canvas.Colour)
            {
                return (ExcelColor.Black, ExcelColor.White);
            }

            if (owner.Type == ChartType.Scatter)
            {
                return AreaColours(owner, series, format);
            }

            if (format.AutomaticMarker)
            {
                return (AutomaticColour(AutomaticIndex(owner, series), ExcelColor.White), ExcelColor.White);
            }

            // Two colours the same leave the mask white, as for an area (`Draw Colour Markers 1.5`).
            var fore = format.AreaForegroundColor;
            return (fore, format.AreaBackgroundColor == fore ? ExcelColor.White : format.AreaBackgroundColor);
        }

        // A series' line colour: black while the line is automatic (3c.03 in 1.5), else its own.
        private static ExcelColor LineColour(ChartPointFormat format) => format.AutomaticLine ? ExcelColor.Black : format.Line.Color;

        // Column charts (39.03, 39.04, 39.00): each category's share of the plot area holds its series' columns, a
        // column 100 units wide, the next series' a column and the overlap further on, and half the gap between
        // clusters either side. Each column runs from where the category axis crosses to its value; its corners are
        // mapped to pixels, a column no pixel wide made one wide, and it is filled with its pattern and framed.
        private void DrawColumns()
        {
            if (chart.Type != ChartType.ColumnOrBar)
            {
                return;
            }

            // A bar chart's categories run up the plot area (37.24), its values across.
            ClipToSeries();
            bool bar = chart.IsBar;
            var plot = chart.PlotArea.Box;
            var all = document.GetSeries(chart);
            int categories = Math.Max(1, _engine.CategoryCount());
            bool between = chart.ValueAxisCrossesBetweenCategories;
            int spans = Math.Max(1, TickCount(value: false));
            int start = bar ? plot.Top : plot.Left, length = bar ? plot.Height : plot.Width;
            int category = length / spans;
            // A stacked column runs from the running total of the values' sizes below it; it still stands beside the
            // series before it unless the overlap puts it on top (39.04).
            bool stacked = chart.IsStacked;
            int units = chart.ClusterSpacing + (all.Count - 1) * (100 + chart.Overlap) + 100;
            int width = units == 0 ? category : (int)((long)category * 100 / units);
            int halfGap = (int)((long)width * chart.ClusterSpacing / 100) / 2;
            int step = (int)((long)width * chart.Overlap / 100) + width;
            var scale = chart.ValueScale;
            int baseAt = ValueAt(Math.Min(Math.Max(scale.CrossesAt, scale.Minimum), scale.Maximum));
            var labels = new List<(int Series, int Point, int Middle, int End, bool Below, bool Centred)>();
            // Stacked columns and bars of more than one series are labelled over the middle of their own part (39.01,
            // 39.04): a column's label centred on it both ways, a bar's centred across with its foot on the bar's upper
            // edge.
            bool centred = stacked && all.Count > 1;
            for (int s = 0; s < all.Count; s++)
            {
                var values = all[s].Values;
                var pattern = AreaPattern(s);
                var format = SeriesFormat(s);
                for (int i = 0; i < values.Count && i < categories; i++)
                {
                    int from = start + (int)((long)length * i / spans) + s * step + halfGap - (between ? 0 : category / 2);
                    int at, foot = baseAt;
                    if (stacked)
                    {
                        foot = s == 0 ? baseAt : ValueAt(StackedTotal(all, s - 1, i));
                        at = ValueAt(StackedTotal(all, s, i));
                    }
                    else
                    {
                        at = ValueAt(values[i].ToDouble());
                    }

                    int low = Math.Min(at, foot), high = Math.Max(at, foot);
                    var (x1, y1) = bar ? TextPoint(low, from + width) : TextPoint(from, high);
                    var (x2, y2) = bar ? TextPoint(high, from) : TextPoint(from + width, low);
                    // A column's label is drawn even when the column is too short to draw.
                    if (PointLabels)
                    {
                        // The middle is each edge halved and the halves added (39.04), a twip short of it when both are odd.
                        labels.Add((s, i, centred && bar ? from + width : from / 2 + (from + width) / 2, centred ? at / 2 + foot / 2 : at, at < baseAt, centred));
                    }

                    // A column no pixel wide is drawn a pixel wide; one no pixel high is not drawn.
                    if (bar)
                    {
                        if (y2 == y1)
                        {
                            y2++;
                        }

                        if (x2 == x1)
                        {
                            continue;
                        }
                    }
                    else
                    {
                        if (x2 == x1)
                        {
                            x2++;
                        }

                        if (y2 == y1)
                        {
                            continue;
                        }
                    }

                    if (pattern != ChartPattern.None)
                    {
                        var (fore, back) = AreaColours(s);
                        canvas.SetColours(fore, back);
                        canvas.Pattern(x1, y1, x2, y2, PatternBits(pattern));
                    }

                    if (format.AutomaticLine || format.Line.Pattern != ChartPattern.None)
                    {
                        canvas.SetColours(format.Line.Color, ExcelColor.White);
                        canvas.Frame(x1, y1, x2, y2);
                    }

                    canvas.ResetColours();
                }
            }

            // Point labels (39.01) stand 2 pixels beyond a column's end, centred on it: above, or below one that runs
            // down; beside a bar's end, centred on it.
            canvas.Clip(null);
            foreach (var (s, i, middle, end, below, centredLabel) in labels)
            {
                var template = chart.PointLabelTemplate;
                string text = ValueLabel(all[s].Values[i].ToDouble(), template, all[s], i);
                int gap = 2 * ScreenPixel;
                if (centredLabel)
                {
                    if (bar)
                    {
                        DrawLabel(template, text, end, middle, 0, 0);
                    }
                    else
                    {
                        DrawLabel(template, text, middle, end, 0, 1);
                    }
                }
                else if (bar)
                {
                    DrawLabel(template, text, below ? end - gap : end + gap, middle, below ? 2 : 1, 1);
                }
                else
                {
                    DrawLabel(template, text, middle, below ? end - gap : end + gap, 0, below ? 2 : 0);
                }
            }
        }

        // The running total of the values' sizes at a category up to and including a series, as a percentage of the
        // category's total in a 100% chart.
        private double StackedTotal(IReadOnlyList<ChartSeries> all, int series, int point)
        {
            double sum = 0, total = 0;
            for (int s = 0; s < all.Count; s++)
            {
                double size = point < all[s].Values.Count ? Math.Abs(all[s].Values[point].ToDouble()) : 0;
                total += size;
                if (s <= series)
                {
                    sum += size;
                }
            }

            return chart.IsPercent ? (total == 0 ? 0 : sum * 100 / total) : sum;
        }

        // Columns and areas are clipped to the plot area; a line chart's lines and markers, and data labels, are not.
        // The series are clipped to the plot area within the chart area (31.03, 31.06), its foot taken three of the
        // device's pixels lower for line, area and scatter charts, and a scatter chart's right side as much further.
        private (int Left, int Top, int Right, int Bottom) SeriesClip()
        {
            var (left, top, right, bottom) = PlotRectangle();
            if (chart.Type is ChartType.Line or ChartType.Area or ChartType.Scatter)
            {
                bottom += device.SeriesClipDown;
            }

            if (chart.Type == ChartType.Scatter)
            {
                right += device.SeriesClipAcross;
            }

            var (areaLeft, areaTop, areaRight, areaBottom) = AreaRectangle(chart.ChartArea.Box);
            return (Math.Max(left, areaLeft), Math.Max(top, areaTop), Math.Min(right, areaRight), Math.Min(bottom, areaBottom));
        }

        private void ClipToSeries() => canvas.Clip(SeriesClip());

        // Excel 1.5 draws a line chart's lines clipped as its markers are, to the plot area widened by 4 pixels (5a.00 in
        // 1.5), where 1.00 clips them to the series' clip.
        private void ClipToLines()
        {
            if (version >= ExcelVersion.Excel150 && chart.Type == ChartType.Line)
            {
                ClipToWidenedPlotArea();
            }
            else
            {
                ClipToSeries();
            }
        }

        // An area's base at a category (55.02): the tops of the series below it when stacked; otherwise the category
        // axis's line, moved half a pen (10 twips) toward the area's top, so the area leaves the axis's line showing.
        private int AreaBase(int series, int top, int? below)
        {
            if (below is { } stackedBase)
            {
                return stackedBase;
            }

            int axis = chart.CategoryAxis.LineAt;
            bool upward = top - axis >= 0;
            if (chart.ValueScale.ValuesInReverseOrder)
            {
                upward = !upward;
            }

            return axis + (upward ? ScreenPixel / 2 : -ScreenPixel / 2);
        }

        // Where a value falls along the value axis, in twips from the chart area's foot or left (37.23).
        private int ValueAt(double value)
        {
            var plot = chart.PlotArea.Box;
            return chart.IsBar ? plot.Left + (int)(plot.Width * Fraction(value)) : plot.Top + (int)(plot.Height * Fraction(value));
        }

        // Area charts (55.00, 55.01): each series a polygon along its tops and back along its base (the series
        // below's tops when stacked, which adds the values' sizes; otherwise where the category axis crosses),
        // filled with its pattern, then its border drawn through the polygon's points.
        private void DrawAreaSeries()
        {
            if (chart.Type != ChartType.Area)
            {
                return;
            }

            var all = document.GetSeries(chart);
            int categories = Math.Max(1, _engine.CategoryCount());
            var scale = chart.ValueScale;
            var below = new double[categories];
            ClipToSeries();
            var points = new List<(int X, int Y)>();
            var labels = new List<(int Series, int X, int Y)>();
            double[] topsOfLast = [];
            for (int s = 0; s < all.Count; s++)
            {
                var values = all[s].Values;
                int count = Math.Min(values.Count, categories);
                var tops = new double[categories];
                for (int i = 0; i < count; i++)
                {
                    double value = values[i].ToDouble();
                    tops[i] = chart.IsStacked ? below[i] + Math.Abs(value) : value;
                }

                points.Clear();
                for (int i = 0; i < count; i++)
                {
                    points.Add(TextPoint(CategoryAt(i, categories), ValueAt(tops[i])));
                }

                for (int i = count - 1; i >= 0; i--)
                {
                    points.Add(TextPoint(CategoryAt(i, categories), AreaBase(s, ValueAt(tops[i]), chart.IsStacked && s > 0 ? ValueAt(below[i]) : null)));
                }

                var pattern = AreaPattern(s);
                var (fore, back) = AreaColours(s);
                canvas.SetColours(fore, back);
                canvas.FillPolygon(System.Runtime.InteropServices.CollectionsMarshal.AsSpan(points), pattern == ChartPattern.None ? null : PatternBits(pattern));

                var format = SeriesFormat(s);
                canvas.SetColours(LineColour(format), ExcelColor.White);
                if (count > 0 && (format.AutomaticLine || format.Line.Pattern != ChartPattern.None))
                {
                    // The border (55.01) runs along the tops, clipped short of the last point; down the right side a
                    // pen in, from the last point (a pen lower when the tops fall to it) to a pen above the base; and
                    // down the left side from the first point to a pen above the base. It does not run along the base.
                    var (clipLeft, clipTop, clipRight, clipBottom) = SeriesClip();
                    var last = points[count - 1];
                    canvas.Clip((clipLeft, clipTop, Math.Min(clipRight, last.X), clipBottom));
                    for (int i = 0; i < count - 1; i++)
                    {
                        canvas.Line(points[i].X, points[i].Y, points[i + 1].X, points[i + 1].Y);
                    }

                    int rightTop = count > 1 && last.Y < points[count - 2].Y ? last.Y + 1 : last.Y;
                    canvas.Line(last.X - 1, rightTop, points[count].X - 1, points[count].Y - 1);
                    canvas.Line(points[0].X, points[0].Y, points[^1].X, points[^1].Y - 1);
                    ClipToSeries();
                }

                canvas.ResetColours();

                if (chart.DefaultSeriesFormat.SeriesLabel && count > 0)
                {
                    // Halfway between the middles of the two middle categories (55.03): one category when there is
                    // an odd number.
                    int a = (count - 1) / 2, b = count / 2;
                    int middleA = (ValueAt(tops[a]) + AreaBase(s, ValueAt(tops[a]), chart.IsStacked && s > 0 ? ValueAt(below[a]) : null)) / 2;
                    int middleB = (ValueAt(tops[b]) + AreaBase(s, ValueAt(tops[b]), chart.IsStacked && s > 0 ? ValueAt(below[b]) : null)) / 2;
                    labels.Add((s, (CategoryAt(a, categories) + CategoryAt(b, categories)) / 2, (middleA + middleB) / 2));
                }

                if (chart.IsStacked)
                {
                    Array.Copy(tops, below, count);
                }

                topsOfLast = tops;
            }

            // Drop lines from the top series' points, once every area is drawn (55.00).
            if (all.Count > 0)
            {
                for (int i = 0; i < Math.Min(all[^1].Values.Count, categories); i++)
                {
                    DrawDropLine(CategoryAt(i, categories), ValueAt(topsOfLast[i]));
                }
            }

            canvas.Clip(null);

            // A series' label (55.03) is centred halfway up the series between its two middle categories, once every
            // area is drawn.
            foreach (var (s, x, y) in labels)
            {
                DrawLabel(chart.SeriesLabelTemplate, all[s].Name, x, y, 0);
            }
        }

        // Whether every point is labelled (31.0c, 33.10): the chart's default series format says so, whatever a series'
        // own format says, and a series label there takes the place of the point labels.
        private bool PointLabels => chart.DefaultSeriesFormat is { PointLabels: true, SeriesLabel: false };

        // Excel's sines of whole degrees from 0 to 90, scaled by 32767 (in its resources at 0x6548 of 1.00).
        private static ReadOnlySpan<short> Sines =>
        [
            0, 572, 1144, 1715, 2286, 2856, 3425, 3993, 4560, 5126, 5690, 6252, 6813,
            7371, 7927, 8481, 9032, 9580, 10126, 10668, 11207, 11743, 12275, 12803, 13328, 13848,
            14364, 14876, 15383, 15886, 16384, 16876, 17364, 17846, 18323, 18794, 19260, 19720, 20173,
            20621, 21062, 21497, 21925, 22347, 22762, 23170, 23571, 23964, 24351, 24730, 25101, 25465,
            25821, 26169, 26509, 26841, 27165, 27481, 27788, 28087, 28377, 28659, 28932, 29196, 29451,
            29697, 29934, 30162, 30381, 30591, 30791, 30982, 31163, 31335, 31498, 31650, 31794, 31927,
            32051, 32165, 32269, 32364, 32448, 32523, 32587, 32642, 32687, 32722, 32747, 32762, 32767,
        ];

        // 56.06: the sine of a whole number of degrees, from the table.
        private static int Sine(int angle)
        {
            angle %= 360;
            if (angle < 0)
            {
                angle += 360;
            }

            bool positive = angle <= 180;
            if (!positive)
            {
                angle -= 180;
            }

            if (angle > 90)
            {
                angle = 180 - angle;
            }

            return positive ? Sines[angle] : -Sines[angle];
        }

        // Pie charts (56.00–56.05): the pie a circle in the middle of the plot area, as wide as its smaller side
        // allows; each slice from the running total of the values' sizes so far, as a share of 360°, turned by the
        // first slice's angle. A slice is filled (FillArc), then its edge drawn (FrameArc) with its two radii.
        private void DrawPie()
        {
            var all = document.GetSeries(chart);
            if (all.Count == 0)
            {
                return;
            }

            var values = all[0].Values;
            var plot = chart.PlotArea.Box;
            // The pie shrinks to leave room for the slice pulled out furthest (56.0e, 56.0f).
            int furthest = 0;
            for (int i = 0; i < values.Count; i++)
            {
                furthest = Math.Max(furthest, (short)SeriesFormat(i).Explosion);
            }

            int diameter = (int)((long)Math.Min(plot.Width, plot.Height) * 100 / (furthest + 100));
            int left = plot.Left + (plot.Width - diameter) / 2, bottom = plot.Top + (plot.Height - diameter) / 2;
            var (x1, y1) = TextPoint(left, bottom + diameter);
            var (x2, y2) = TextPoint(left + diameter, bottom);
            double total = 0;
            foreach (var value in values)
            {
                total += Math.Abs(value.ToDouble());
            }

            if (total == 0)
            {
                total = 1;
            }

            double sum = 0;
            int previous = 0;
            var angles = new List<int>(values.Count);
            for (int i = 0; i < values.Count; i++)
            {
                sum += Math.Abs(values[i].ToDouble());
                double exact = sum * (360 / total);
                // The conversion to whole degrees truncates (`Draw Pie Values`: 20.57° is drawn at 20°).
                int angle = i == values.Count - 1 ? 360 : (int)exact;
                int start = previous, arc = angle - previous;
                previous = angle;
                angles.Add(angle);
                if (arc < 0)
                {
                    arc += 360;
                }

                if (arc <= 0)
                {
                    continue;
                }

                start += chart.FirstSliceAngle;
                var format = SeriesFormat(i);
                // An automatic slice is filled only when the chart varies by category (3c.03), counting the slices.
                var pattern = !format.AutomaticArea ? format.AreaPattern : !chart.VaryByCategory ? ChartPattern.None
                    : canvas.Colour ? AutomaticPattern(i) : (ChartPattern)(i % PatternCount + 1);
                // A slice pulled out moves along its middle by its share of the radius (56.0d).
                int dx = 0, dy = 0;
                if (format.Explosion != 0)
                {
                    int distance = (int)((long)diameter * (short)format.Explosion / 200);
                    int middle = start + arc / 2;
                    dx = canvas.Across((int)((long)distance * Sine(middle) / 0x7FFF));
                    dy = -canvas.Down((int)((long)distance * Sine(middle + 90) / 0x7FFF));
                }

                if (pattern != ChartPattern.None)
                {
                    var (fore, back) = AreaColours(chart, i, format);
                    canvas.SetColours(fore, back);
                    canvas.Arc(x1 + dx, y1 + dy, x2 + dx, y2 + dy, start, arc, hollow: false, PatternBits(pattern));
                }

                if (format.AutomaticLine || format.Line.Pattern != ChartPattern.None)
                {
                    canvas.SetColours(LineColour(format), ExcelColor.White);
                    DrawSlice(x1 + dx, y1 + dy, x2 + dx, y2 + dy, start, arc);
                }

                canvas.ResetColours();
            }

            DrawPieLabels(diameter, angles);
        }

        // A point label's text: the value in its series' values format (`Draw Labels Format`), General in the room
        // of a long line when that is General (`Draw Labels General`).
        private string ValueLabel(double value, ChartText template, ChartSeries series, int point)
        {
            Span<char> number = stackalloc char[256];
            int length = ChartLayoutEngine.FormatNumberLabel(value, 1000, _engine.TextFont(template), _engine.LabelFormat(series, point, categories: false), number, document.NumberFormatSource, language);
            return number[..length].ToString();
        }

        // Pie data labels (31.0c, 33.10, 56.0b, 56.0c): the chart's default series format says whether every slice is
        // labelled, with its category for a series label or else with its point label: its value, or with the slice's
        // own percentages flag its share. A label is laid out in a fifth of the chart area's width and stands 9/8 of the
        // radius out along its slice's middle, centred on that point up and down; across, centred when the point is
        // within an eighth of the diameter of the pie's middle, otherwise starting at it on the right and ending at it
        // on the left (33.08).
        private void DrawPieLabels(int diameter, IReadOnlyList<int> angles)
        {
            var labels = chart.DefaultSeriesFormat;
            if (!labels.SeriesLabel && !labels.PointLabels)
            {
                return;
            }

            var values = document.GetSeries(chart)[0].Values;
            var plot = chart.PlotArea.Box;
            int centreX = plot.Left + plot.Width / 2, centreY = plot.Top + plot.Height / 2;
            Span<char> number = stackalloc char[64];
            for (int i = 0; i < values.Count; i++)
            {
                var format = SeriesFormat(i);
                var template = labels.SeriesLabel ? chart.SeriesLabelTemplate : chart.PointLabelTemplate;
                string text = labels.SeriesLabel ? _engine.CategoryText(i, number).ToString() : _engine.PieValueLabel(i);
                int middle = (i == 0 ? 0 : angles[i - 1]) + angles[i];
                middle = middle / 2 + chart.FirstSliceAngle;
                int offsetX = 0, offsetY = 0;
                if (format.Explosion != 0)
                {
                    int distance = (int)((long)diameter * (short)format.Explosion / 200);
                    offsetX = (int)((long)distance * Sine(middle) / 0x7FFF);
                    offsetY = (int)((long)distance * Sine(middle + 90) / 0x7FFF);
                }

                int edgeX = (int)((long)(diameter / 2) * Sine(middle) / 0x7FFF), edgeY = (int)((long)(diameter / 2) * Sine(middle + 90) / 0x7FFF);
                int anchorX = centreX + offsetX + (int)((long)edgeX * 9 / 8), anchorY = centreY + offsetY + (int)((long)edgeY * 9 / 8);
                int align = Math.Abs(edgeX) < diameter / 8 ? 0 : edgeX >= 0 ? 1 : 2;
                DrawLabel(template, text, anchorX, anchorY, align);
            }
        }

        // A data label laid out in a fifth of the chart area's width, its box placed by 33.08 at a point: across
        // centred (0), starting there (1) or ending there (2); up and down with its foot there (0), centred (1) or its
        // top there (2).
        private void DrawLabel(ChartText template, string text, int x, int y, int align, int vertical = 1)
            => _labels.Add((template, text, x, y, align, vertical));

        // The data labels, which Excel draws last, after the legend and the titles (31.03, 31.0c).
        private readonly List<(ChartText Template, string Text, int X, int Y, int Align, int Vertical)> _labels = [];

        private void DrawLabels()
        {
            foreach (var (template, text, x, y, align, vertical) in _labels)
            {
                DrawLabelNow(template, text, x, y, align, vertical);
            }

            _labels.Clear();
        }

        private void DrawLabelNow(ChartText template, string text, int x, int y, int align, int vertical)
        {
            var style = _engine.TextFont(template);
            var font = style.Font;
            Span<Range> lines = stackalloc Range[16];
            var (count, width) = ChartLayoutEngine.Wrap(text, device.DotsAcross(chart.ChartArea.Box.Width / 5), style, lines);
            int lineHeight = font.Ascent + font.Descent + font.Leading;
            int boxWidth = device.TwipsAcross(width + 2), boxHeight = device.TwipsDown(Math.Max(1, count) * lineHeight + 2);
            int left = align switch { 0 => x - (boxWidth >> 1), 1 => x, _ => x - boxWidth };
            int bottom = vertical switch { 0 => y, 1 => y - (boxHeight >> 1), _ => y - boxHeight };
            var box = new ChartBox((short)bottom, (short)left, (short)boxHeight, (short)boxWidth);
            var (boxLeft, boxTop) = TextPoint(left, bottom + boxHeight);
            bool erase = UseTextColours(template, box) ?? !IsTransparent(template);
            DrawTextBox(text, box, style, template.HorizontalAlignment, erase: erase, wrapRoom: device.DotsAcross(chart.ChartArea.Box.Width / 5));
            canvas.ResetColours();
        }

        // On a colour screen, sets the port to the colours of an axis's tick labels, which have the chart area behind them,
        // and returns whether they erase; in black and white they always do.
        private bool UseAxisColours(ChartAxis axis)
        {
            if (!canvas.Colour)
            {
                return true;
            }

            var colours = ChartTextColours.OnColourScreen(axis.Font, chart);
            canvas.SetColours(colours.Text, colours.Background);
            return colours.Erases;
        }

        // On a colour screen, sets the port to a text object's colours (33.1c, 33.1d in 1.5) and returns whether its lines
        // erase, in the background colour; in black and white returns null. A data label or free text in a box that meets
        // the plot area's has the plot area behind it.
        private bool? UseTextColours(ChartText text, ChartBox box)
        {
            if (!canvas.Colour)
            {
                return null;
            }

            var (left, top, right, bottom) = AreaRectangle(box);
            var plot = AreaRectangle(chart.PlotArea.Box);
            bool meets = Math.Max(left, plot.Left) < Math.Min(right, plot.Right) && Math.Max(top, plot.Top) < Math.Min(bottom, plot.Bottom);
            var colours = ChartTextColours.OnColourScreen(text, chart, meets);
            canvas.SetColours(colours.Text, colours.Background);
            return colours.Erases;
        }

        // Excel 1.5 draws text of a transparent background without erasing behind it (33.1d in 1.5); 1.00 to 1.04
        // never read the background (spec §16.4, `Draw Labels Plot Pattern Transparent`).
        private bool IsTransparent(ChartText text) => version >= ExcelVersion.Excel150 && text.Font.Background == ChartTextBackground.Transparent;

        // 56.04: a slice's radii and edge. Each radius runs from the centre to the edge, both nudged by the pen
        // according to the radius's quadrant (56.05).
        private void DrawSlice(int left, int top, int right, int bottom, int start, int arc)
        {
            int width = right - left, height = bottom - top;
            int sumH = left + right, sumV = top + bottom;
            Radius(start);
            canvas.Arc(left, top, right, bottom, start, arc, hollow: true, Canvas.Solid);
            Radius(start + arc);

            void Radius(int angle)
            {
                int ch = sumH / 2, cv = sumV / 2;
                int eh = (int)((sumH + (long)width * Sine(angle) / 0x7FFF) / 2);
                int ev = (int)((sumV - (long)height * Sine(angle + 90) / 0x7FFF) / 2);
                switch (angle)
                {
                    case 0: cv--; break;
                    case 90: eh--; break;
                    case 180: ev--; break;
                    case 270: ch--; break;
                    case > 0 and < 90: cv--; eh--; break;
                    case > 90 and < 180: eh--; break;
                    case > 180 and < 270: ch--; ev--; break;
                    case > 270 and < 360: cv--; ch--; ev++; break;
                }

                canvas.Line(ch, cv, eh, ev);
            }
        }

        // The legend (57.00): its entries stacked a spacing apart down from its top (on the right or in the corner),
        // or across in columns as wide as the widest entry, in the order of the series or categories, last first in a
        // stacked chart of more than one series. Each entry is a text object (33.0b) clipped to its box, which starts a
        // spacing in. Its key (33.16) stands a pixel in, as wide as the key's width and as high as the font's ascent:
        // a box of the series' pattern, or a line through the series' marker, or the marker alone; its text starts
        // the key's width less a pixel and an M further in, its first baseline a pixel and an ascent below the box's top.
        private void DrawLegend()
        {
            if (!chart.HasLegend || chart != document.MainChart)
            {
                return;
            }

            var box = chart.LegendArea.Box;
            DrawArea(chart.LegendArea, box);
            bool stacked = chart.LegendPosition is LegendPosition.Vertical or LegendPosition.Corner;
            var layout = _engine.GetLegendLayout(chart.ChartArea.Box, stacked);
            var style = _engine.LegendFont;
            var (font, bold, _) = style;
            int lineHeight = font.Ascent + font.Descent + font.Leading;
            int keyWidth = _engine.LegendKeyWidth(font.Ascent);
            int textOffset = keyWidth - 1 + font.MeasureText("M", bold);
            bool reversed = chart.IsStacked && !layout.Categories && document.GetSeries(chart).Count > 1;
            int left = box.Left + layout.Spacing, x = left, top = box.Top + box.Height - layout.Spacing, column = 0;
            Span<char> number = stackalloc char[64];
            Span<Range> lines = stackalloc Range[16];
            for (int i = 0; i < layout.Entries; i++)
            {
                int entry = reversed ? layout.Entries - i - 1 : i;
                var text = _engine.LegendText(entry, number);
                var (count, _) = ChartLayoutEngine.Wrap(text, layout.TextRoom, style, lines);
                var (boxHeight, boxWidth) = _engine.LegendEntrySize(entry, layout.Key, layout.TextRoom, number);
                var clip = AreaRectangle(new ChartBox((short)(top - boxHeight), (short)x, (short)boxHeight, (short)boxWidth));
                canvas.Clip(clip);
                var (boxLeft, boxTop) = TextPoint(x, top);
                int baseline = boxTop + 1 + font.Ascent;
                DrawLegendKey(entry, layout.Categories, boxLeft + 1, baseline, keyWidth, font.Ascent);
                for (int line = 0; line < Math.Min(count, lines.Length); line++)
                {
                    TextLine(style, boxLeft + 1 + textOffset, baseline + line * lineHeight, text[lines[line]].TrimEnd(' '), clipRight: clip.Right);
                }

                canvas.Clip(null);
                if (stacked)
                {
                    top -= layout.Spacing + boxHeight;
                }
                else if (++column == layout.Columns)
                {
                    column = 0;
                    x = left;
                    top -= layout.Spacing + layout.Tallest;
                }
                else
                {
                    x += layout.Widest + layout.Spacing;
                }
            }
        }

        // A legend entry's key, from its left pixel and the entry's first baseline.
        private void DrawLegendKey(int entry, bool categories, int left, int baseline, int width, int ascent)
        {
            // An entry is a series of the main chart, then of the overlay; a single series' entries are its points.
            var owner = chart;
            int series = categories ? 0 : entry;
            int mainCount = document.GetSeries(chart).Count;
            if (!categories && entry >= mainCount && document.OverlayChart is { } overlay)
            {
                owner = overlay;
                series = entry - mainCount;
            }

            var format = SeriesFormat(categories ? entry : series);
            switch (owner.Type)
            {
                case ChartType.Line or ChartType.Scatter:
                {
                    // Halfway down the key's box, rounded down (33.16).
                    int y = baseline - ascent + ascent / 2;
                    if (owner.Type == ChartType.Line && (format.AutomaticLine || format.Line.Pattern != ChartPattern.None))
                    {
                        canvas.SetColours(SeriesLine(owner, series, format).Colour, ExcelColor.White);
                        canvas.Line(left, y, left + width, y);
                    }

                    var marker = format.AutomaticMarker ? AutomaticMarker(owner, series) : format.Marker;
                    var (fore, back) = MarkerColours(owner, series, format);
                    canvas.SetColours(fore, back);
                    DrawMarker(left + width / 2, y, marker);
                    canvas.ResetColours();
                    break;
                }

                default:
                {
                    // A key by category counts the points, of a chart that varies by category.
                    int counted = owner.Type == ChartType.Pie || categories ? (owner.VaryByCategory ? entry : 0) : series;
                    var pattern = owner.Type == ChartType.Pie || categories
                        ? (!format.AutomaticArea ? format.AreaPattern : !owner.VaryByCategory && owner.Type == ChartType.Pie ? ChartPattern.None
                            : canvas.Colour ? AutomaticPattern(counted) : (ChartPattern)(counted % PatternCount + 1))
                        : !format.AutomaticArea ? format.AreaPattern
                        : canvas.Colour ? AutomaticPattern(AutomaticIndex(owner, series))
                        : (ChartPattern)((PatternStart(owner) + AutomaticIndex(owner, series)) % PatternCount + 1);
                    if (pattern != ChartPattern.None)
                    {
                        var (fore, back) = AreaColours(owner, counted, format);
                        canvas.SetColours(fore, back);
                        canvas.Pattern(left, baseline - ascent, left + width, baseline, PatternBits(pattern));
                    }

                    canvas.SetColours(LineColour(format), ExcelColor.White);
                    canvas.Frame(left, baseline - ascent, left + width, baseline);
                    canvas.ResetColours();
                    break;
                }
            }
        }

        // Line charts: each series' points joined by lines, a marker on each.
        private void DrawSeries()
        {
            bool scatter = chart.Type == ChartType.Scatter;
            if (chart.Type != ChartType.Line && !scatter)
            {
                return;
            }

            // 53.00: each series' lines, with a drop line from each point as it goes; then the hi-lo lines (53.01);
            // then every series' markers (53.03).
            ClipToLines();
            int categories = Math.Max(1, _engine.CategoryCount());
            var all = document.GetSeries(chart);
            bool single = all.Count == 1;
            for (int s = 0; s < all.Count; s++)
            {
                var series = all[s];
                var values = series.Values;
                int count = scatter ? values.Count : Math.Min(values.Count, categories);
                (int X, int Y)? previous = null;
                for (int i = 0; i < count; i++)
                {
                    int x = scatter ? XAt(i < series.CategoryValues.Count ? series.CategoryValues[i].ToDouble() : i + 1) : CategoryAt(i, categories);
                    var twips = (X: x, Y: LineValueAt(all, s, i, scatter));
                    // The segment to a point takes that point's format (its own, with one series); a scatter chart
                    // draws lines only where the line is not automatic.
                    var format = SeriesFormat(single ? i : s);
                    var (linePattern, lineColour) = SeriesLine(chart, s, format);
                    bool drawn = linePattern != ChartPattern.None && (!scatter || !format.AutomaticLine);
                    if (previous is { } p)
                    {
                        // Each segment starts half a pen from its point and runs for its length in pixels (32.07). A
                        // series without a line is drawn with no pen (38.00), so nothing shows.
                        if (drawn)
                        {
                            SetPen(format.Line.Weight);
                        }
                        else
                        {
                            SetNoPen();
                        }

                        var start = LinePoint(p.X, p.Y);
                        int dx = canvas.Across(twips.X - p.X), dy = -canvas.Down(twips.Y - p.Y);
                        if (drawn)
                        {
                            canvas.SetColours(lineColour, ExcelColor.White);
                            canvas.Line(start.X, start.Y, start.X + dx, start.Y + dy, PatternBits(linePattern));
                            canvas.ResetColours();
                        }
                        else
                        {
                            canvas.Line(start.X, start.Y, start.X + dx, start.Y + dy, pen: null);
                        }

                        ResetPen();
                    }

                    if (!scatter)
                    {
                        DrawDropLine(twips.X, twips.Y);
                    }

                    previous = twips;
                }
            }

            // Hi-lo lines and markers are clipped as drop lines are (53.00, 54.00).
            ClipToWidenedPlotArea();
            if (!scatter)
            {
                DrawHiLoLines(all, categories);
            }

            for (int s = 0; s < all.Count; s++)
            {
                var series = all[s];
                var values = series.Values;
                var format = SeriesFormat(s);
                int count = scatter ? values.Count : Math.Min(values.Count, categories);
                for (int i = 0; i < count; i++)
                {
                    // A scatter chart's points stand at their X values; a line chart's at their categories.
                    var pointFormat = single ? SeriesFormat(i) : format;
                    var marker = pointFormat.AutomaticMarker ? AutomaticMarker(chart, s) : pointFormat.Marker;
                    int x = scatter ? XAt(i < series.CategoryValues.Count ? series.CategoryValues[i].ToDouble() : i + 1) : CategoryAt(i, categories);
                    var (px, py) = TextPoint(x, LineValueAt(all, s, i, scatter));
                    var (fore, back) = MarkerColours(chart, s, pointFormat);
                    canvas.SetColours(fore, back);
                    DrawMarker(px, py, marker);
                    canvas.ResetColours();
                }

                // Point labels (53.04) start 5 pixels right of their point, centred on it up and down.
                if (PointLabels)
                {
                    canvas.Clip(null);
                    for (int i = 0; i < count; i++)
                    {
                        int x = scatter ? XAt(i < series.CategoryValues.Count ? series.CategoryValues[i].ToDouble() : i + 1) : CategoryAt(i, categories);
                        DrawLabel(chart.PointLabelTemplate, ValueLabel(values[i].ToDouble(), chart.PointLabelTemplate, series, i), x + 5 * ScreenPixel, LineValueAt(all, s, i, scatter), 1, 1);
                    }

                    ClipToWidenedPlotArea();
                }
            }

            canvas.Clip(null);
        }

        // Where a line or scatter point stands up the value axis: at its value, or in a stacked line chart at the running
        // total of the values' sizes so far (a percentage in a 100% chart), as a stacked column stands.
        private int LineValueAt(IReadOnlyList<ChartSeries> all, int series, int point, bool scatter)
            => chart.IsStacked && !scatter ? ValueAt(StackedTotal(all, series, point)) : ValueAt(all[series].Values[point].ToDouble());

        // Hi-lo lines and markers are clipped to the plot area widened by 4 pixels each side, within the
        // chart area (31.03).
        private void ClipToWidenedPlotArea()
        {
            var (left, top, right, bottom) = PlotRectangle();
            var (areaLeft, areaTop, areaRight, areaBottom) = AreaRectangle(chart.ChartArea.Box);
            canvas.Clip((Math.Max(left - 4, areaLeft), Math.Max(top - 4, areaTop), Math.Min(right + 4, areaRight), Math.Min(bottom + 4, areaBottom)));
        }

        // The plot area as a pixel rectangle (38.04): its lower left corner mapped, and its size and 19 twips more
        // mapped as lengths up and across.
        private (int Left, int Top, int Right, int Bottom) PlotRectangle() => AreaRectangle(chart.PlotArea.Box);

        // A drop line (3c.04) runs from half a pen off a point down (or up) to the category axis, its length truncated
        // to pixels; none is drawn where the value axis stands (3c.05).
        private void DrawDropLine(int x, int y)
        {
            var line = chart.DropLines;
            if (line.Pattern == ChartPattern.None || (chart.ValueAxis.Line.Pattern != ChartPattern.None && chart.ValueAxis.LineAt == x))
            {
                return;
            }

            int axis = chart.CategoryAxis.LineAt;
            if (axis == y)
            {
                return;
            }

            // Drop lines are clipped to the plot area widened by 4 pixels left and right only (3c.06).
            var (left, top, right, bottom) = PlotRectangle();
            var (areaLeft, _, areaRight, _) = AreaRectangle(chart.ChartArea.Box);
            canvas.Clip((Math.Max(left - 4, areaLeft), top, Math.Min(right + 4, areaRight), bottom));
            SetPen(line);
            var (px, py) = LinePoint(x, y);
            canvas.Line(px, py, px, py + canvas.Down(y - axis), PatternBits(line.Pattern));
            ResetPen();
            ClipToLines();
        }

        // Hi-lo lines (53.01): at each category, from half a pen off the lowest point up to the highest.
        private void DrawHiLoLines(IReadOnlyList<ChartSeries> all, int categories)
        {
            var line = chart.HiLoLines;
            if (line.Pattern == ChartPattern.None)
            {
                return;
            }

            SetPen(line);
            for (int i = 0; i < categories; i++)
            {
                int low = int.MaxValue, high = int.MinValue;
                for (int s = 0; s < all.Count; s++)
                {
                    var series = all[s];
                    if (i < series.Values.Count)
                    {
                        int y = LineValueAt(all, s, i, scatter: false);
                        low = Math.Min(low, y);
                        high = Math.Max(high, y);
                    }
                }

                if (low <= high)
                {
                    var (px, py) = LinePoint(CategoryAt(i, categories), low);
                    canvas.Line(px, py, px, py - canvas.Down(high - low), PatternBits(line.Pattern));
                }
            }

            ResetPen();
        }

        // Where an X value falls across a scatter chart's plot area.
        private int XAt(double value)
        {
            var plot = chart.PlotArea.Box;
            var scale = chart.XScale!;
            double range = scale.Maximum - scale.Minimum;
            double f = range == 0 ? 0 : (value - scale.Minimum) / range;
            return plot.Left + (int)(plot.Width * (scale.ValuesInReverseOrder ? 1 - f : f));
        }

        // Excel's marker bitmaps, eight rows of eight pixels each for the markers 1 to 9 (in its resources at 0x6428
        // and 0x64b8 of 1.00, 0x76c7 and 0x7767 of 1.5): the mask is cleared, then the image drawn (53.08's CopyBits,
        // srcBic then srcOr). The masks reach a pixel beyond the images, so lines stop short of the marker. In 1.00 the
        // star has no mask and there is no ninth marker; Excel 1.5 masks the star with a square of 7 and adds the dash.
        private static ReadOnlySpan<byte> MarkerMasks =>
        [
            0x18, 0x3C, 0x7E, 0xFF, 0xFF, 0x7E, 0x3C, 0x18,
            0x18, 0x3C, 0x7E, 0xFF, 0xFF, 0x7E, 0x3C, 0x18,
            0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF,
            0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF,
            0x18, 0x3C, 0x3C, 0x7E, 0x7E, 0xFF, 0xFF, 0x7E,
            0x18, 0x3C, 0x3C, 0x7E, 0x7E, 0xFF, 0xFF, 0x7E,
            0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF,
            0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
        ];

        private static ReadOnlySpan<byte> MarkerImages =>
        [
            0x00, 0x18, 0x3C, 0x7E, 0x7E, 0x3C, 0x18, 0x00,
            0x00, 0x18, 0x24, 0x42, 0x42, 0x24, 0x18, 0x00,
            0x00, 0x7E, 0x7E, 0x7E, 0x7E, 0x7E, 0x7E, 0x00,
            0x00, 0x7E, 0x42, 0x42, 0x42, 0x42, 0x7E, 0x00,
            0x00, 0x18, 0x18, 0x3C, 0x3C, 0x7E, 0x7E, 0x00,
            0x00, 0x18, 0x18, 0x24, 0x24, 0x42, 0x7E, 0x00,
            0x00, 0x42, 0x24, 0x18, 0x18, 0x24, 0x42, 0x00,
            0x00, 0x54, 0x38, 0x10, 0x38, 0x54, 0x00, 0x00,
            0x00, 0x00, 0x00, 0x0F, 0x0F, 0x00, 0x00, 0x00,
        ];

        // Excel 1.5's star mask and its dash's.
        private static ReadOnlySpan<byte> StarMask15 => [0xFE, 0xFE, 0xFE, 0xFE, 0xFE, 0xFE, 0xFE, 0x00];

        private static ReadOnlySpan<byte> DashMask15 => [0x00, 0x00, 0x00, 0x0F, 0x0F, 0x00, 0x00, 0x00];

        // A marker in the 8-pixel square from 4 left of and above the pen to 3 right of and below it.
        private void DrawMarker(int x, int y, ChartMarker marker)
        {
            int index = (int)marker - 1;
            bool excel15 = version >= ExcelVersion.Excel150;
            if ((uint)index >= (uint)(excel15 ? MarkerCount15 : MarkerCount))
            {
                return;
            }

            var mask = !excel15 ? MarkerMasks.Slice(index * 8, 8)
                : marker switch { ChartMarker.Asterisk => StarMask15, ChartMarker.Dash => DashMask15, _ => MarkerMasks.Slice(index * 8, 8) };
            canvas.CopyMarker(x - 4, y - 4, mask, MarkerImages.Slice(index * 8, 8));
        }

        // A chart point (twips) as a pixel, for a line of a one-pixel pen centred on it: the pen hangs half a pixel
        // left of and above the point.
        private (int X, int Y) LinePoint(int x, int y)
            => canvas.Point(_left + x - ScreenPixel * (_penWeight + 1) / 2, _bottom + y + ScreenPixel * (_penWeight + 1) / 2);

        // The weight of the line being drawn: the pen is its twips square, (weight + 1) × 20, mapped across and down
        // (38.00, 38.01), and a line starts half of it left of and above its point (38.06).
        private int _penWeight;

        private void SetPen(ChartLineWeight weight)
        {
            _penWeight = (int)weight;
            canvas.PenSize = PenSize(weight);
        }

        // A line's pen, in its colour on a colour screen (38.00).
        private void SetPen(ChartLineFormat line)
        {
            SetPen(line.Weight);
            canvas.SetColours(line.Color, ExcelColor.White);
        }

        private void ResetPen()
        {
            SetPen(ChartLineWeight.Hairline);
            canvas.ResetColours();
        }

        // 38.00 for a line with no pattern: weight −1, a pen of no size, the pen's pattern left as it was.
        private void SetNoPen()
        {
            _penWeight = -1;
            canvas.PenSize = (0, 0);
        }

        // A weight's pen, in pixels across and down (38.01).
        private (int Width, int Height) PenSize(ChartLineWeight weight)
        {
            int w = (int)weight, twips = ScreenPixel * (w + 1);
            return w <= 2 ? (canvas.Across(twips), canvas.Down(twips)) : (0, 0);
        }

        // Gridlines, before the axes (3a.00): the value axis's minor then major, then the category axis's, each across
        // the plot area from its start, half a pen off, in the gridline's pattern. Minor gridlines on a logarithmic
        // scale fall at 2 to 9 times each power of ten.
        private void DrawGridlines()
        {
            var valueAxis = chart.ValueAxis;
            var scale = chart.ValueScale;
            int count = TickCount(value: true);
            if (count > 0)
            {
                if (valueAxis.MinorGridlines.Pattern != ChartPattern.None)
                {
                    SetPen(valueAxis.MinorGridlines);
                    var pen = PatternBits(valueAxis.MinorGridlines.Pattern);
                    double range = scale.Maximum - scale.Minimum;
                    if (scale.IsLogarithmic)
                    {
                        double first = Math.Floor(scale.Minimum);
                        for (int decade = 0; decade < Decades(scale); decade++)
                        {
                            for (int k = 2; k <= 9; k++)
                            {
                                double f = (first + decade + Math.Log10(k) - scale.Minimum) / range;
                                if (f > 0 && f < 1)
                                {
                                    ValueGridline(scale.ValuesInReverseOrder ? 1 - f : f, pen);
                                }
                            }
                        }
                    }
                    else if (Units(scale, scale.MinorUnit) is > 0 and var minors)
                    {
                        for (int i = 0; i <= minors; i++)
                        {
                            ValueGridline((double)i / minors, pen);
                        }
                    }
                }

                if (valueAxis.MajorGridlines.Pattern != ChartPattern.None)
                {
                    SetPen(valueAxis.MajorGridlines);
                    var pen = PatternBits(valueAxis.MajorGridlines.Pattern);
                    for (int i = 0; i <= count; i++)
                    {
                        ValueGridline((double)i / count, pen);
                    }
                }
            }

            var categoryAxis = chart.CategoryAxis;
            int spans = TickCount(value: false);
            if (categoryAxis.MinorGridlines.Pattern != ChartPattern.None)
            {
                SetPen(categoryAxis.MinorGridlines);
                var pen = PatternBits(categoryAxis.MinorGridlines.Pattern);
                for (int i = 0; i <= 2 * spans; i++)
                {
                    if (i % 2 != 0 || categoryAxis.MajorGridlines.Pattern == ChartPattern.None)
                    {
                        CategoryGridline((double)i / (2 * spans), pen);
                    }
                }
            }

            if (categoryAxis.MajorGridlines.Pattern != ChartPattern.None)
            {
                SetPen(categoryAxis.MajorGridlines);
                var pen = PatternBits(categoryAxis.MajorGridlines.Pattern);
                for (int i = 0; i <= spans; i++)
                {
                    CategoryGridline((double)i / spans, pen);
                }
            }

            ResetPen();
        }

        // A gridline at a fraction of the way along the value axis.
        private void ValueGridline(double fraction, ulong pen)
        {
            var plot = chart.PlotArea.Box;
            int at = chart.IsBar ? plot.Left + (int)(plot.Width * fraction) : plot.Top + (int)(plot.Height * fraction);
            Gridline(at, horizontal: !chart.IsBar, chart.CategoryAxis, pen);
        }

        // A gridline at a fraction of the way along the category axis.
        private void CategoryGridline(double fraction, ulong pen)
        {
            var plot = chart.PlotArea.Box;
            int at = chart.IsBar ? plot.Top + (int)(plot.Height * fraction) : plot.Left + (int)(plot.Width * fraction);
            Gridline(at, horizontal: chart.IsBar, chart.ValueAxis, pen);
        }

        // A gridline across the plot area at `at` twips (3a.08, 3a.0f). None is drawn where the other axis's line stands
        // when that axis shows. The line is clipped to the plot area widened across it by half the pen, (pen − 1) / 2 + 1
        // pixels each side (3a.0c).
        private void Gridline(int at, bool horizontal, ChartAxis other, ulong pen)
        {
            if (other.Line.Pattern != ChartPattern.None && other.LineAt == at)
            {
                return;
            }

            var plot = chart.PlotArea.Box;
            var (left, top, right, bottom) = PlotRectangle();
            var (width, height) = canvas.PenSize;
            int grow = horizontal ? (height - 1) / 2 + 1 : (width - 1) / 2 + 1;
            canvas.Clip(horizontal ? (left, top - grow, right, bottom + grow) : (left - grow, top, right + grow, bottom));
            if (horizontal)
            {
                var (px, py) = LinePoint(plot.Left, at);
                canvas.Line(px, py, px + canvas.Across(plot.Width), py, pen);
            }
            else
            {
                var (px, py) = LinePoint(at, plot.Top);
                canvas.Line(px, py, px, py - canvas.Down(plot.Height), pen);
            }

            canvas.Clip(null);
        }

        private void DrawAxes()
        {
            var plot = chart.PlotArea.Box;
            int left = plot.Left, right = plot.Left + plot.Width, bottom = plot.Top, top = plot.Top + plot.Height;
            // The value axis is upright in a column chart and across in a bar chart; the category axis the other way.
            var upright = chart.IsBar ? chart.CategoryAxis : chart.ValueAxis;
            var across = chart.IsBar ? chart.ValueAxis : chart.CategoryAxis;

            // Each line runs from its start, half a pen off, for its length in pixels (3a.03, 32.07).
            if (upright.Line.Pattern != ChartPattern.None)
            {
                SetPen(upright.Line);
                int x = upright.LineAt;
                var (px, py) = LinePoint(x, bottom);
                var pen = PatternBits(upright.Line.Pattern);
                canvas.Line(px, py, px, py - canvas.Down(top - bottom), pen);
                if (upright.MinorTickMarks != TickMarkType.Invisible)
                {
                    foreach (int offset in MinorTickOffsets(!chart.IsBar, top - bottom))
                    {
                        TickAcross(x, bottom + offset, upright.MinorTickMarks, pen, MinorTickLength);
                    }
                }

                int count = TickCount(!chart.IsBar);
                for (int i = 0; i <= count && count > 0; i++)
                {
                    TickAcross(x, bottom + (int)((long)(top - bottom) * i / count), upright.MajorTickMarks, pen, MajorTickLength);
                }

                ResetPen();
            }

            if (across.Line.Pattern != ChartPattern.None)
            {
                SetPen(across.Line);
                int y = across.LineAt;
                var (px, py) = LinePoint(left, y);
                var pen = PatternBits(across.Line.Pattern);
                canvas.Line(px, py, px + canvas.Across(right - left), py, pen);
                if (across.MinorTickMarks != TickMarkType.Invisible)
                {
                    foreach (int offset in MinorTickOffsets(chart.IsBar, right - left))
                    {
                        TickUp(left + offset, y, across.MinorTickMarks, pen, MinorTickLength);
                    }
                }

                int count = TickCount(chart.IsBar);
                for (int i = 0; i <= count && count > 0; i++)
                {
                    TickUp(left + (int)((long)(right - left) * i / count), y, across.MajorTickMarks, pen, MajorTickLength);
                }

                ResetPen();
            }
        }

        // The number of spaces between major ticks: the value axis's major units, or the category axis's categories
        // (or the gaps between them when the value axis crosses at a category).
        private int TickCount(bool value)
        {
            if (value)
            {
                return Ticks(chart.ValueScale);
            }

            if (chart.XScale is { } x)
            {
                return Ticks(x);
            }

            int categories = Math.Max(1, _engine.CategoryCount());
            return chart.ValueAxisCrossesBetweenCategories ? categories : Math.Max(1, categories - 1);
        }

        // The major units from a scale's minimum to its maximum.
        private static int Ticks(ChartScale scale) => Units(scale, scale.MajorUnit);

        // The units from a scale's minimum to its maximum, 0 for a unit more than twice the range. Excel limits the unit to
        // a 500th of the range each time it draws, so a scale not laid out since its unit was set is limited here.
        private static int Units(ChartScale scale, double unit)
            => unit > 0 && scale.Maximum > scale.Minimum
                ? (int)Math.Round((scale.Maximum - scale.Minimum) / ChartAutomaticScale.LimitUnit(scale, unit))
                : 0;

        // The powers of ten a logarithmic scale covers, whose ends are exponents. One that covers more than a scale can
        // have units, which only a damaged file holds, has no minor ticks or gridlines.
        private static int Decades(ChartScale scale)
        {
            double decades = Math.Ceiling(scale.Maximum - Math.Floor(scale.Minimum));
            return decades is > 0 and <= ChartAutomaticScale.MaxUnits ? (int)decades : 0;
        }

        // The length ticks are drawn (3a.00): a 70th of the plot area's smaller side, and at least a pixel and a half.
        // The saved tick length, a 70th of the chart area's, only lays the chart out.
        private int MajorTickLength
        {
            get
            {
                var plot = chart.PlotArea.Box;
                return Math.Max(Math.Min(plot.Width, plot.Height) / 70, canvas.TwipsAcross(1) * 3 / 2);
            }
        }

        // Minor ticks are a 100th of the plot area's smaller side, and at least a pixel and a half (3a.00).
        private int MinorTickLength
        {
            get
            {
                var plot = chart.PlotArea.Box;
                return Math.Max(Math.Min(plot.Width, plot.Height) / 100, canvas.TwipsAcross(1) * 3 / 2);
            }
        }

        // Where minor ticks fall along an axis `length` twips long, the major places included: every minor unit of the
        // value axis (2 to 9 times each power of ten on a logarithmic scale), and every half category (3a.06).
        private List<int> MinorTickOffsets(bool value, int length)
        {
            var offsets = new List<int>();
            if (!value)
            {
                int spans = 2 * TickCount(value: false);
                for (int i = 0; i <= spans && spans > 0; i++)
                {
                    offsets.Add((int)((long)length * i / spans));
                }

                return offsets;
            }

            var scale = chart.ValueScale;
            double range = scale.Maximum - scale.Minimum;
            if (range <= 0)
            {
                return offsets;
            }

            if (scale.IsLogarithmic)
            {
                double first = Math.Floor(scale.Minimum);
                for (int decade = 0; decade < Decades(scale); decade++)
                {
                    for (int k = 1; k <= 9; k++)
                    {
                        double f = (first + decade + Math.Log10(k) - scale.Minimum) / range;
                        if (f >= 0 && f <= 1)
                        {
                            offsets.Add((int)(length * (scale.ValuesInReverseOrder ? 1 - f : f)));
                        }
                    }
                }
            }
            else if (Units(scale, scale.MinorUnit) is > 0 and var minors)
            {
                for (int i = 0; i <= minors; i++)
                {
                    offsets.Add((int)((long)length * i / minors));
                }
            }

            return offsets;
        }

        // A tick on an upright axis (3a.04, 3a.05): from its start, half a pen off, for its length in pixels; a tick
        // outside or across starts its length left of the axis.
        private void TickAcross(int x, int y, TickMarkType marks, ulong pen, int length)
        {
            if (marks == TickMarkType.Invisible)
            {
                return;
            }

            int start = marks is TickMarkType.Outside or TickMarkType.Cross ? x - length : x;
            var (px, py) = LinePoint(start, y);
            canvas.Line(px, py, px + canvas.Across(marks == TickMarkType.Cross ? 2 * length : length), py, pen);
        }

        // A tick on an axis across: one outside or across starts its length below the axis and runs up.
        private void TickUp(int x, int y, TickMarkType marks, ulong pen, int length)
        {
            if (marks == TickMarkType.Invisible)
            {
                return;
            }

            int start = marks is TickMarkType.Outside or TickMarkType.Cross ? y - length : y;
            var (px, py) = LinePoint(x, start);
            canvas.Line(px, py, px, py - canvas.Down(marks == TickMarkType.Cross ? 2 * length : length), pen);
        }
    }
}
