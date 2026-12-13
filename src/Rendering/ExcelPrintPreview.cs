using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader.Rendering;

/// <summary>
/// Draws Excel 1.00's Print Preview window ("Preview: Page 1"), as Excel shows it on a Mac Plus screen when Print's
/// Preview box is ticked: each page recorded as a QuickDraw picture in the printer's coordinates and drawn shrunk
/// onto a white sheet of paper, with Next and Cancel buttons beside it (docs/Display.md, "Printing and Print Preview").
/// </summary>
public static class ExcelPrintPreview
{
    // The Mac Plus screen, and the preview window, which fills it below the menu bar: its contents from y = 38 down.
    private const int ContentTop = 38;

    // QuickDraw's gray pattern, a byte per row from the top, the top bit leftmost.
    private const ulong Gray = 0xAA55AA55AA55AA55;

    /// <summary>
    /// The print record (the first 62 bytes of a <c>TPrint</c>) the ImageWriter driver on Excel 1.00's Data disk gives a
    /// document that has none: US Letter at 80 dots per inch across and 72 down, the page (0, 0, 752, 640) on paper
    /// (−36, −20, 756, 660).
    /// </summary>
    internal static ReadOnlySpan<byte> DefaultPrintRecord => Convert.FromHexString(
        "00020000004800500000000002F00280FFDCFFEC02F402940102052803FC00010000004800500000000002F002800050002002800C800018000101010000");

    /// <summary>
    /// Gets the pages a worksheet or macro sheet prints on, in the order Excel 1.00 prints them: none for a sheet with
    /// nothing in it.
    /// </summary>
    /// <param name="document">The worksheet or macro sheet.</param>
    /// <param name="window">The window whose settings the pages take (its row-heading width and whether it shows
    /// formulas).</param>
    /// <exception cref="InvalidOperationException">The document has no such window.</exception>
    public static IReadOnlyList<ExcelPrintPage> GetPages(ExcelDocument document, int window = 0)
    {
        ArgumentNullException.ThrowIfNull(document);
        return new ExcelPrintLayout(document, window).Paginate();
    }

    /// <summary>
    /// Gets a page as the QuickDraw picture (version 1, <c>PICT</c>) Excel 1.00 records for Print Preview: what it
    /// draws on the page, in the printer's dots, framed by the print record's page rectangle. Excel's own pictures,
    /// read from the Mac's memory, are the same byte for byte.
    /// </summary>
    /// <param name="document">The worksheet or macro sheet.</param>
    /// <param name="page">The page's number, from 1.</param>
    /// <param name="options">The title and time the header and footer print, and the window to print from.</param>
    /// <exception cref="ArgumentOutOfRangeException">The sheet has no such page.</exception>
    public static byte[] GetPagePicture(ExcelDocument document, int page, ExcelPrintPreviewOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(document);
        options ??= new ExcelPrintPreviewOptions();
        var layout = new ExcelPrintLayout(document, options.Window, options.Version, language: options.Language);
        var pages = layout.Paginate();
        ArgumentOutOfRangeException.ThrowIfLessThan(page, 1);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(page, pages.Count);
        string title = options.Title ?? (document.Kind == ExcelDocumentKind.MacroSheet ? "Macro1" : "Worksheet1");
        return layout.Record(pages[page - 1], title, options.Time ?? DateTime.Now);
    }

    /// <summary>
    /// Gets a page as the ImageWriter driver spools it when Excel 1.00 prints it: the picture
    /// <see cref="GetPagePicture"/> gives, but with the page's clip first and a clip only before a drawing it cuts
    /// differently from the clip the picture already has, and the text scaled by the page over itself. Excel's own
    /// spooled pages, read from the Mac's memory, are the same byte for byte.
    /// </summary>
    /// <param name="document">The worksheet or macro sheet.</param>
    /// <param name="page">The page's number, from 1.</param>
    /// <param name="options">The title and time the header and footer print, and the window to print from.</param>
    /// <exception cref="ArgumentOutOfRangeException">The sheet has no such page.</exception>
    public static byte[] GetPrintedPage(ExcelDocument document, int page, ExcelPrintPreviewOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(document);
        options ??= new ExcelPrintPreviewOptions();
        var layout = new ExcelPrintLayout(document, options.Window, options.Version, language: options.Language);
        var pages = layout.Paginate();
        ArgumentOutOfRangeException.ThrowIfLessThan(page, 1);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(page, pages.Count);
        string title = options.Title ?? (document.Kind == ExcelDocumentKind.MacroSheet ? "Macro1" : "Worksheet1");
        return layout.Record(pages[page - 1], title, options.Time ?? DateTime.Now, spooled: true);
    }

    /// <summary>
    /// Draws the Print Preview window for a page as Excel 1.00 shows it on a Mac Plus screen, or on the screen
    /// <see cref="ExcelPrintPreviewOptions.ScreenWidth"/> and <see cref="ExcelPrintPreviewOptions.ScreenHeight"/> give:
    /// the screen from the window's title bar down, 512 × 323 pixels on a Mac Plus, with the page shrunk onto its sheet
    /// of paper and the Next and Cancel buttons beside it.
    /// </summary>
    /// <param name="document">The worksheet or macro sheet.</param>
    /// <param name="fonts">The System's fonts: Chicago 12 for the title and buttons, and the fonts the page uses.</param>
    /// <param name="page">The page's number, from 1.</param>
    /// <param name="options">The title and time the header and footer print, and the window to print from.</param>
    /// <exception cref="ArgumentOutOfRangeException">The sheet has no such page.</exception>
    /// <exception cref="InvalidOperationException">The fonts have no Chicago 12.</exception>
    public static MonoBitmap Render(ExcelDocument document, MacFontSet fonts, int page = 1, ExcelPrintPreviewOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(fonts);
        var picture = GetPagePicture(document, page, options);
        var record = document.PrintSetup is { } setup ? setup.PrintRecord : DefaultPrintRecord;
        options ??= new ExcelPrintPreviewOptions();
        ArgumentOutOfRangeException.ThrowIfLessThan(options.ScreenWidth, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(options.ScreenHeight, ContentTop + 1);
        return RenderWindow(picture, record, page, fonts, options.FullSizeAt, options.Version, options.ScreenWidth, options.ScreenHeight);
    }

    // The window's frame starts one pixel left of the screen, so the window's left edge and the right one fall off it.
    internal static MonoBitmap RenderWindow(ReadOnlySpan<byte> picture, ReadOnlySpan<byte> printRecord, int page, MacFontSet fonts, (int X, int Y)? click = null,
        ExcelVersion version = ExcelVersion.Excel100, int screenWidth = ExcelPrintPreviewOptions.MacPlusScreenWidth,
        int screenHeight = ExcelPrintPreviewOptions.MacPlusScreenHeight)
    {
        var screen = new MonoBitmap(screenWidth, screenHeight);
        var geometry = PageGeometry.From(printRecord, screenWidth, screenHeight);
        bool fullSize = false;
        if (click is { } at && geometry.FullSizeAt(at.X, at.Y) is { } full)
        {
            geometry = full;
            fullSize = true;
        }

        // The frame and title bar, drawn as for any document window and moved so its contents start at (0, 38).
        var titleFont = fonts.GetFont(0, 12) ?? throw new InvalidOperationException("The fonts have no Chicago 12, the System font.");
        int contentHeight = screenHeight - ContentTop;
        var frame = new MonoBitmap(screenWidth + 3, contentHeight + 21);
        ExcelRenderer.DrawWindowFrame(frame, screenWidth, contentHeight, $"Preview: Page {page}", titleFont);

        // Local coordinates: SetOrigin puts the paper's top left corner at (0, 0) and centres the paper in the window.
        int originH = geometry.OriginH, originV = geometry.OriginV;
        int offsetX = -originH, offsetY = ContentTop - originV;
        var paper = geometry.PaperFrame;

        // The grey round the paper and its shadow: everything in the window but the two rectangles, which the paper and
        // its shadow then cover. Patterns line up with the window's local coordinates, which SetOrigin has moved with
        // the paper.
        screen.FillPattern(0, ContentTop, screenWidth, screenHeight, Gray, -offsetX, -offsetY);

        // The paper: a one-pixel frame, a two-pixel shadow right and below, and white inside.
        Fill(screen, paper.Offset(offsetX, offsetY), true);
        Fill(screen, new QdRect(paper.Top + 2, paper.Right, paper.Bottom + 2, paper.Right + 2).Offset(offsetX, offsetY), true);
        Fill(screen, new QdRect(paper.Bottom, paper.Left + 2, paper.Bottom + 2, paper.Right + 2).Offset(offsetX, offsetY), true);
        Fill(screen, paper.Inset(1, 1).Offset(offsetX, offsetY), false);

        // The buttons, 15 pixels right of the paper; full size, Excel draws none. In 1.00 and 1.03, Next, the default
        // button, with its bold outline, is 50 × 20 pixels with its top 80 above the paper's foot, and Cancel 30
        // pixels below it (51.25). Excel 1.5 has four, 75 pixels wide (its string 0x206a), stacked up from Print, whose
        // top is 50 below the middle of the paper: Cancel 30 above it, Previous 60 above that and Next, the default
        // button, 30 above Previous (58.26).
        if (!fullSize && version >= ExcelVersion.Excel150)
        {
            var print = new QdRect(0, 0, 20, 75).Offset(paper.Right + 15, (paper.Bottom - paper.Top) / 2 + 50).Offset(offsetX, offsetY);
            var cancel = print.Offset(0, -30);
            var previous = cancel.Offset(0, -60);
            var next = previous.Offset(0, -30);
            FrameRoundRect(screen, next.Inset(-4, -4), 16, 3, ulong.MaxValue);
            Button(screen, print, "Print", titleFont);
            Button(screen, cancel, "Cancel", titleFont);
            Button(screen, previous, "Previous", titleFont);
            Button(screen, next, "Next", titleFont);
        }
        else if (!fullSize)
        {
            var next = new QdRect(paper.Bottom - 80, paper.Right + 15, paper.Bottom - 60, paper.Right + 65).Offset(offsetX, offsetY);
            FrameRoundRect(screen, next.Inset(-4, -4), 16, 3, ulong.MaxValue);
            Button(screen, next, "Next", titleFont);
            Button(screen, next.Offset(0, 30), "Cancel", titleFont);
        }

        // The page, drawn from its picture into its place on the paper, clipped to it.
        var destination = geometry.PageDestination;
        QuickDrawPicture.Draw(picture, screen, offsetX, offsetY, 0, 0, destination, destination, fonts);

        ScreenCorners(screen);

        // The title bar last: what Excel draws is clipped to the window's contents, which the full-size page overruns.
        for (int y = 0; y < 19; y++)
        {
            for (int x = 0; x < screenWidth; x++)
            {
                screen[x, ContentTop - 19 + y] = frame[x + 1, y];
            }
        }

        // The screen from the window's title bar down, as a capture of the window shows it.
        var window = new MonoBitmap(screenWidth, screenHeight - (ContentTop - 19));
        window.Draw(screen, 0, -(ContentTop - 19));
        return window;
    }

    private static void Fill(MonoBitmap bitmap, QdRect r, bool black) => bitmap.FillRect(r.Left, r.Top, r.Right, r.Bottom, black);

    // The System's push button (CDEF 0): a rounded rectangle with corners 10 pixels across, white inside, its title
    // centred in the System font.
    private static void Button(MonoBitmap screen, QdRect r, string title, MacBitmapFont font)
    {
        var rows = RoundRectRows(r, 10);
        for (int i = 0; i < rows.Length; i++)
        {
            screen.FillRect(rows[i].Left, r.Top + i, rows[i].Right, r.Top + i + 1, false);
        }

        FrameRoundRect(screen, r, 10, 1, ulong.MaxValue);
        int width = font.MeasureText(title);
        int x = r.Left + (r.Width - width) / 2;
        int baseline = r.Top + (r.Height - (font.Ascent + font.Descent)) / 2 + font.Ascent;
        font.DrawText(screen, x, baseline, title, false, false, r.Left + 1, r.Top + 1, r.Right - 1, r.Bottom - 1);
    }

    // FrameRoundRect with a square pen: the rounded rectangle less the one the pen's width inside it, whose corners
    // are twice the pen's width narrower.
    private static void FrameRoundRect(MonoBitmap screen, QdRect r, int oval, int pen, ulong pattern)
    {
        var outer = RoundRectRows(r, oval);
        var inner = RoundRectRows(r.Inset(pen, pen), oval - 2 * pen);
        for (int i = 0; i < outer.Length; i++)
        {
            int y = r.Top + i;
            var (left, right) = outer[i];
            int innerRow = i - pen;
            if (innerRow >= 0 && innerRow < inner.Length)
            {
                PatternRow(screen, y, left, inner[innerRow].Left, pattern);
                PatternRow(screen, y, inner[innerRow].Right, right, pattern);
            }
            else
            {
                PatternRow(screen, y, left, right, pattern);
            }
        }
    }

    private static void PatternRow(MonoBitmap screen, int y, int left, int right, ulong pattern)
    {
        byte row = (byte)(pattern >> (8 * (7 - (y & 7))));
        for (int x = left; x < right; x++)
        {
            if ((row & (0x80 >> (x & 7))) != 0)
            {
                screen[x, y] = true;
            }
        }
    }

    // A rounded rectangle's extent on each row: QuickDraw's oval of the corners' size split down the middle, the
    // straight sides between.
    private static (int Left, int Right)[] RoundRectRows(QdRect r, int oval)
    {
        int ow = Math.Min(oval, r.Width), oh = Math.Min(oval, r.Height);
        var rows = new (int, int)[Math.Max(0, r.Height)];
        var corner = ow > 0 && oh > 0 ? OvalRows(ow, oh) : [];
        for (int i = 0; i < rows.Length; i++)
        {
            int c = i < oh / 2 ? i : i >= r.Height - (oh - oh / 2) ? oh - r.Height + i : -1;
            rows[i] = c < 0 ? (r.Left, r.Right) : (r.Left + corner[c].Left, r.Right - (ow - corner[c].Right));
        }

        return rows;
    }

    // An oval's extent on each scanline (QuickDraw's InitOval and BumpOval), as ChartRenderer draws ovals.
    private static (int Left, int Right)[] OvalRows(int width, int height)
    {
        var rows = new (int, int)[height];
        long ratio = MacFontScale.FixRatio(height, width);
        long odd = ratio * ratio, bump = 2 * odd, square = 0;
        long leftEdge = width * 32768L, rightEdge = leftEdge + 0x8000;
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

    // The screen's rounded corners at its foot, black, which the desktop's region leaves out of every window.
    private static void ScreenCorners(MonoBitmap screen)
    {
        ReadOnlySpan<int> widths = [5, 3, 2, 1, 1];
        for (int i = 0; i < widths.Length; i++)
        {
            int y = screen.Height - 1 - i;
            screen.FillRect(0, y, widths[i], y + 1, true);
            screen.FillRect(screen.Width - widths[i], y, screen.Width, y + 1, true);
        }
    }

    // Where the preview puts the paper and the page, from the print record (51.3b, 51.25 and 51.3d–51.3e in Excel
    // 1.00): the paper rectangle shrunk by the smallest whole factor from 2 to 7 that fits it in the window, centred.
    internal readonly record struct PageGeometry(int Scale, int OriginH, int OriginV, QdRect PaperFrame, QdRect PageDestination)
    {
        // The paper and page in the printer's dots, kept to show the page full size.
        private QdRect Paper { get; init; }

        private QdRect Page { get; init; }

        /// <summary>
        /// The view a click at (x, y) in the window's contents switches to when it is on the paper (51.22, 51.3c,
        /// 51.3b): the page full size, the origin moved by the click's local point times (scale − 1) so the spot clicked
        /// stays under the pointer. Null for a click off the paper.
        /// </summary>
        public PageGeometry? FullSizeAt(int x, int y)
        {
            int h = x + OriginH, v = y + OriginV;
            int paperH = h * Scale + Paper.Left, paperV = v * Scale + Paper.Top;
            if (paperH < Paper.Left || paperH >= Paper.Right || paperV < Paper.Top || paperV >= Paper.Bottom)
            {
                return null;
            }

            return this with
            {
                Scale = 1,
                OriginH = OriginH + h * (Scale - 1),
                OriginV = OriginV + v * (Scale - 1),
                PaperFrame = Paper.Offset(-Paper.Left, -Paper.Top).Inset(-1, -1),
                PageDestination = Page.Offset(-Paper.Left, -Paper.Top),
            };
        }

        public static PageGeometry From(ReadOnlySpan<byte> record, int screenWidth, int screenHeight)
        {
            static short Word(ReadOnlySpan<byte> r, int offset) => BinaryPrimitives.ReadInt16BigEndian(r[offset..]);
            int vRes = Word(record, 4), hRes = Word(record, 6);
            var page = new QdRect(Word(record, 8), Word(record, 10), Word(record, 12), Word(record, 14));
            var paper = new QdRect(Word(record, 16), Word(record, 18), Word(record, 20), Word(record, 22));

            // The paper's resolution, from its size in 1/120 inch (prStl's iPageV and iPageH, swapped unless wDev's
            // bit 1 is set); the page and paper are converted from it to the printer's.
            int pageV = Word(record, 26), pageH = Word(record, 28);
            if ((Word(record, 24) & 2) == 0)
            {
                (pageV, pageH) = (pageH, pageV);
            }

            int paperHRes = pageH == 0 ? hRes : paper.Width * 120 / pageH;
            int paperVRes = pageV == 0 ? vRes : paper.Height * 120 / pageV;
            page = Convert(page, hRes, paperHRes, vRes, paperVRes);
            paper = Convert(paper, hRes, paperHRes, vRes, paperVRes);

            int scale = 1, originH, originV;
            do
            {
                scale++;
                originH = (paper.Width / scale - screenWidth) / 2;
                originV = (paper.Height / scale - (screenHeight - 36)) / 2;
            }
            while ((originH >= 0 || originV >= 0) && scale <= 6);

            var frame = Shrink(paper.Offset(-paper.Left, -paper.Top), scale).Inset(-1, -1);
            var destination = Shrink(page.Offset(-paper.Left, -paper.Top), scale);
            return new PageGeometry(scale, originH, originV, frame, destination) { Paper = paper, Page = page };
        }

        private static QdRect Convert(QdRect r, int hRes, int paperHRes, int vRes, int paperVRes)
        {
            if (paperHRes == 0 || paperVRes == 0)
            {
                return r;
            }

            return new QdRect(r.Top * vRes / paperVRes, r.Left * hRes / paperHRes, r.Bottom * vRes / paperVRes, r.Right * hRes / paperHRes);
        }

        private static QdRect Shrink(QdRect r, int scale) => new(r.Top / scale, r.Left / scale, r.Bottom / scale, r.Right / scale);
    }
}
