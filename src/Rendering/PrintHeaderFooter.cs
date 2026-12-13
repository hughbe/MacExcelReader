using System.Globalization;
using System.Text;

namespace MacExcelReader.Rendering;

/// <summary>
/// A printed page's header and footer as Excel 1.00 draws them (51.2b–51.2e; docs/Display.md, "Printing and Print
/// Preview"), in the font the port has: the standard font on a sheet's page, the application font at its default size
/// on a chart's.
/// </summary>
/// <param name="area">Where the header and footer go: the paper less ¾ inch each side and ½ inch above and below.</param>
/// <param name="ascent">The font's ascent.</param>
/// <param name="descent">The font's descent.</param>
/// <param name="fontSize">The font's size, which decides the pieces long text is drawn in.</param>
/// <param name="textWidth">The width of text in the font, in a face (1 bold).</param>
/// <param name="language">The language whose letters the codes are (&amp;P, &amp;N in the French 1.01).</param>
internal sealed class PrintHeaderFooter(QdRect area, int ascent, int descent, int fontSize, PrintHeaderFooter.Measure textWidth, ExcelLanguage language)
{
    public delegate int Measure(ReadOnlySpan<char> text, int face);

    // The header or footer (51.2b–51.2e): a band as tall as the font's ascent + descent + 1 at the top or
    // foot of the header area, its text in up to three sections.
    public void Draw(PictureRecorder port, string? text, bool header, int pageNumber, string title, DateTime time)
    {
        port.TextMetrics(ascent, descent);
        if (text is null)
        {
            return;
        }

        int bandHeight = ascent + descent + 1;
        var band = header
            ? area with { Bottom = area.Top + bandHeight }
            : area with { Top = area.Bottom - bandHeight };

        // The codes: &L, &C and &R end the section so far and start one aligned left, centred or right, plain again;
        // &B and &I make the whole section bold or italic; &P is the page number, &F the window's title, &D and &T
        // the date and time; && is an &. Other letters after & are dropped. Sections start centred.
        port.TextFace(0);
        var section = new StringBuilder();
        char alignment = 'C';
        int face = 0;
        for (int i = 0; i < text.Length; i++)
        {
            if (section.Length >= 255)
            {
                break;
            }

            char c = text[i];
            if (c != '&' || i == text.Length - 1)
            {
                section.Append(c);
                continue;
            }

            // The letters are the language's: the French 1.01 writes &G, &C and &D for left, centre and right.
            char code = text[++i] == '&' ? '&' : language.HeaderCode(text[i]);
            switch (code)
            {
                case '&':
                    section.Append('&');
                    break;
                case 'B':
                    face |= 1;
                    break;
                case 'I':
                    face |= 2;
                    break;
                case 'L' or 'C' or 'R':
                    Section(port, band, section.ToString(), alignment, face);
                    section.Clear();
                    alignment = code;
                    face = 0;
                    break;
                case 'P':
                    if (section.Length < 250)
                    {
                        section.Append(pageNumber.ToString(CultureInfo.InvariantCulture));
                    }

                    break;
                case 'F':
                    Append(section, title);
                    break;
                case 'D':
                    Append(section, time.ToString("M/d/yy", CultureInfo.InvariantCulture));
                    break;
                case 'T':
                    Append(section, time.ToString("h:mm tt", CultureInfo.InvariantCulture));
                    break;
            }
        }

        Section(port, band, section.ToString(), alignment, face);
    }

    private static void Append(StringBuilder section, string text) => section.Append(text.AsSpan(0, Math.Min(text.Length, 255 - section.Length)));

    // One section: clipped to the band, 2 pixels in from its left or right edge or centred, on a baseline one ascent
    // below its top (51.2d, 51.2e).
    private void Section(PictureRecorder port, QdRect band, string text, char alignment, int face)
    {
        port.ClipRect(band);
        port.TextFace(face);
        int width = textWidth(text, face);
        int x = alignment switch
        {
            'L' => 2,
            'R' => band.Width - width - 2,
            _ => (band.Width - width) / 2,
        };

        port.MoveTo(band.Left + x, band.Top + ascent);
        DrawString(port, text, face);
    }

    // DrawText through the patch the System on Excel 1.00's Data disk puts in front of StdText: text of more than 16
    // characters goes in pieces of 48 (16 from size 14 up), each from where the last ended, and a piece wholly left or
    // right of the clip is left out.
    public void DrawString(PictureRecorder port, string text, int face)
    {
        if (text.Length <= 16)
        {
            port.DrawText(text, textWidth(text, face));
            return;
        }

        int piece = fontSize >= 14 ? 16 : 48;
        int h = port.PenH, v = port.PenV;
        var clip = port.Clip;
        for (int start = 0; start < text.Length; start += piece)
        {
            var part = text.AsSpan(start, Math.Min(piece, text.Length - start));
            int end = h + textWidth(part, face);
            if (Math.Min(end, clip.Right) >= Math.Max(h, clip.Left))
            {
                port.MoveTo(h, v);
                port.DrawText(part, end - h);
            }

            h = end;
        }

        port.MoveTo(h, v);
    }
}
