using static MacExcelReader.Export.Biff8Bytes;

namespace MacExcelReader.Export;

// The drawings of an Excel 97–2003 workbook: OfficeArt records ([MS-ODRAW] 2.2) in MsoDrawingGroup and MsoDrawing
// records ([MS-XLS] 2.4.170, 2.4.171). The globals hold the drawing group, which counts every sheet's drawing and
// shapes; each drawing numbers its shapes in a block of its own.
internal sealed class Biff8DrawingGroup
{
    private const ushort MsoDrawingGroup = 0x00EB;

    // Each drawing's shape ids start at its id times 1,024 ([MS-ODRAW] 2.2.46): the group shape's, then its shapes'.
    public const int ShapeIdsPerDrawing = 1024;

    // The shapes of each drawing, its group shape left out.
    private readonly List<int> _shapes = [];

    // Adds a drawing of this many shapes, and gives its id, from 1.
    public int Add(int shapes)
    {
        _shapes.Add(shapes);
        return _shapes.Count;
    }

    // MsoDrawingGroup: OfficeArtDggContainer holding OfficeArtFDGG, with the next free shape id, the number of
    // clusters plus one, the shapes and the drawings saved, then each drawing's cluster: its id and the shape ids it
    // used. Nothing when no sheet has a drawing.
    public void Write(Biff8RecordBuffer r)
    {
        if (_shapes.Count == 0)
        {
            return;
        }

        int saved = 0;
        foreach (int shapes in _shapes)
        {
            saved += shapes + 1;
        }

        int last = _shapes.Count * ShapeIdsPerDrawing + _shapes[^1];
        var block = new List<byte>();
        OfficeArt.Header(block, 0, 0, OfficeArt.Fdgg, 16 + 8 * _shapes.Count);
        block.AddRange(Le32(last + 1));
        block.AddRange(Le32(_shapes.Count + 1));
        block.AddRange(Le32(saved));
        block.AddRange(Le32(_shapes.Count));
        for (int i = 0; i < _shapes.Count; i++)
        {
            block.AddRange(Le32(i + 1));
            block.AddRange(Le32(_shapes[i] + 1));
        }

        var container = new List<byte>();
        OfficeArt.Header(container, OfficeArt.ContainerVersion, 0, OfficeArt.DggContainer, block.Count);
        container.AddRange(block);
        r.Record(MsoDrawingGroup, [.. container]);
    }
}

// OfficeArt record headers, record types and shape properties ([MS-ODRAW] 2.1, 2.2, 2.3).
internal static class OfficeArt
{
    public const int ContainerVersion = 0xF;

    // Record types.
    public const ushort DggContainer = 0xF000, DgContainer = 0xF002, SpgrContainer = 0xF003, SpContainer = 0xF004,
        Fdgg = 0xF006, Fdg = 0xF008, Fspgr = 0xF009, Fsp = 0xF00A, Fopt = 0xF00B, ClientTextbox = 0xF00D,
        ClientAnchor = 0xF010, ClientData = 0xF011;

    // OfficeArtFSP's version, and its flags: a group, the drawing's top group, flipped across or down, with an anchor,
    // and with a shape type.
    public const int FspVersion = 2, FoptVersion = 3, FspgrVersion = 1;
    public const uint Group = 0x001, Patriarch = 0x004, FlipH = 0x040, FlipV = 0x080, HaveAnchor = 0x200, HaveShapeType = 0x800;

    // Shape types ([MS-ODRAW] 2.4.24).
    public const int LineShape = 20, TextBoxShape = 202;

    // Property ids ([MS-ODRAW] 2.3): text insets, wrapping and anchoring; fill colour and its switches; line colour,
    // width, dashing, arrow head and its switches.
    public const ushort TextLeft = 0x0081, TextTop = 0x0082, TextRight = 0x0083, TextBottom = 0x0084, WrapText = 0x0085,
        AnchorText = 0x0087, FillColour = 0x0181, FillSwitches = 0x01BF, LineColour = 0x01C0, LineWidth = 0x01CB,
        LineDashing = 0x01CE, LineEndArrowhead = 0x01D1, LineEndArrowWidth = 0x01D4, LineEndArrowLength = 0x01D5,
        LineSwitches = 0x01FF;

    // WrapText's "none"; anchorText's top, middle and bottom; the fill and line switches, each a "use" bit (bit 20 or
    // 19) with the switch itself; lineEndArrowhead's triangle and open arrow.
    public const uint NoWrap = 2, AnchorTop = 0, AnchorMiddle = 1, AnchorBottom = 2, Filled = 0x00100010, NotFilled = 0x00100000,
        LineOn = 0x00080008, LineOff = 0x00080000, TriangleHead = 1, OpenHead = 5;

    // lineDashing's system dash and dot, dot and dash, the dashes of xlsx's sysDash, sysDot, dot and dash
    // ([MS-ODRAW] 2.4.15).
    public const uint SystemDash = 1, SystemDot = 2, Dot = 5, Dash = 6;

    // An OfficeArtRecordHeader: version and instance in one word, the type, then the length of what follows.
    public static void Header(List<byte> output, int version, int instance, ushort type, int length)
    {
        output.AddRange(Le16((ushort)(version | instance << 4)));
        output.AddRange(Le16(type));
        output.AddRange(Le32(length));
    }
}
