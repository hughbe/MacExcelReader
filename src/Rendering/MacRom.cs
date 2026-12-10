namespace MacExcelReader.Rendering;

/// <summary>
/// The Macintosh ROM whose Font Manager and QuickDraw draw a font size the System has no bitmap for
/// (docs/Display.md). Excel 1.00 ran on both.
/// </summary>
public enum MacRom
{
    /// <summary>The 128K ROM of the Mac Plus and 512Ke: the scale is the size ratio in 256ths, rounded down, and font metrics scale to the nearest pixel.</summary>
    Rom128K,

    /// <summary>The 64K ROM of the original Mac and the 512K: the scale is rounded to the nearest sixteenth, and font metrics scale rounded down.</summary>
    Rom64K,
}
