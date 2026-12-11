namespace MacExcelReader.Rendering;

/// <summary>
/// The Macintosh ROM whose Font Manager and QuickDraw draw a font size the System has no bitmap for
/// (docs/Display.md). Excel 1.00 ran on the first two, Excel 1.5 on all three.
/// </summary>
public enum MacRom
{
    /// <summary>The 128K ROM of the Mac Plus and 512Ke: the scale is the size ratio in 256ths, rounded down, and font metrics scale to the nearest pixel.</summary>
    Rom128K,

    /// <summary>The 64K ROM of the original Mac and the 512K: the scale is rounded to the nearest sixteenth, and font metrics scale rounded down.</summary>
    Rom64K,

    /// <summary>
    /// The Mac II's 256K ROM, with Color QuickDraw: as the Mac Plus's, except that the scale is rounded to the nearest
    /// 256th and DrText stretches only the text's own rectangle, from the pen plus the font's kernMax to the pen plus the
    /// text's width.
    /// </summary>
    MacII,
}
