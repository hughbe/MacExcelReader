namespace MacExcelReader.Charts;

/// <summary>Microsoft Chart's font codes, which a chart's font descriptors hold on disk (spec §16.4).</summary>
internal static class ChartFontCodes
{
    /// <summary>
    /// The Macintosh font and size Excel opens a font byte and size index as: the low 6 bits below 16 are Geneva,
    /// below 32 New York, otherwise the System font; the index is 9, 12 or 18 points for Geneva and New York and
    /// 12, 18 or 24 for the System font, so the conversion does not undo the writer's for every size.
    /// </summary>
    public static (int Family, int Size) FromCodes(int font, int index)
    {
        index = Math.Clamp(index, 0, 2);
        return (font & 0x3F) switch
        {
            < 16 => (3, index switch { 0 => 9, 1 => 12, _ => 18 }),
            < 32 => (2, index switch { 0 => 9, 1 => 12, _ => 18 }),
            _ => (0, 12 + 6 * index),
        };
    }
}
