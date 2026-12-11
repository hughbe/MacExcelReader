using MacExcelReader.Internal;

namespace MacExcelReader.Rendering;

/// <summary>
/// The bitmap fonts of a Macintosh System file, which Excel draws with. The library carries no fonts of its own:
/// load them from the resource fork of the System file Excel ran under, such as the one on Excel 1.00's Data disk,
/// which has Chicago 12, New York 10, 12, 20 and 24, Geneva 9, 10, 12, 14, 18, 20 and 24, and Monaco 9.
/// </summary>
public sealed class MacFontSet
{
    private readonly Dictionary<(int Family, int Size), MacBitmapFont> _fonts = [];

    // Sizes made by scaling, kept so that each is made once.
    private readonly Dictionary<(int Family, int Size), MacBitmapFont?> _scaled = [];

    // The metrics Excel measures cells with, made once for each family and size asked for.
    private readonly Dictionary<(int Family, int Size), MacFont?> _metrics = [];
    private readonly Lock _lock = new();

    private MacFontSet(MacRom rom) => Rom = rom;

    /// <summary>
    /// Gets the ROM whose Font Manager and QuickDraw scale a size the System has no bitmap for: the Mac Plus's 128K ROM,
    /// the 64K ROM of the 512K Mac, which Excel 1.00 also ran on, or the Mac II's, which draws Excel 1.5's colour screen
    /// (docs/Display.md).
    /// </summary>
    public MacRom Rom { get; }

    /// <summary>Gets the fonts read from the resource fork.</summary>
    public IEnumerable<MacBitmapFont> Fonts => _fonts.Values;

    /// <summary>
    /// Reads every <c>FONT</c> resource of a resource fork: resource ID ÷ 128 is the family and ID mod 128 the size,
    /// size 0 being the family's name.
    /// </summary>
    /// <param name="resourceFork">The System file's resource fork.</param>
    /// <param name="rom">The ROM the fonts are drawn under (<see cref="Rom"/>).</param>
    /// <exception cref="ExcelFormatException">The resource fork, or a font in it, is not valid.</exception>
    public static MacFontSet FromResourceFork(ReadOnlySpan<byte> resourceFork, MacRom rom = MacRom.Rom128K)
    {
        var set = new MacFontSet(rom);
        ResourceFork.ForEach(resourceFork, ResourceFork.Type("FONT"u8), (id, data) =>
        {
            int family = id / 128, size = id % 128;
            if (id >= 0 && size > 0)
            {
                set._fonts[(family, size)] = MacBitmapFont.Read(family, size, data, rom);
            }
        });

        if (set._fonts.Count == 0)
        {
            throw new ExcelFormatException("The resource fork has no FONT resources.");
        }

        return set;
    }

    /// <summary>
    /// Reads the fonts of a System file's resource fork saved as a file of its own (on macOS a file's resource fork
    /// can be read as <c>FILE/..namedfork/rsrc</c>).
    /// </summary>
    public static MacFontSet Load(string resourceForkPath, MacRom rom = MacRom.Rom128K) => FromResourceFork(File.ReadAllBytes(resourceForkPath), rom);

    /// <summary>
    /// Gets a font as QuickDraw draws it: the bitmap of that size, or for a size with no bitmap one scaled from the
    /// bitmap the Font Manager picks for it (docs/Display.md). For a family the System lacks, the Font Manager
    /// substitutes the application font, Geneva, and failing that the System font, Chicago, at the same size: System
    /// 3.2 has no New York, so Excel 1.03 and 1.5 draw New York labels in Geneva there. Returns null only when the
    /// System has none of the three.
    /// </summary>
    public MacBitmapFont? GetFont(int family, int size)
    {
        if (size <= 0)
        {
            return null;
        }

        if (!HasFamily(family))
        {
            return family != ApplicationFont && HasFamily(ApplicationFont) ? GetFont(ApplicationFont, size)
                : family != SystemFont && HasFamily(SystemFont) ? GetFont(SystemFont, size) : null;
        }

        if (_fonts.TryGetValue((family, size), out var font))
        {
            return font;
        }

        lock (_lock)
        {
            if (!_scaled.TryGetValue((family, size), out var scaled))
            {
                scaled = FindBitmap(family, size)?.Scale(size, Rom);
                _scaled[(family, size)] = scaled;
            }

            return scaled;
        }
    }

    /// <summary>
    /// The metrics Excel measures text with in a family and size (docs/Display.md): the bitmap's whole-pixel widths, or
    /// for a size with no bitmap those of the bitmap the Font Manager picks, scaled; for a family the System lacks,
    /// Geneva's or Chicago's, as <see cref="GetFont"/> substitutes them.
    /// </summary>
    internal MacFont? GetMetrics(int family, int size)
    {
        if (size <= 0)
        {
            return null;
        }

        if (!HasFamily(family))
        {
            var substitute = family != ApplicationFont && HasFamily(ApplicationFont) ? GetMetrics(ApplicationFont, size)
                : family != SystemFont && HasFamily(SystemFont) ? GetMetrics(SystemFont, size) : null;
            return substitute?.SubstituteFor(family);
        }

        lock (_lock)
        {
            if (!_metrics.TryGetValue((family, size), out var metrics))
            {
                if (FindBitmap(family, size) is { } bitmap)
                {
                    var real = bitmap.Size == size ? null : GetRealMetrics(bitmap);
                    metrics = real is null ? MacFont.FromBitmap(bitmap) : real.ScaledTo(size, Rom);
                }

                _metrics[(family, size)] = metrics;
            }

            return metrics;
        }
    }

    // The metrics of a size the System has a bitmap for, made once; called under the lock.
    private MacFont GetRealMetrics(MacBitmapFont bitmap)
    {
        if (!_metrics.TryGetValue((bitmap.Family, bitmap.Size), out var metrics) || metrics is null)
        {
            metrics = MacFont.FromBitmap(bitmap);
            _metrics[(bitmap.Family, bitmap.Size)] = metrics;
        }

        return metrics;
    }

    // The application font (ApFontID, Geneva) and the System font (Chicago), which the Font Manager falls back on.
    private const int ApplicationFont = 3, SystemFont = 0;

    // Whether the System has any size of a family.
    private bool HasFamily(int family)
    {
        foreach (var (f, _) in _fonts.Keys)
        {
            if (f == family)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Finds the bitmap the Font Manager draws a size of a family from (<c>FMSwapFont</c>, alike in the 64K and Mac Plus
    /// ROMs): the size itself, then twice it (below 64), then half of it (when even), then the sizes above it up to 127, then those
    /// below it. Returns null for a family the System lacks.
    /// </summary>
    internal MacBitmapFont? FindBitmap(int family, int size)
    {
        if (_fonts.TryGetValue((family, size), out var font)
            || (size < 64 && _fonts.TryGetValue((family, 2 * size), out font))
            || (size % 2 == 0 && _fonts.TryGetValue((family, size / 2), out font)))
        {
            return font;
        }

        for (int s = size + 1; s < 128; s++)
        {
            if (_fonts.TryGetValue((family, s), out font))
            {
                return font;
            }
        }

        for (int s = Math.Min(size, 128) - 1; s > 0; s--)
        {
            if (_fonts.TryGetValue((family, s), out font))
            {
                return font;
            }
        }

        return null;
    }
}
