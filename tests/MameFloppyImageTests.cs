using System.Buffers.Binary;
using System.IO.Compression;

namespace MacExcelReader.Tests;

/// <summary>
/// The flux images the harness hands MAME (dumper/MameFloppyImage.cs): a disk written as flux reads back as the same
/// sectors, wherever the index falls on each track.
/// </summary>
public class MameFloppyImageTests
{
    [Theory]
    [InlineData(MameFloppyImage.SingleSidedSize)]
    [InlineData(MameFloppyImage.DoubleSidedSize)]
    public void ToRaw_ReadsBackTheDiskWritten(int size)
    {
        byte[] disk = RandomDisk(size, seed: size);

        var (raw, unreadable, acrossIndex) = MameFloppyImage.ToRaw(MameFloppyImage.FromRaw(disk));

        Assert.Empty(unreadable);
        Assert.Empty(acrossIndex);
        Assert.Equal(disk, raw);
    }

    // Turning each track's flux round by up to a revolution puts the index inside a sector on most tracks, as the Mac
    // does when it rewrites the last sector on a track past the index: every sector still reads back.
    [Fact]
    public void ToRaw_ReadsSectorsAcrossTheIndex()
    {
        byte[] disk = RandomDisk(MameFloppyImage.DoubleSidedSize, seed: 7);
        byte[] mfi = MameFloppyImage.FromRaw(disk);
        var random = new Random(11);

        var (raw, unreadable, acrossIndex) = MameFloppyImage.ToRaw(Rotate(mfi, () => random.Next(Revolution)));

        Assert.Empty(unreadable);
        Assert.True(acrossIndex.Count > 80, $"{acrossIndex.Count} sectors across the index");
        Assert.Equal(disk, raw);
    }

    [Fact]
    public void ToRaw_ListsASectorItCannotRead()
    {
        byte[] disk = RandomDisk(MameFloppyImage.SingleSidedSize, seed: 3);
        byte[] mfi = MameFloppyImage.FromRaw(disk);

        // Track 0's flux with a stretch of it removed: the sector there is lost.
        var (raw, unreadable, _) = MameFloppyImage.ToRaw(Edit(mfi, (track, times) =>
            track == 0 ? [.. times.Where(t => t is < 100_000_000 or > 101_000_000)] : times));

        var lost = Assert.Single(unreadable);
        Assert.Equal(0, lost.Track);
        Assert.Equal(0, lost.Head);
        Assert.True(raw.AsSpan(lost.Sector * 512, 512).IndexOfAnyExcept((byte)0) < 0);
        Assert.Equal(disk.AsSpan(MameFloppyImage.SectorsOnTrack(0) * 512).ToArray(), raw.AsSpan(MameFloppyImage.SectorsOnTrack(0) * 512).ToArray());
    }

    private const int Revolution = 200_000_000;

    private static byte[] RandomDisk(int size, int seed)
    {
        var disk = new byte[size];
        new Random(seed).NextBytes(disk);
        return disk;
    }

    private static byte[] Rotate(byte[] mfi, Func<int> shift) => Edit(mfi, (_, times) =>
    {
        int by = shift();
        return [.. times.Select(t => (t + by) % Revolution).Order()];
    });

    // The MFI with each track's flux changes (absolute times) replaced.
    private static byte[] Edit(byte[] mfi, Func<int, List<int>, List<int>> edit)
    {
        int heads = BinaryPrimitives.ReadInt32LittleEndian(mfi.AsSpan(20));
        using var file = new MemoryStream();
        file.Write(mfi, 0, 32 + 80 * heads * 16);
        byte[] entries = mfi.AsSpan(32, 80 * heads * 16).ToArray();
        for (int index = 0; index < 80 * heads; index++)
        {
            var entry = entries.AsSpan(index * 16, 16);
            int offset = BinaryPrimitives.ReadInt32LittleEndian(entry);
            int compressed = BinaryPrimitives.ReadInt32LittleEndian(entry[4..]);
            var data = new byte[BinaryPrimitives.ReadInt32LittleEndian(entry[8..])];
            using (var zlib = new ZLibStream(new MemoryStream(mfi, offset, compressed), CompressionMode.Decompress))
            {
                zlib.ReadExactly(data);
            }

            var times = new List<int>();
            int time = 0;
            for (int i = 0; i < data.Length; i += 4)
            {
                time += BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(i));
                times.Add(time);
            }

            var edited = edit(index / heads, times);
            var output = new byte[edited.Count * 4];
            for (int i = 0, previous = 0; i < edited.Count; previous = edited[i], i++)
            {
                BinaryPrimitives.WriteInt32LittleEndian(output.AsSpan(i * 4), edited[i] - previous);
            }

            long start = file.Position;
            using (var zlib = new ZLibStream(file, CompressionLevel.Fastest, leaveOpen: true))
            {
                zlib.Write(output);
            }

            BinaryPrimitives.WriteInt32LittleEndian(entry, (int)start);
            BinaryPrimitives.WriteInt32LittleEndian(entry[4..], (int)(file.Position - start));
            BinaryPrimitives.WriteInt32LittleEndian(entry[8..], output.Length);
        }

        file.Position = 32;
        file.Write(entries);
        return file.ToArray();
    }
}
