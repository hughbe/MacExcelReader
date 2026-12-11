using System.Buffers.Binary;
using System.IO.Compression;

/// <summary>
/// A Mac 400K or 800K floppy as MAME's own image (MFI), which keeps the flux on each track. MAME writes a raw image
/// back by decoding each track once round from the index, so a sector the Mac rewrote across the index, which only
/// the last one on a track can be, can slip a bit at the seam and fail its checksum, and MAME then saves it as zeros
/// (docs/Testing.md). MAME writes an MFI back as the flux it holds, so the harness hands MAME its disks in this form
/// and decodes them itself, reading each track twice round so that no sector straddles a seam.
/// </summary>
static class MameFloppyImage
{
    public const int SingleSidedSize = 400 * 1024;
    public const int DoubleSidedSize = 800 * 1024;

    private const int Tracks = 80;
    private const int SectorSize = 512;
    private const int TagSize = 12;
    private const int SpeedZoneTracks = 16;

    // A revolution in MFI time units, the flux types MFI keeps in a time's top four bits, and its header's codes.
    private const int Revolution = 200_000_000;
    private const uint TimeMask = 0x0fff_ffff;
    private const uint TypeMask = 0xf000_0000;
    private const uint FluxChange = 0;
    private const uint FormFactor35Inch = 0x2020_3533;
    private const uint SingleSidedDoubleDensity = 0x4444_5353;
    private const uint DoubleSidedDoubleDensity = 0x4444_5344;
    private const int HeaderSize = 32;
    private const int EntrySize = 16;
    private static ReadOnlySpan<byte> Signature => "MAMEFLOPPYIMAGE\0"u8;

    // MAME's Mac drives turn at one speed in each zone of 16 tracks, and its tracks have 1.979 µs cells: cells per
    // revolution are 60 s / 1.979 µs / rpm. Each sector takes 6208 cells, and what is left is a gap after the index.
    private static ReadOnlySpan<short> ZoneRpm => [394, 429, 472, 525, 590];
    private const int CellsPerMinute = 30_318_342;
    private const int CellsPerSector = 6208;
    private const int SyncGroupCells = 48;

    // The GCR marks: address and data field prologues, and the epilogue both end with.
    private const int AddressMark = 0xd5aa96;
    private const int DataMark = 0xd5aaad;
    private const byte EpilogueFirst = 0xde;
    private const byte EpilogueSecond = 0xaa;
    private const int GroupCount = 175;

    // Sector format byte in the address field: 2:1 interleave, with bit 5 set on a two-sided disk.
    private const byte Format = 0x02;
    private const byte TwoSided = 0x20;
    private const byte SideBit = 0x20;
    private const byte TrackHighBit = 0x40;

    private static ReadOnlySpan<byte> SixAndTwo =>
    [
        0x96, 0x97, 0x9a, 0x9b, 0x9d, 0x9e, 0x9f, 0xa6, 0xa7, 0xab, 0xac, 0xad, 0xae, 0xaf, 0xb2, 0xb3,
        0xb4, 0xb5, 0xb6, 0xb7, 0xb9, 0xba, 0xbb, 0xbc, 0xbd, 0xbe, 0xbf, 0xcb, 0xcd, 0xce, 0xcf, 0xd3,
        0xd6, 0xd7, 0xd9, 0xda, 0xdb, 0xdc, 0xdd, 0xde, 0xdf, 0xe5, 0xe6, 0xe7, 0xe9, 0xea, 0xeb, 0xec,
        0xed, 0xee, 0xef, 0xf2, 0xf3, 0xf4, 0xf5, 0xf6, 0xf7, 0xf9, 0xfa, 0xfb, 0xfc, 0xfd, 0xfe, 0xff,
    ];

    private static readonly sbyte[] SixAndTwoValues = BuildDecodeTable();

    private static sbyte[] BuildDecodeTable()
    {
        var table = new sbyte[256];
        Array.Fill(table, (sbyte)-1);
        for (int i = 0; i < SixAndTwo.Length; i++)
        {
            table[SixAndTwo[i]] = (sbyte)i;
        }

        return table;
    }

    /// <summary>Whether an image of this many bytes is a raw 400K or 800K disk this class can convert.</summary>
    public static bool IsRawDisk(long length) => length is SingleSidedSize or DoubleSidedSize;

    public static int SectorsOnTrack(int track) => 12 - track / SpeedZoneTracks;

    private static int CellsPerRevolution(int track) => CellsPerMinute / ZoneRpm[track / SpeedZoneTracks];

    /// <summary>
    /// The MFI of a raw disk image, its tracks laid out as MAME lays out a raw image's when it loads one, so the Mac
    /// sees the same disk either way.
    /// </summary>
    public static byte[] FromRaw(ReadOnlySpan<byte> raw)
    {
        int heads = raw.Length switch
        {
            SingleSidedSize => 1,
            DoubleSidedSize => 2,
            _ => throw new ArgumentException($"A raw Mac disk is {SingleSidedSize} or {DoubleSidedSize} bytes, not {raw.Length}.", nameof(raw)),
        };

        using var file = new MemoryStream();
        Span<byte> header = stackalloc byte[HeaderSize];
        Signature.CopyTo(header);
        BinaryPrimitives.WriteUInt32LittleEndian(header[16..], Tracks);
        BinaryPrimitives.WriteUInt32LittleEndian(header[20..], (uint)heads);
        BinaryPrimitives.WriteUInt32LittleEndian(header[24..], FormFactor35Inch);
        BinaryPrimitives.WriteUInt32LittleEndian(header[28..], heads == 2 ? DoubleSidedDoubleDensity : SingleSidedDoubleDensity);
        file.Write(header);
        var entries = new byte[Tracks * heads * EntrySize];
        file.Write(entries);

        var cells = new List<bool>(80_000);
        var flux = new List<uint>(40_000);
        int position = 0;
        for (int track = 0; track < Tracks; track++)
        {
            for (int head = 0; head < heads; head++)
            {
                int sectors = SectorsOnTrack(track);
                var data = raw.Slice(position, sectors * SectorSize);
                position += sectors * SectorSize;
                WriteTrack(cells, track, head, heads, data);

                // A flux change in the middle of each 1 cell, the revolution split evenly between the cells.
                flux.Clear();
                uint previous = 0;
                for (int i = 0; i < cells.Count; i++)
                {
                    if (cells[i])
                    {
                        uint time = (uint)((ulong)Revolution * (ulong)(i * 2 + 1) / (ulong)(cells.Count * 2));
                        flux.Add(FluxChange | (time - previous));
                        previous = time;
                    }
                }

                var uncompressed = new byte[flux.Count * 4];
                for (int i = 0; i < flux.Count; i++)
                {
                    BinaryPrimitives.WriteUInt32LittleEndian(uncompressed.AsSpan(i * 4), flux[i]);
                }

                long offset = file.Position;
                using (var zlib = new ZLibStream(file, CompressionLevel.Optimal, leaveOpen: true))
                {
                    zlib.Write(uncompressed);
                }

                var entry = entries.AsSpan((track * heads + head) * EntrySize, EntrySize);
                BinaryPrimitives.WriteUInt32LittleEndian(entry, (uint)offset);
                BinaryPrimitives.WriteUInt32LittleEndian(entry[4..], (uint)(file.Position - offset));
                BinaryPrimitives.WriteUInt32LittleEndian(entry[8..], (uint)uncompressed.Length);
            }
        }

        file.Position = HeaderSize;
        file.Write(entries);
        return file.ToArray();
    }

    // A track's cells as MAME builds them from a raw image: a gap of sync groups after the index, then each sector,
    // in 2:1 interleave, with an address field, a data field of a 12-byte tag of zeros and the sector's 512 bytes,
    // and the checksums.
    private static void WriteTrack(List<bool> cells, int track, int head, int heads, ReadOnlySpan<byte> data)
    {
        cells.Clear();
        int sectors = SectorsOnTrack(track);
        Span<int> order = stackalloc int[sectors];
        for (int sector = 0, slot = 0; sector < sectors; sector++)
        {
            order[slot] = sector;
            slot = (slot + 2) % sectors;
            if (slot == 0)
            {
                slot = 1;
            }
        }

        int gap = CellsPerRevolution(track) - CellsPerSector * sectors;
        int part = gap % SyncGroupCells;
        if (part >= SyncGroupCells / 2)
        {
            Bits(cells, part - SyncGroupCells / 2, 0xff3fcf);
            Bits(cells, 24, 0xf3fcff);
        }
        else
        {
            Bits(cells, part, 0xf3fcff);
        }

        for (int i = 0; i < gap / SyncGroupCells; i++)
        {
            SyncGroup(cells);
        }

        byte format = (byte)(heads == 2 ? Format | TwoSided : Format);
        Span<byte> field = stackalloc byte[TagSize + SectorSize];
        foreach (int sector in order)
        {
            for (int i = 0; i < 8; i++)
            {
                SyncGroup(cells);
            }

            byte side = (byte)(((track & TrackHighBit) != 0 ? 1 : 0) | (head != 0 ? SideBit : 0));
            Bits(cells, 24, AddressMark);
            Bits(cells, 8, SixAndTwo[track & 0x3f]);
            Bits(cells, 8, SixAndTwo[sector]);
            Bits(cells, 8, SixAndTwo[side]);
            Bits(cells, 8, SixAndTwo[format & 0x3f]);
            Bits(cells, 8, SixAndTwo[(track ^ sector ^ side ^ format) & 0x3f]);
            Bits(cells, 24, 0xdeaaff);
            SyncGroup(cells);

            Bits(cells, 24, DataMark);
            Bits(cells, 8, SixAndTwo[sector]);
            field.Clear();
            data.Slice(sector * SectorSize, SectorSize).CopyTo(field[TagSize..]);
            byte ca = 0, cb = 0, cc = 0;
            for (int i = 0; i < GroupCount; i++)
            {
                bool last = i == GroupCount - 1;
                byte va = field[3 * i], vb = field[3 * i + 1], vc = last ? (byte)0 : field[3 * i + 2];
                cc = (byte)((cc << 1) | (cc >> 7));
                int sumA = ca + va + (cc & 1);
                ca = (byte)sumA;
                va ^= cc;
                int sumB = cb + vb + (sumA >> 8);
                cb = (byte)sumB;
                vb ^= ca;
                if (!last)
                {
                    cc = (byte)(cc + vc + (sumB >> 8));
                }

                vc ^= cb;
                uint group = Encode(va, vb, vc);
                Bits(cells, last ? 24 : 32, last ? group >> 8 : group);
            }

            Bits(cells, 32, Encode(ca, cb, cc));
            Bits(cells, 32, 0xdeaaffff);
        }
    }

    private static void SyncGroup(List<bool> cells)
    {
        Bits(cells, 24, 0xff3fcf);
        Bits(cells, 24, 0xf3fcff);
    }

    private static void Bits(List<bool> cells, int count, uint value)
    {
        for (int i = count - 1; i >= 0; i--)
        {
            cells.Add(((value >> i) & 1) != 0);
        }
    }

    private static uint Encode(byte va, byte vb, byte vc) =>
        (uint)SixAndTwo[((va >> 2) & 0x30) | ((vb >> 4) & 0x0c) | ((vc >> 6) & 0x03)] << 24
        | (uint)SixAndTwo[va & 0x3f] << 16 | (uint)SixAndTwo[vb & 0x3f] << 8 | SixAndTwo[vc & 0x3f];

    /// <summary>A sector the decoder could not read, or one whose fields cross a track's index.</summary>
    public readonly record struct SectorPlace(int Track, int Head, int Sector);

    /// <summary>
    /// The raw image of an MFI holding a Mac 400K or 800K disk, each sector decoded from its track's flux. A sector
    /// no field of which reads back with good checksums is left as zeros and listed in <c>Unreadable</c>;
    /// <c>AcrossIndex</c> lists those whose data field crosses the index, the ones MAME's own raw save can lose.
    /// </summary>
    public static (byte[] Raw, List<SectorPlace> Unreadable, List<SectorPlace> AcrossIndex) ToRaw(ReadOnlySpan<byte> mfi)
    {
        if (mfi.Length < HeaderSize || !mfi[..Signature.Length].SequenceEqual(Signature))
        {
            throw new InvalidDataException("Not a MAME floppy image (MFI).");
        }

        uint cylinders = BinaryPrimitives.ReadUInt32LittleEndian(mfi[16..]);
        int heads = (int)BinaryPrimitives.ReadUInt32LittleEndian(mfi[20..]);
        if (cylinders != Tracks || heads is not (1 or 2))
        {
            throw new InvalidDataException($"An MFI of {cylinders} tracks and {heads} heads is not a Mac 400K or 800K disk.");
        }

        var raw = new byte[heads == 2 ? DoubleSidedSize : SingleSidedSize];
        var unreadable = new List<SectorPlace>();
        var acrossIndex = new List<SectorPlace>();
        int position = 0;
        var times = new List<int>(40_000);
        for (int track = 0; track < Tracks; track++)
        {
            for (int head = 0; head < heads; head++)
            {
                var entry = mfi.Slice(HeaderSize + (track * heads + head) * EntrySize, EntrySize);
                int offset = (int)BinaryPrimitives.ReadUInt32LittleEndian(entry);
                int compressed = (int)BinaryPrimitives.ReadUInt32LittleEndian(entry[4..]);
                int size = (int)BinaryPrimitives.ReadUInt32LittleEndian(entry[8..]);
                times.Clear();
                if (size > 0)
                {
                    var uncompressed = new byte[size];
                    using var zlib = new ZLibStream(new MemoryStream(mfi.Slice(offset, compressed).ToArray()), CompressionMode.Decompress);
                    zlib.ReadExactly(uncompressed);
                    uint time = 0;
                    for (int i = 0; i < size; i += 4)
                    {
                        uint value = BinaryPrimitives.ReadUInt32LittleEndian(uncompressed.AsSpan(i));
                        time += value & TimeMask;
                        if ((value & TypeMask) == FluxChange)
                        {
                            times.Add((int)time);
                        }
                    }
                }

                int sectors = SectorsOnTrack(track);
                var found = new bool[sectors];
                DecodeTrack(times, track, head, raw.AsSpan(position, sectors * SectorSize), found, acrossIndex);
                for (int sector = 0; sector < sectors; sector++)
                {
                    if (!found[sector])
                    {
                        unreadable.Add(new SectorPlace(track, head, sector));
                    }
                }

                position += sectors * SectorSize;
            }
        }

        return (raw, unreadable, acrossIndex);
    }

    // The track read twice round from the index, as one stream of cells: the length of each gap between flux changes
    // in cells, tracked as the Mac's writing drifts, gives the zeros before each 1. Nibbles are framed as the IWM frames
    // them, a byte ending at its eighth bit from a 1.
    private static void DecodeTrack(List<int> times, int track, int head, Span<byte> sectors, bool[] found, List<SectorPlace> acrossIndex)
    {
        if (times.Count < 2)
        {
            return;
        }

        var nibbles = new List<byte>(30_000);
        var nibbleCells = new List<int>(30_000);
        double cell = (double)Revolution / CellsPerRevolution(track);
        int cellCount = 0, register = 0, firstRevolutionCells = -1;
        int previous = times[^1] - Revolution;
        for (int pass = 0; pass < 2; pass++)
        {
            if (pass == 1)
            {
                firstRevolutionCells = cellCount;
            }

            foreach (int t in times)
            {
                int time = t + pass * Revolution;
                double gap = time - previous;
                previous = time;
                int count = (int)Math.Round(gap / cell);
                if (count < 1)
                {
                    count = 1;
                }
                else if (count <= 3)
                {
                    cell += (gap / count - cell) / 16;
                }

                // The zeros, then the 1.
                for (int i = 0; i < count; i++)
                {
                    register = (register << 1) | (i == count - 1 ? 1 : 0);
                    cellCount++;
                    if ((register & 0x80) != 0)
                    {
                        nibbles.Add((byte)register);
                        nibbleCells.Add(cellCount);
                        register = 0;
                    }
                }
            }
        }

        var data = new byte[TagSize + SectorSize];
        for (int p = 0; p + 3 < nibbles.Count; p++)
        {
            if ((nibbles[p] << 16 | nibbles[p + 1] << 8 | nibbles[p + 2]) != AddressMark)
            {
                continue;
            }

            int header = p + 3;
            if (header + 7 > nibbles.Count)
            {
                break;
            }

            int t = SixAndTwoValues[nibbles[header]], s = SixAndTwoValues[nibbles[header + 1]];
            int side = SixAndTwoValues[nibbles[header + 2]], format = SixAndTwoValues[nibbles[header + 3]];
            int check = SixAndTwoValues[nibbles[header + 4]];
            if ((t | s | side | format | check) < 0 || ((t ^ s ^ side ^ format) & 0x3f) != check
                || nibbles[header + 5] != EpilogueFirst || nibbles[header + 6] != EpilogueSecond)
            {
                continue;
            }

            int fieldTrack = t | ((side & 1) != 0 ? TrackHighBit : 0);
            int fieldHead = (side & SideBit) != 0 ? 1 : 0;
            if (fieldTrack != track || fieldHead != head || s >= found.Length || found[s])
            {
                continue;
            }

            // The data field follows within a few sync groups.
            int mark = -1;
            for (int q = header + 7; q + 3 < nibbles.Count && q < header + 64; q++)
            {
                int three = nibbles[q] << 16 | nibbles[q + 1] << 8 | nibbles[q + 2];
                if (three == AddressMark)
                {
                    break;
                }

                if (three == DataMark)
                {
                    mark = q + 3;
                    break;
                }
            }

            // The sector number, 175 groups (the last of three nibbles), the checksum and the epilogue.
            if (mark < 0 || mark + 1 + GroupCount * 4 - 1 + 6 > nibbles.Count || !ReadData(nibbles, mark + 1, data))
            {
                continue;
            }

            data.AsSpan(TagSize).CopyTo(sectors.Slice(s * SectorSize, SectorSize));
            found[s] = true;
            int end = mark + 1 + GroupCount * 4 - 1 + 6 - 1;
            if (nibbleCells[mark] <= firstRevolutionCells && nibbleCells[end] > firstRevolutionCells)
            {
                acrossIndex.Add(new SectorPlace(track, head, s));
            }
        }
    }

    private static bool ReadData(List<byte> nibbles, int start, byte[] data)
    {
        byte ca = 0, cb = 0, cc = 0;
        int p = start;
        for (int i = 0; i < GroupCount; i++)
        {
            bool last = i == GroupCount - 1;
            if (!Decode(nibbles[p], nibbles[p + 1], nibbles[p + 2], last ? SixAndTwo[0] : nibbles[p + 3], out byte va, out byte vb, out byte vc))
            {
                return false;
            }

            p += last ? 3 : 4;
            cc = (byte)((cc << 1) | (cc >> 7));
            va ^= cc;
            int sumA = ca + va + (cc & 1);
            ca = (byte)sumA;
            vb ^= ca;
            int sumB = cb + vb + (sumA >> 8);
            cb = (byte)sumB;
            vc ^= cb;
            data[3 * i] = va;
            data[3 * i + 1] = vb;
            if (!last)
            {
                cc = (byte)(cc + vc + (sumB >> 8));
                data[3 * i + 2] = vc;
            }
        }

        return Decode(nibbles[p], nibbles[p + 1], nibbles[p + 2], nibbles[p + 3], out byte a, out byte b, out byte c)
            && a == ca && b == cb && c == cc && nibbles[p + 4] == EpilogueFirst && nibbles[p + 5] == EpilogueSecond;
    }

    private static bool Decode(byte e0, byte e1, byte e2, byte e3, out byte va, out byte vb, out byte vc)
    {
        int d0 = SixAndTwoValues[e0], d1 = SixAndTwoValues[e1], d2 = SixAndTwoValues[e2], d3 = SixAndTwoValues[e3];
        va = (byte)(((d0 << 2) & 0xc0) | d1);
        vb = (byte)(((d0 << 4) & 0xc0) | d2);
        vc = (byte)(((d0 << 6) & 0xc0) | d3);
        return (d0 | d1 | d2 | d3) >= 0;
    }
}
