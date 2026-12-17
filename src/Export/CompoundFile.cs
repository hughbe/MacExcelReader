using System.Buffers.Binary;

namespace MacExcelReader.Export;

// Writes a Compound File Binary file ([MS-CFB]) holding one stream, as an Excel 97–2003 workbook holds its
// "Workbook" stream: version 3, 512-byte sectors, the stream in a chain of sectors, then the directory, then the
// allocation table, and the DIFAT sectors that list the allocation table's sectors past the header's 109.
internal static class CompoundFile
{
    private const int SectorSize = 512;
    private const int HeaderSize = 512;
    private const int EntrySize = 128;
    private const int EntriesPerSector = SectorSize / EntrySize;
    private const int IdsPerSector = SectorSize / 4;
    private const int HeaderDifatCount = 109;

    // A stream shorter than this lives in the mini stream; padding the stream to it keeps every stream in sectors.
    public const int MiniStreamCutoff = 4096;

    private const uint FreeSector = 0xFFFFFFFF, EndOfChain = 0xFFFFFFFE, FatSector = 0xFFFFFFFD, DifatSector = 0xFFFFFFFC;
    private const uint NoStream = 0xFFFFFFFF;

    private static ReadOnlySpan<byte> Signature => [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

    public static void Write(Stream output, string streamName, ReadOnlySpan<byte> data)
    {
        int length = Math.Max(data.Length, MiniStreamCutoff);
        int dataSectors = (length + SectorSize - 1) / SectorSize;
        const int directorySectors = 1;

        // The allocation table covers every sector, its own and the DIFAT's included.
        int fatSectors = 0, difatSectors = 0;
        while (true)
        {
            int total = dataSectors + directorySectors + fatSectors + difatSectors;
            int neededFat = (total + IdsPerSector - 1) / IdsPerSector;
            int neededDifat = neededFat <= HeaderDifatCount ? 0 : (neededFat - HeaderDifatCount + IdsPerSector - 2) / (IdsPerSector - 1);
            if (neededFat == fatSectors && neededDifat == difatSectors)
            {
                break;
            }

            fatSectors = neededFat;
            difatSectors = neededDifat;
        }

        int directoryStart = dataSectors;
        int fatStart = directoryStart + directorySectors;
        int difatStart = fatStart + fatSectors;
        int sectorCount = difatStart + difatSectors;

        var file = new byte[HeaderSize + sectorCount * SectorSize];
        var header = file.AsSpan(0, HeaderSize);
        Signature.CopyTo(header);
        BinaryPrimitives.WriteUInt16LittleEndian(header.Slice(0x18), 0x003E);   // minor version
        BinaryPrimitives.WriteUInt16LittleEndian(header.Slice(0x1A), 0x0003);   // major version 3
        BinaryPrimitives.WriteUInt16LittleEndian(header.Slice(0x1C), 0xFFFE);   // little-endian
        BinaryPrimitives.WriteUInt16LittleEndian(header.Slice(0x1E), 9);        // 512-byte sectors
        BinaryPrimitives.WriteUInt16LittleEndian(header.Slice(0x20), 6);        // 64-byte mini sectors
        BinaryPrimitives.WriteInt32LittleEndian(header.Slice(0x2C), fatSectors);
        BinaryPrimitives.WriteInt32LittleEndian(header.Slice(0x30), directoryStart);
        BinaryPrimitives.WriteInt32LittleEndian(header.Slice(0x38), MiniStreamCutoff);
        BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(0x3C), EndOfChain);   // no mini allocation table
        BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(0x44), difatSectors > 0 ? (uint)difatStart : EndOfChain);
        BinaryPrimitives.WriteInt32LittleEndian(header.Slice(0x48), difatSectors);

        // The DIFAT: the first 109 allocation-table sectors in the header, the rest in DIFAT sectors, each ending with
        // the next DIFAT sector's number.
        for (int i = 0; i < HeaderDifatCount; i++)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(0x4C + i * 4), i < fatSectors ? (uint)(fatStart + i) : FreeSector);
        }

        for (int d = 0; d < difatSectors; d++)
        {
            var sector = Sector(file, difatStart + d);
            for (int i = 0; i < IdsPerSector - 1; i++)
            {
                int listed = HeaderDifatCount + d * (IdsPerSector - 1) + i;
                BinaryPrimitives.WriteUInt32LittleEndian(sector.Slice(i * 4), listed < fatSectors ? (uint)(fatStart + listed) : FreeSector);
            }

            BinaryPrimitives.WriteUInt32LittleEndian(sector.Slice(SectorSize - 4), d + 1 < difatSectors ? (uint)(difatStart + d + 1) : EndOfChain);
        }

        // The stream, padded with zeros.
        data.CopyTo(file.AsSpan(HeaderSize));

        // The directory: the root, the stream, and two unused entries.
        var directory = Sector(file, directoryStart);
        WriteEntry(directory, "Root Entry", type: 5, child: 1, start: EndOfChain, size: 0);
        WriteEntry(directory.Slice(EntrySize), streamName, type: 2, child: NoStream, start: 0, size: (uint)length);
        for (int i = 2; i < EntriesPerSector; i++)
        {
            var unused = directory.Slice(i * EntrySize, EntrySize);
            BinaryPrimitives.WriteUInt32LittleEndian(unused.Slice(0x44), NoStream);
            BinaryPrimitives.WriteUInt32LittleEndian(unused.Slice(0x48), NoStream);
            BinaryPrimitives.WriteUInt32LittleEndian(unused.Slice(0x4C), NoStream);
        }

        // The allocation table: the stream's chain, the directory's, then the table's own sectors and the DIFAT's.
        var fat = new uint[fatSectors * IdsPerSector];
        Array.Fill(fat, FreeSector);
        for (int i = 0; i < dataSectors; i++)
        {
            fat[i] = i + 1 < dataSectors ? (uint)(i + 1) : EndOfChain;
        }

        fat[directoryStart] = EndOfChain;
        for (int i = 0; i < fatSectors; i++)
        {
            fat[fatStart + i] = FatSector;
        }

        for (int i = 0; i < difatSectors; i++)
        {
            fat[difatStart + i] = DifatSector;
        }

        for (int i = 0; i < fat.Length; i++)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(file.AsSpan(HeaderSize + fatStart * SectorSize + i * 4), fat[i]);
        }

        output.Write(file);
    }

    private static Span<byte> Sector(byte[] file, int sector) => file.AsSpan(HeaderSize + sector * SectorSize, SectorSize);

    private static void WriteEntry(Span<byte> entry, string name, byte type, uint child, uint start, uint size)
    {
        for (int i = 0; i < name.Length; i++)
        {
            BinaryPrimitives.WriteUInt16LittleEndian(entry.Slice(i * 2), name[i]);
        }

        BinaryPrimitives.WriteUInt16LittleEndian(entry.Slice(0x40), (ushort)((name.Length + 1) * 2));
        entry[0x42] = type;
        entry[0x43] = 1;   // black
        BinaryPrimitives.WriteUInt32LittleEndian(entry.Slice(0x44), NoStream);   // left sibling
        BinaryPrimitives.WriteUInt32LittleEndian(entry.Slice(0x48), NoStream);   // right sibling
        BinaryPrimitives.WriteUInt32LittleEndian(entry.Slice(0x4C), child);
        BinaryPrimitives.WriteUInt32LittleEndian(entry.Slice(0x74), start);
        BinaryPrimitives.WriteUInt32LittleEndian(entry.Slice(0x78), size);
    }
}
