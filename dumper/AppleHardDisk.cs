using System.Buffers.Binary;
using System.Text;
using ResourceForkReader;

/// <summary>
/// A SCSI hard disk as Apple HD SC Setup formats one, which the Mac II's ROM boots from: block 0 is the driver
/// descriptor map, naming the driver the ROM loads and runs; blocks 1 to 3 are the partition map, whose entries are the
/// map itself, the driver's partition and the volume's; the driver follows at block 64, and the volume after it. The
/// driver takes a partition of type <c>Apple_HFS</c>, whatever the volume inside (an MFS one here), only when HD SC Setup
/// has marked its entry (<see cref="SetupMark"/>), and adds it to the drive queue; the ROM then boots from the volume's
/// boot blocks as from a floppy's.
/// </summary>
static class AppleHardDisk
{
    private const int BlockSize = 512;
    private const ushort DescriptorSignature = 0x4552;   // "ER"
    private const ushort PartitionSignature = 0x504D;    // "PM"
    private const int MapEntries = 3;
    private const int MapBlocks = 63;
    private const int DriverStart = 1 + MapBlocks;

    // A driver descriptor's type for the Mac OS.
    private const ushort MacDriver = 1;

    // The mark HD SC Setup leaves at offset 0x88 of a volume's entry, in the map entry's padding, which its driver checks
    // for. HD SC Setup puts its drive model's transfer settings after it, at 0x8C to 0x97; all 0, the driver reads and
    // writes a block at a time, polling, and starts no timed work.
    private const uint SetupMark = 0x139AD;
    private const int SetupMarkOffset = 0x88;

    // pmPartStatus: valid, allocated, in use, bootable, readable, writable and its boot code position-independent.
    private const uint PartitionUsable = 0x7F;

    /// <summary>The creator of Apple HD SC Setup, which holds the driver it writes to a disk.</summary>
    public const string SetupCreator = "scsi";

    /// <summary>
    /// Gets Apple's SCSI driver from Apple HD SC Setup's resource fork, which begins with the branch the ROM jumps to:
    /// resource <c>scsi</c> 1 in System 5.0's Setup, <c>scsi</c> 128 in System 6.0.8's.
    /// </summary>
    public static byte[] Driver(byte[] setupResourceFork)
    {
        var fork = new ResourceFork(new MemoryStream(setupResourceFork, writable: false));
        foreach (short id in (ReadOnlySpan<short>)[SystemFiveDriver, SystemSixDriver])
        {
            if (fork.TryGetResource(DriverType, id, out var driver))
            {
                return fork.GetResourceData(driver);
            }
        }

        throw new InvalidOperationException($"Apple HD SC Setup has no driver (resource {DriverType} {SystemFiveDriver} or {SystemSixDriver}).");
    }

    // The type and IDs of the driver resource in Apple HD SC Setup.
    private const string DriverType = "scsi";
    private const short SystemFiveDriver = 1;
    private const short SystemSixDriver = 128;

    /// <summary>Writes a disk holding <paramref name="driver"/> and the volume <paramref name="volume"/>, whole blocks.</summary>
    public static byte[] Write(byte[] driver, byte[] volume)
    {
        if (volume.Length % BlockSize != 0)
        {
            throw new ArgumentException("The volume is not a whole number of blocks.", nameof(volume));
        }

        int driverBlocks = (driver.Length + BlockSize - 1) / BlockSize;
        int volumeStart = DriverStart + driverBlocks;
        int volumeBlocks = volume.Length / BlockSize;
        int total = volumeStart + volumeBlocks;
        var disk = new byte[total * BlockSize];

        var descriptor = disk.AsSpan(0, BlockSize);
        BinaryPrimitives.WriteUInt16BigEndian(descriptor, DescriptorSignature);
        BinaryPrimitives.WriteUInt16BigEndian(descriptor[2..], BlockSize);
        BinaryPrimitives.WriteUInt32BigEndian(descriptor[4..], (uint)total);
        BinaryPrimitives.WriteUInt16BigEndian(descriptor[16..], 1);
        BinaryPrimitives.WriteUInt32BigEndian(descriptor[18..], DriverStart);
        BinaryPrimitives.WriteUInt16BigEndian(descriptor[22..], (ushort)driverBlocks);
        BinaryPrimitives.WriteUInt16BigEndian(descriptor[24..], MacDriver);

        Partition(disk, 1, 1, MapBlocks, "Apple", "Apple_partition_map", 0);
        var driverEntry = Partition(disk, 2, DriverStart, driverBlocks, "Macintosh", "Apple_Driver", PartitionUsable);
        BinaryPrimitives.WriteUInt32BigEndian(driverEntry[96..], (uint)driver.Length);
        BinaryPrimitives.WriteUInt16BigEndian(driverEntry[118..], Checksum(driver));
        Encoding.ASCII.GetBytes("68000").CopyTo(driverEntry[120..]);
        var volumeEntry = Partition(disk, 3, volumeStart, volumeBlocks, "MacOS", "Apple_HFS", PartitionUsable);
        BinaryPrimitives.WriteUInt32BigEndian(volumeEntry[SetupMarkOffset..], SetupMark);

        driver.CopyTo(disk, DriverStart * BlockSize);
        volume.CopyTo(disk, volumeStart * BlockSize);
        return disk;
    }

    // A partition map entry in its block: where the partition starts and how long it is, in blocks, its name and type,
    // and its data, the whole partition.
    private static Span<byte> Partition(byte[] disk, int block, int start, int count, string name, string type, uint status)
    {
        var entry = disk.AsSpan(block * BlockSize, BlockSize);
        BinaryPrimitives.WriteUInt16BigEndian(entry, PartitionSignature);
        BinaryPrimitives.WriteUInt32BigEndian(entry[4..], MapEntries);
        BinaryPrimitives.WriteUInt32BigEndian(entry[8..], (uint)start);
        BinaryPrimitives.WriteUInt32BigEndian(entry[12..], (uint)count);
        Encoding.ASCII.GetBytes(name).CopyTo(entry[16..]);
        Encoding.ASCII.GetBytes(type).CopyTo(entry[48..]);
        BinaryPrimitives.WriteUInt32BigEndian(entry[84..], (uint)count);
        BinaryPrimitives.WriteUInt32BigEndian(entry[88..], status);
        return entry;
    }

    // The driver's checksum in its partition entry: each byte added to a 16-bit sum, which is then rotated left a bit.
    private static ushort Checksum(ReadOnlySpan<byte> driver)
    {
        ushort sum = 0;
        foreach (byte b in driver)
        {
            sum += b;
            sum = (ushort)((sum << 1) | (sum >> 15));
        }

        return sum;
    }
}
