using System.Buffers.Binary;
using AppleSingleReader;
using BinHexReader;
using DiskCopyReader;
using HfsReader;
using MacBinaryReader;
using MfsReader;
using StuffItReader;

namespace MacExcelReader.Cli;

/// <summary>The kinds of file that carry Mac files off a Mac: wrappers of one file, and disk images and archives.</summary>
internal enum MacContainerKind
{
    /// <summary>A MacBinary I, II or III file.</summary>
    MacBinary,

    /// <summary>A BinHex 4.0 file.</summary>
    BinHex,

    /// <summary>An AppleSingle file.</summary>
    AppleSingle,

    /// <summary>An AppleDouble file, which holds a file's resource fork and Finder information but not its data fork.</summary>
    AppleDouble,

    /// <summary>A Disk Copy 4.2 image of an HFS or MFS floppy.</summary>
    DiskCopy,

    /// <summary>An HFS volume, or a disk with an Apple partition map and HFS volumes.</summary>
    HfsDisk,

    /// <summary>An MFS volume, the 400K floppy format Excel 1.00 shipped on.</summary>
    MfsDisk,

    /// <summary>A StuffIt archive, classic or StuffIt 5.</summary>
    StuffIt,
}

/// <summary>A file in a container: the folders it is in (outermost first), its Mac name, Finder type and creator, and
/// its data fork.</summary>
internal sealed record MacFile(IReadOnlyList<string> Folders, string Name, string? Type, string? Creator, byte[] Data);

/// <summary>Recognises and opens the containers <c>macexcel convert</c> looks inside.</summary>
internal static class MacContainer
{
    private const int DiskCopyHeaderSize = 84;
    private const int DiskCopyMagicOffset = 82;
    private const ushort DiskCopyMagic = 0x0100;
    private const int VolumeSignatureOffset = 1024;
    private const ushort HfsSignature = 0x4244; // "BD"
    private const ushort MfsSignature = 0xD2D7;
    private const ushort DriverDescriptorSignature = 0x4552; // "ER"
    private const int PartitionMapOffset = 512;
    private const ushort PartitionMapSignature = 0x504D; // "PM"
    private const uint AppleSingleMagic = 0x00051600;
    private const uint AppleDoubleMagic = 0x00051607;
    private const int StuffItSecondSignatureOffset = 10;

    // BinHex is text: a file counts as BinHex when it carries the line BinHex writes before its data, or its name
    // ends in .hqx. Without one of those, a text file with a ':' at the start of a line would be taken for one.
    private static ReadOnlySpan<byte> BinHexMarker => "(This file must be converted with BinHex"u8;
    private const int BinHexSearchLength = 64 * 1024;

    private static ReadOnlySpan<byte> StuffItClassicSecondSignature => "rLau"u8;
    private static ReadOnlySpan<byte> StuffIt5Signature => "StuffIt (c)1997-"u8;
    private static readonly string[] StuffItClassicSignatures = ["SIT!", "ST46", "ST50", "ST60", "ST65", "STin", "STi2", "STi3", "STi4"];

    /// <summary>The container a file is, from its bytes and, for BinHex, its name; null when it is none.</summary>
    public static MacContainerKind? Identify(byte[] data, string fileName)
    {
        if (data.Length >= sizeof(uint))
        {
            switch (BinaryPrimitives.ReadUInt32BigEndian(data))
            {
                case AppleSingleMagic:
                    return MacContainerKind.AppleSingle;
                case AppleDoubleMagic:
                    return MacContainerKind.AppleDouble;
            }
        }

        if (IsStuffIt(data))
        {
            return MacContainerKind.StuffIt;
        }

        if (IsDiskCopy(data))
        {
            return MacContainerKind.DiskCopy;
        }

        if (DiskKind(data) is { } disk)
        {
            return disk;
        }

        var start = data.AsSpan(0, Math.Min(data.Length, BinHexSearchLength));
        if ((start.IndexOf(BinHexMarker) >= 0 || fileName.EndsWith(".hqx", StringComparison.OrdinalIgnoreCase))
            && BinHexFile.IsBinHex(start))
        {
            return MacContainerKind.BinHex;
        }

        using var stream = new MemoryStream(data, writable: false);
        return MacBinaryFile.IsMacBinary(stream) ? MacContainerKind.MacBinary : null;
    }

    /// <summary>Whether a container holds one file, whose name it gives, rather than a disk or archive of many.</summary>
    public static bool HoldsOneFile(MacContainerKind kind)
        => kind is MacContainerKind.MacBinary or MacContainerKind.BinHex or MacContainerKind.AppleSingle or MacContainerKind.AppleDouble;

    /// <summary>The container's name in words, for messages.</summary>
    public static string Describe(MacContainerKind kind) => kind switch
    {
        MacContainerKind.MacBinary => "MacBinary file",
        MacContainerKind.BinHex => "BinHex file",
        MacContainerKind.AppleSingle => "AppleSingle file",
        MacContainerKind.AppleDouble => "AppleDouble file",
        MacContainerKind.DiskCopy => "Disk Copy image",
        MacContainerKind.HfsDisk => "HFS disk image",
        MacContainerKind.MfsDisk => "MFS disk image",
        _ => "StuffIt archive",
    };

    /// <summary>
    /// Passes each file in a container to <paramref name="found"/>, and each file it could not read to
    /// <paramref name="unreadable"/> with the reason. Throws when the container itself cannot be read; the files passed
    /// before then were read.
    /// </summary>
    public static void Open(byte[] data, MacContainerKind kind, Action<MacFile> found, Action<MacFile, string> unreadable)
    {
        switch (kind)
        {
            case MacContainerKind.MacBinary:
            {
                var file = new MacBinaryFile(new MemoryStream(data, writable: false));
                var header = file.Header;
                found(new MacFile([], header.FileName.ToString(), header.FileType.ToString(), header.Creator.ToString(), file.GetDataFork()));
                break;
            }

            case MacContainerKind.BinHex:
            {
                var file = new BinHexFile(data);
                var header = file.Header;
                var macFile = new MacFile([], header.FileName.ToString(), header.FileType.ToString(), header.Creator.ToString(), file.DataFork.ToArray());
                if (file.IsDataForkCrcValid)
                {
                    found(macFile);
                }
                else
                {
                    unreadable(macFile, "Its data fork does not match the CRC BinHex stored with it.");
                }

                break;
            }

            case MacContainerKind.AppleDouble:
                // An AppleDouble file holds no data fork: the file it belongs to beside it does.
                break;

            case MacContainerKind.AppleSingle:
            {
                var file = new AppleSingleFile(new MemoryStream(data, writable: false));
                var info = file.FinderInfo;
                found(new MacFile([], file.RealName ?? "", info?.FileType.ToString(), info?.Creator.ToString(), file.GetDataFork()));
                break;
            }

            case MacContainerKind.DiskCopy:
            {
                byte[] image = new DiskCopy42Image(new MemoryStream(data, writable: false)).ImageData;
                OpenDisk(image, DiskKind(image) ?? throw new InvalidDataException("The disk in it is neither HFS nor MFS."), found);
                break;
            }

            case MacContainerKind.HfsDisk or MacContainerKind.MfsDisk:
                OpenDisk(data, kind, found);
                break;

            case MacContainerKind.StuffIt:
                OpenStuffIt(data, found, unreadable);
                break;
        }
    }

    private static bool IsStuffIt(ReadOnlySpan<byte> data)
    {
        if (data.StartsWith(StuffIt5Signature))
        {
            return true;
        }

        if (data.Length < StuffItSecondSignatureOffset + StuffItClassicSecondSignature.Length
            || !data.Slice(StuffItSecondSignatureOffset, StuffItClassicSecondSignature.Length).SequenceEqual(StuffItClassicSecondSignature))
        {
            return false;
        }

        foreach (string signature in StuffItClassicSignatures)
        {
            if (data[0] == signature[0] && data[1] == signature[1] && data[2] == signature[2] && data[3] == signature[3])
            {
                return true;
            }
        }

        return false;
    }

    // A Disk Copy 4.2 image: a name of 1 to 63 characters, the format's magic number, and a length that is the header
    // plus the data and tag lengths it records.
    private static bool IsDiskCopy(ReadOnlySpan<byte> data)
    {
        if (data.Length < DiskCopyHeaderSize || data[0] is 0 or > 63
            || BinaryPrimitives.ReadUInt16BigEndian(data[DiskCopyMagicOffset..]) != DiskCopyMagic)
        {
            return false;
        }

        long dataLength = BinaryPrimitives.ReadUInt32BigEndian(data[64..]);
        long tagLength = BinaryPrimitives.ReadUInt32BigEndian(data[68..]);
        return DiskCopyHeaderSize + dataLength + tagLength == data.Length;
    }

    private static MacContainerKind? DiskKind(ReadOnlySpan<byte> data)
    {
        if (data.Length >= PartitionMapOffset + sizeof(ushort)
            && BinaryPrimitives.ReadUInt16BigEndian(data) == DriverDescriptorSignature
            && BinaryPrimitives.ReadUInt16BigEndian(data[PartitionMapOffset..]) == PartitionMapSignature)
        {
            return MacContainerKind.HfsDisk;
        }

        if (data.Length < VolumeSignatureOffset + 2 * 512)
        {
            return null;
        }

        return BinaryPrimitives.ReadUInt16BigEndian(data[VolumeSignatureOffset..]) switch
        {
            HfsSignature => MacContainerKind.HfsDisk,
            MfsSignature => MacContainerKind.MfsDisk,
            _ => null,
        };
    }

    private static void OpenDisk(byte[] image, MacContainerKind kind, Action<MacFile> found)
    {
        if (kind == MacContainerKind.MfsDisk)
        {
            // MFS keeps every file in one list; the folders the Finder showed are not part of the file system.
            var volume = new MFSVolume(new MemoryStream(image, writable: false));
            foreach (var entry in volume.GetEntries())
            {
                found(new MacFile([], entry.Name, entry.FileType, entry.Creator, volume.GetDataForkData(entry)));
            }

            return;
        }

        // The root folder of each volume is named for the volume, so a disk of several volumes keeps each one's files
        // apart.
        var disk = new HFSDisk(new MemoryStream(image, writable: false));
        foreach (var volume in disk.Volumes)
        {
            Walk(volume, [.. volume.RootContents()], [], found);
        }
    }

    // HfsReader 1.0.0's RootContents reads the folder lazily from a buffer that listing another folder overwrites, so
    // each folder is listed in full before any folder in it is.
    private static void Walk(HFSVolume volume, List<HFSNode> nodes, List<string> folders, Action<MacFile> found)
    {
        foreach (var node in nodes)
        {
            switch (node)
            {
                case HFSFile file:
                    var information = file.FileRecord.FileInformation;
                    found(new MacFile(folders, file.Name, FourCharacterCode(information.FileType), FourCharacterCode(information.Creator), volume.GetDataForkData(file)));
                    break;
                case HFSDirectory directory:
                    Walk(volume, [.. volume.ContentsOfDirectory(directory)], [.. folders, directory.Name], found);
                    break;
            }
        }
    }

    private static void OpenStuffIt(byte[] data, Action<MacFile> found, Action<MacFile, string> unreadable)
    {
        var archive = new StuffItArchive(new MemoryStream(data, writable: false));
        Extract(archive, archive.GetRootEntries(), [], found, unreadable);
    }

    private static void Extract(StuffItArchive archive, List<StuffItArchiveEntry> entries, List<string> folders, Action<MacFile> found, Action<MacFile, string> unreadable)
    {
        foreach (var entry in entries)
        {
            if (entry is StuffItArchiveDirectory directory)
            {
                Extract(archive, archive.GetEntries(directory), [.. folders, entry.Name], found, unreadable);
                continue;
            }

            if (entry is not StuffItArchiveFile file)
            {
                continue;
            }

            var (type, creator) = file switch
            {
                StuffItArchiveFileV1 v1 => (v1.EntryHeaderV1.Type, v1.EntryHeaderV1.Creator),
                StuffItArchiveFileV5 v5 => (v5.Header2.Type, v5.Header2.Creator),
                _ => ((string?)null, (string?)null),
            };

            var data = new MemoryStream((int)Math.Min(file.DataForkUncompressedLength, int.MaxValue));
            try
            {
                archive.ReadDecompressedDataFork(file, data);
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException or EndOfStreamException or IndexOutOfRangeException or ArgumentException)
            {
                unreadable(new MacFile(folders, entry.Name, type, creator, []), $"Its data fork could not be decompressed: {e.Message}");
                continue;
            }

            found(new MacFile(folders, entry.Name, type, creator, data.ToArray()));
        }
    }

    private static string FourCharacterCode(uint code)
    {
        Span<byte> bytes = stackalloc byte[sizeof(uint)];
        BinaryPrimitives.WriteUInt32BigEndian(bytes, code);
        return MacRoman.GetString(bytes);
    }
}
