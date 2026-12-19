using System.Buffers.Binary;
using HfsReader;

/// <summary>
/// Reads the files off an HFS floppy image, as Excel 1.01 to 1.06 shipped on, with HfsReader: each file's path from the
/// volume's root (folders joined with ':'), Finder type and creator, and both forks. Enough for `excel-test run` to
/// lift Excel and a System Folder off a release's own disk.
/// </summary>
static class HfsImage
{
    private const ushort Signature = 0x4244;

    public static bool IsHfs(byte[] image) =>
        image.Length >= 1026 && BinaryPrimitives.ReadUInt16BigEndian(image.AsSpan(1024)) == Signature;

    public static List<(string Path, MfsFile File)> Read(byte[] image)
    {
        if (!IsHfs(image))
        {
            throw new InvalidDataException("Not an HFS disk image.");
        }

        // RootContents gives the root folder, named for the volume; paths start inside it.
        var files = new List<(string Path, MfsFile File)>();
        foreach (var volume in new HfsDisk(new MemoryStream(image, writable: false)).Volumes)
        {
            foreach (var root in volume.RootContents().OfType<HfsDirectory>())
            {
                foreach (var node in volume.ContentsOfDirectory(root))
                {
                    Walk(volume, node, null, files);
                }
            }
        }

        return files;
    }

    private static void Walk(HfsVolume volume, HfsNode node, string? folder, List<(string Path, MfsFile File)> files)
    {
        string path = folder is null ? node.Name : folder + ":" + node.Name;
        switch (node)
        {
            case HfsFile file:
                var information = file.FileRecord.FileInformation;
                files.Add((path, new MfsFile(file.Name, FourCharacterCode(information.FileType), FourCharacterCode(information.Creator),
                    volume.GetDataForkData(file), volume.GetResourceForkData(file))));
                break;
            case HfsDirectory directory:
                foreach (var child in volume.ContentsOfDirectory(directory))
                {
                    Walk(volume, child, path, files);
                }

                break;
        }
    }

    private static string FourCharacterCode(uint code)
    {
        Span<byte> bytes = stackalloc byte[sizeof(uint)];
        BinaryPrimitives.WriteUInt32BigEndian(bytes, code);
        return MacRoman.GetString(bytes);
    }
}
