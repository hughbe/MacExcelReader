using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using MacExcelReader.Charts;
using MacExcelReader.Cli;

namespace MacExcelReader.Tests;

/// <summary>
/// Tests of <c>macexcel convert</c> on the files Mac documents arrive in: MacBinary, BinHex and AppleSingle files,
/// disk images and StuffIt archives. The disks and archives are built here; the single-file wrappers in
/// Data/Containers were made from CLOCK.WS with macOS's macbinary, binhex and applesingle commands.
/// </summary>
public sealed class CliContainerTests : IDisposable
{
    private const int FloppyK = 400;

    private readonly string _folder = Directory.CreateTempSubdirectory("macexcel-").FullName;

    public CliContainerTests() => Directory.CreateDirectory(Input);

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    private string Input => Path.Combine(_folder, "in");

    private string Output => Path.Combine(_folder, "out");

    private static byte[] Sample(string name) => File.ReadAllBytes(TestData.SamplePath(name));

    private static MfsFile Sheet(string name) => new(name, ExcelDocument.WorksheetFinderType, ExcelDocument.FinderCreator, Sample("Excel 1.00/CLOCK.WS"), []);

    private static MfsFile MacroSheet(string name) => new(name, ExcelDocument.MacroSheetFinderType, ExcelDocument.FinderCreator, Sample("Excel 1.00/CLOCK.MS"), []);

    private static MfsFile Chart(string name) => new(name, ChartDocument.FinderType, ExcelDocument.FinderCreator, Sample("Excel 1.00/CLOCK.CH"), []);

    private static MfsFile Text(string name) => new(name, "TEXT", "ttxt", "Not a sheet."u8.ToArray(), []);

    private string Write(string name, byte[] data)
    {
        string path = Path.Combine(Input, name);
        File.WriteAllBytes(path, data);
        return path;
    }

    private static (int ExitCode, string Output) Run(params string[] args)
    {
        var output = new StringWriter();
        int exitCode = MacExcelCommand.Run(args, output, new StringWriter());
        return (exitCode, output.ToString());
    }

    private List<string> Workbooks() => Directory.EnumerateFiles(Output, "*", SearchOption.AllDirectories)
        .Select(path => Path.GetRelativePath(Output, path).Replace(Path.DirectorySeparatorChar, '/'))
        .Order(StringComparer.Ordinal)
        .ToList();

    [Theory]
    [InlineData("Clock.bin", "Clock Sheet.xlsx")]
    [InlineData("Clock.hqx", "Clock ƒ.xlsx")]
    [InlineData("Clock.as", "Clock ƒ.xlsx")]
    public void Convert_MacFile_WritesItsDocumentUnderItsMacName(string file, string workbook)
    {
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Data", "Containers", file), Path.Combine(Input, file));

        var (exitCode, output) = Run("convert", Path.Combine(Input, file), "-o", Output);

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.Equal([workbook], Workbooks());
        Assert.Contains($"{file} -> ", output);
    }

    [Fact]
    public void Convert_DiskImage_WritesItsDocumentsInAFolderNamedForIt()
    {
        byte[] disk = MfsImage.Write("Clocks", [Sheet("CLOCK.WS"), MacroSheet("Clock Macros"), Chart("Clock Chart"), Text("Read Me")], FloppyK);
        Write("Clocks.dsk", disk);
        Write("Clocks Copy.image", DiskCopy("Clocks", disk));

        var (exitCode, output) = Run("convert", Input, "-o", Output);

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.Equal(
            [
                "Clocks Copy/CLOCK.WS.xlsx", "Clocks Copy/Clock Chart.xlsx", "Clocks Copy/Clock Macros.xlsm",
                "Clocks/CLOCK.WS.xlsx", "Clocks/Clock Chart.xlsx", "Clocks/Clock Macros.xlsm",
            ],
            Workbooks());
        Assert.Contains("Clocks.dsk/CLOCK.WS -> ", output);
        Assert.DoesNotContain("Skipped", output);
    }

    [Fact]
    public void Convert_DocumentWithControlCharactersInItsName_IsConverted()
    {
        // HFS and MFS names are a length and that many bytes, so a name can start with a NUL, as one on Apple's System 3.1.1
        // disk does.
        Write("Clocks.dsk", MfsImage.Write("Clocks", [Sheet("\0\u0001Clock")], FloppyK));

        var (exitCode, _) = Run("convert", Input, "-o", Output);

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.Equal(["Clocks/__Clock.xlsx"], Workbooks());
    }

    [Fact]
    public void Convert_DiskImageWithoutOutput_WritesBesideIt()
    {
        string disk = Write("Clocks.dsk", MfsImage.Write("Clocks", [Sheet("CLOCK.WS")], FloppyK));

        var (exitCode, _) = Run("convert", disk);

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.True(File.Exists(Path.Combine(Input, "Clocks", "CLOCK.WS.xlsx")));
    }

    [Fact]
    public void Convert_AttachCharts_FindsTheSheetOnTheSameDisk()
    {
        Write("Clocks.dsk", MfsImage.Write("Clocks", [Sheet("CLOCK.WS"), Chart("CLOCK.CH")], FloppyK));

        var (exitCode, output) = Run("convert", Input, "-o", Output, "--attach-charts");

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.Equal(["Clocks/CLOCK.WS.xlsx"], Workbooks());
        Assert.Contains("1 chart into their sheets' workbooks", output);
    }

    [Fact]
    public void Convert_StuffItArchive_KeepsItsFoldersAndMakesNamesSafe()
    {
        byte[] archive = StuffIt(
            ("Q1/Q2", ExcelDocument.WorksheetFinderType, Sample("Excel 1.00/CLOCK.WS")),
            ("Macros", null, null),
            ("Clock Macros", ExcelDocument.MacroSheetFinderType, Sample("Excel 1.00/CLOCK.MS")),
            (null, null, null),
            ("Read Me", "TEXT", "Not a sheet."u8.ToArray()));
        Write("Clocks.sit", archive);

        var (exitCode, output) = Run("convert", Input, "-o", Output);

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.Equal(["Clocks/Macros/Clock Macros.xlsm", "Clocks/Q1_Q2.xlsx"], Workbooks());
        Assert.Contains("Clocks.sit/Macros/Clock Macros -> ", output);
    }

    [Fact]
    public void Convert_DiskImageInAnArchive_IsOpenedToo()
    {
        byte[] disk = DiskCopy("Clocks", MfsImage.Write("Clocks", [Sheet("CLOCK.WS")], FloppyK));
        Write("Disks.sit", StuffIt(("Clocks.image", "dImg", disk)));

        var (exitCode, output) = Run("convert", Input, "-o", Output);

        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.Equal(["Disks/Clocks/CLOCK.WS.xlsx"], Workbooks());
        Assert.Contains("Disks.sit/Clocks.image/CLOCK.WS -> ", output);
    }

    [Fact]
    public void Convert_ContainerWithoutDocuments_IsReportedWhenNamedAndSkippedWhenFound()
    {
        string disk = Write("Text.dsk", MfsImage.Write("Text", [Text("Read Me")], FloppyK));

        var (exitCode, output) = Run("convert", disk, "-o", Output);
        Assert.Equal(MacExcelCommand.SomeFailed, exitCode);
        Assert.Contains("It is a MFS disk image that holds no Excel 1.x documents.", output);

        (exitCode, output) = Run("convert", Input, "-o", Output);
        Assert.Equal(MacExcelCommand.Success, exitCode);
        Assert.Contains("Skipped 1 file that is not an Excel 1.x document.", output);
    }

    [Fact]
    public void Convert_FileWithExcelsFinderTypeThatIsNotADocument_IsReported()
    {
        var damaged = new MfsFile("Damaged", ExcelDocument.WorksheetFinderType, ExcelDocument.FinderCreator, "Not a sheet."u8.ToArray(), []);
        Write("Clocks.dsk", MfsImage.Write("Clocks", [damaged, Sheet("CLOCK.WS")], FloppyK));

        var (exitCode, output) = Run("convert", Input, "-o", Output);

        Assert.Equal(MacExcelCommand.SomeFailed, exitCode);
        Assert.Equal(["Clocks/CLOCK.WS.xlsx"], Workbooks());
        Assert.Contains("Clocks.dsk/Damaged: not converted. Its Finder type is XLBN, Excel's, but it is not an Excel 1.x document.", output);
    }

    [Fact]
    public void Convert_DamagedDiskImage_IsReported()
    {
        // The volume's information is kept and its file directory, which starts in the fifth sector, is cut short.
        byte[] disk = MfsImage.Write("Clocks", [Sheet("CLOCK.WS")], FloppyK);
        string path = Write("Clocks.dsk", disk[..(4 * 512 + 16)]);

        var (exitCode, output) = Run("convert", path, "-o", Output);

        Assert.Equal(MacExcelCommand.SomeFailed, exitCode);
        Assert.Contains("Clocks.dsk: not converted. It is a MFS disk image that could not be read", output);
    }

    [Fact]
    public void Convert_AppleDoubleFile_NamesTheFileItBelongsTo()
    {
        // An AppleDouble file of the Finder information alone, as macOS writes beside a file on a disk without forks.
        var appleDouble = new byte[0x26 + 32];
        BinaryPrimitives.WriteUInt32BigEndian(appleDouble, 0x00051607);
        BinaryPrimitives.WriteUInt32BigEndian(appleDouble.AsSpan(4), 0x00020000);
        BinaryPrimitives.WriteUInt16BigEndian(appleDouble.AsSpan(24), 1);
        BinaryPrimitives.WriteUInt32BigEndian(appleDouble.AsSpan(26), 9);
        BinaryPrimitives.WriteUInt32BigEndian(appleDouble.AsSpan(30), 0x26);
        BinaryPrimitives.WriteUInt32BigEndian(appleDouble.AsSpan(34), 32);
        "XLBNXCEL"u8.CopyTo(appleDouble.AsSpan(0x26));
        string path = Write("Clock.appledouble", appleDouble);

        var (exitCode, output) = Run("convert", path, "-o", Output);

        Assert.Equal(MacExcelCommand.SomeFailed, exitCode);
        Assert.Contains("It is an AppleDouble file", output);
        Assert.Contains("Convert the file it belongs to.", output);
    }

    // A Disk Copy 4.2 image of a disk: an 84-byte header with the disk's name and checksum, then the disk.
    private static byte[] DiskCopy(string name, byte[] disk)
    {
        const int HeaderSize = 84;
        var image = new byte[HeaderSize + disk.Length];
        image[0] = (byte)name.Length;
        Encoding.ASCII.GetBytes(name).CopyTo(image, 1);
        BinaryPrimitives.WriteUInt32BigEndian(image.AsSpan(64), (uint)disk.Length);
        uint checksum = 0;
        for (int i = 0; i < disk.Length; i += 2)
        {
            checksum += BinaryPrimitives.ReadUInt16BigEndian(disk.AsSpan(i));
            checksum = checksum >> 1 | checksum << 31;
        }

        BinaryPrimitives.WriteUInt32BigEndian(image.AsSpan(72), checksum);
        image[80] = 0; // A 400K GCR disk.
        image[81] = 0x02; // A Mac 400K format.
        BinaryPrimitives.WriteUInt16BigEndian(image.AsSpan(82), 0x0100);
        disk.CopyTo(image, HeaderSize);
        return image;
    }

    // A classic StuffIt archive with the forks stored uncompressed. An entry with no data starts a folder of that name,
    // and one with no name ends the folder.
    private static byte[] StuffIt(params (string? Name, string? Type, byte[]? Data)[] entries)
    {
        const int ArchiveHeaderSize = 22, EntryHeaderSize = 112;
        const byte Stored = 0, FolderStart = 32, FolderEnd = 33;
        var archive = new MemoryStream();
        archive.Write(new byte[ArchiveHeaderSize]);
        int rootEntries = 0, depth = 0;
        foreach (var (name, type, data) in entries)
        {
            var header = new byte[EntryHeaderSize];
            byte method = name is null ? FolderEnd : data is null ? FolderStart : Stored;
            header[0] = header[1] = method;
            if (name is not null)
            {
                header[2] = (byte)name.Length;
                Encoding.ASCII.GetBytes(name).CopyTo(header, 3);
            }

            if (data is not null)
            {
                Encoding.ASCII.GetBytes(type!).CopyTo(header, 66);
                Encoding.ASCII.GetBytes(ExcelDocument.FinderCreator).CopyTo(header, 70);
                BinaryPrimitives.WriteUInt32BigEndian(header.AsSpan(88), (uint)data.Length);
                BinaryPrimitives.WriteUInt32BigEndian(header.AsSpan(96), (uint)data.Length);
            }

            if (depth == 0 && name is not null)
            {
                rootEntries++;
            }

            depth += method switch { FolderStart => 1, FolderEnd => -1, _ => 0 };
            archive.Write(header);
            archive.Write(data ?? []);
        }

        byte[] bytes = archive.ToArray();
        "SIT!"u8.CopyTo(bytes);
        BinaryPrimitives.WriteUInt16BigEndian(bytes.AsSpan(4), (ushort)rootEntries);
        BinaryPrimitives.WriteUInt32BigEndian(bytes.AsSpan(6), (uint)bytes.Length);
        "rLau"u8.CopyTo(bytes.AsSpan(10));
        bytes[14] = 2;
        return bytes;
    }
}
