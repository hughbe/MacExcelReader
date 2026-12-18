using System.Buffers.Binary;

namespace MacExcelReader.Tests;

// The formulas of a BIFF2 file, as Excel 2.2 saves an Excel 1.x sheet: each FORMULA record's tokens by cell, and each
// ARRAY record's shared expression by the first cell of its range. Excel 1.x and BIFF2 tokens share their codes and
// classes (docs/Biff2.md §6); BIFF2's operands are smaller than BIFF8's.
internal sealed class Biff2File
{
    private const int RecordFormula = 0x0006, RecordArray = 0x0021;

    public Dictionary<(int Row, int Column), byte[]> Formulas { get; } = [];

    public Dictionary<(int Row, int Column), byte[]> ArrayFormulas { get; } = [];

    // Every record of a BIFF2 file, in order: a chart's records keep BIFF8's numbers ([MS-XLS] 2.3).
    public static List<(int Number, byte[] Data)> Records(byte[] file)
    {
        var records = new List<(int, byte[])>();
        for (int position = 0; position + 4 <= file.Length;)
        {
            int length = BinaryPrimitives.ReadUInt16LittleEndian(file.AsSpan(position + 2));
            records.Add((BinaryPrimitives.ReadUInt16LittleEndian(file.AsSpan(position)), file.AsSpan(position + 4, length).ToArray()));
            position += 4 + length;
        }

        return records;
    }

    public static Biff2File Read(byte[] file)
    {
        var result = new Biff2File();
        int position = 0;
        while (position + 4 <= file.Length)
        {
            int number = BinaryPrimitives.ReadUInt16LittleEndian(file.AsSpan(position));
            int length = BinaryPrimitives.ReadUInt16LittleEndian(file.AsSpan(position + 2));
            var data = file.AsSpan(position + 4, length);
            switch (number)
            {
                case RecordFormula:
                    // Row, column, three attribute bytes, the result, a flags byte, then the token count.
                    result.Formulas[(BinaryPrimitives.ReadUInt16LittleEndian(data), BinaryPrimitives.ReadUInt16LittleEndian(data[2..]))]
                        = data.Slice(17, data[16]).ToArray();
                    break;
                case RecordArray:
                    // First and last row, first and last column, a flags byte, then the token count.
                    result.ArrayFormulas[(BinaryPrimitives.ReadUInt16LittleEndian(data), data[4])] = data.Slice(8, data[7]).ToArray();
                    break;
            }

            position += 4 + length;
        }

        return result;
    }

    // The class of each reference, area, name and array constant, in order: bits 6-5 of the token. BIFF2 tokens
    // are sized as Excel 1.x's, with one-byte function numbers and columns.
    public static List<(int Token, int Class)> OperandClasses(byte[] tokens)
    {
        var classes = new List<(int, int)>();
        int p = 0;
        while (p < tokens.Length)
        {
            byte code = tokens[p];
            int baseCode = code >= 0x20 ? (code & 0x1F) | 0x20 : code;
            if (baseCode is 0x20 or 0x23 or 0x24 or 0x25 or 0x2A or 0x2B)
            {
                classes.Add((baseCode, code >> 5 & 3));
            }

            p += baseCode switch
            {
                >= 0x03 and <= 0x16 => 1,
                0x01 or 0x02 => 4,
                0x17 => 2 + tokens[p + 1],
                0x19 => tokens[p + 1] == 0x04 ? 3 + tokens[p + 2] + 1 : 3,
                0x1A => 8,
                0x1B => 4,
                0x1C or 0x1D => 2,
                0x1E => 3,
                0x1F => 9,
                0x20 => 7,
                0x21 => 2,
                0x22 or 0x38 => 3,
                0x23 => 8,
                0x24 or 0x2A => 4,
                0x25 or 0x2B => 7,
                0x26 or 0x27 or 0x28 => 5,
                0x29 or 0x2E or 0x2F => 2,
                _ => throw new Xunit.Sdk.XunitException($"Unknown BIFF2 token {code:X2} at {p}"),
            };
        }

        return classes;
    }
}
