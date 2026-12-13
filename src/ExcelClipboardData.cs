using System.Buffers;
using System.Buffers.Binary;

namespace MacExcelReader;

/// <summary>
/// What Excel puts on the Mac's clipboard (the desk scrap) for copied cells when it converts its own clipboard, on
/// switching to another program, closing the copy's window or quitting (docs/Clipboard.md): the cells as displayed
/// (<c>TEXT</c>), their values unformatted (<c>VALU</c>, Excel's own type) and, from Excel 1.5, where they came from
/// (<c>LINK</c>). Made by <see cref="ExcelDocument.CopyToClipboard"/>, read back by <see cref="ExcelDocument.Paste"/>.
/// </summary>
public sealed class ExcelClipboardData
{
    /// <summary>The scrap type of the cells as displayed: <c>TEXT</c>.</summary>
    public const uint TextType = 0x54455854;

    /// <summary>The scrap type of the cells' unformatted values, which only Excel reads: <c>VALU</c>.</summary>
    public const uint ValuesType = 0x56414C55;

    /// <summary>The scrap type of the copied cells' source, from Excel 1.5: <c>LINK</c>.</summary>
    public const uint LinkType = 0x4C494E4B;

    /// <summary>Creates clipboard data from the bytes of each scrap type, null where the scrap has none.</summary>
    public ExcelClipboardData(byte[]? text, byte[]? values = null, byte[]? link = null)
    {
        Text = text;
        Values = values;
        Link = link;
    }

    /// <summary>
    /// Gets the <c>TEXT</c> entry: each cell as Excel displays it in its column, in Mac OS Roman, a tab between the
    /// cells of a row and a carriage return after every row; or, with formulas shown, what each cell shows then.
    /// </summary>
    public byte[]? Text { get; }

    /// <summary>
    /// Gets the <c>VALU</c> entry, laid out as <see cref="Text"/>: each number in General with room for 21 characters,
    /// every other cell as displayed. Null when the window shows formulas, where Excel writes only <c>TEXT</c>.
    /// </summary>
    public byte[]? Values { get; }

    /// <summary>
    /// Gets the <c>LINK</c> entry Excel 1.5 writes for other programs' Paste Link: <c>Excel!</c>, the document's name
    /// as its window shows it, <c>!</c> and the copied area in R1C1 style, such as
    /// <c>Excel!Test:Budget!R1C1:R8C3</c>.
    /// </summary>
    public byte[]? Link { get; }

    /// <summary>
    /// Writes the data as the desk scrap holds it: each entry its type, its length and its bytes, padded to an even
    /// length, <c>TEXT</c> first, then <c>VALU</c> and <c>LINK</c>.
    /// </summary>
    public byte[] ToScrap()
    {
        var output = new ArrayBufferWriter<byte>();
        Write(output, TextType, Text);
        Write(output, ValuesType, Values);
        Write(output, LinkType, Link);
        return output.WrittenSpan.ToArray();

        static void Write(ArrayBufferWriter<byte> output, uint type, byte[]? data)
        {
            if (data is null)
            {
                return;
            }

            var span = output.GetSpan(8 + data.Length + 1);
            BinaryPrimitives.WriteUInt32BigEndian(span, type);
            BinaryPrimitives.WriteInt32BigEndian(span[4..], data.Length);
            data.CopyTo(span[8..]);
            int length = 8 + data.Length;
            if ((data.Length & 1) != 0)
            {
                span[length++] = 0;
            }

            output.Advance(length);
        }
    }

    /// <summary>
    /// Reads the desk scrap's entries (type, length, bytes padded to even), keeping <c>TEXT</c>, <c>VALU</c> and
    /// <c>LINK</c> and skipping any other type, such as <c>PICT</c>.
    /// </summary>
    /// <exception cref="FormatException">An entry runs past the end of the scrap.</exception>
    public static ExcelClipboardData FromScrap(ReadOnlySpan<byte> scrap)
    {
        byte[]? text = null, values = null, link = null;
        while (scrap.Length >= 8)
        {
            uint type = BinaryPrimitives.ReadUInt32BigEndian(scrap);
            int length = BinaryPrimitives.ReadInt32BigEndian(scrap[4..]);
            if (length < 0 || length > scrap.Length - 8)
            {
                throw new FormatException("A scrap entry runs past the end of the scrap.");
            }

            var data = scrap.Slice(8, length);
            switch (type)
            {
                case TextType:
                    text = data.ToArray();
                    break;
                case ValuesType:
                    values = data.ToArray();
                    break;
                case LinkType:
                    link = data.ToArray();
                    break;
            }

            scrap = scrap[Math.Min(scrap.Length, 8 + length + (length & 1))..];
        }

        return new ExcelClipboardData(text, values, link);
    }
}

/// <summary>What <see cref="ExcelDocument.Paste"/> and <see cref="ExcelDocument.PasteText"/> did.</summary>
public enum ExcelPasteResult
{
    /// <summary>
    /// Nothing was pasted: the document is protected, the clipboard holds no text, or the text would run off the sheet.
    /// </summary>
    NotPasted,

    /// <summary>The text filled the selection, which had its shape or took it.</summary>
    Pasted,

    /// <summary>
    /// The selection's size did not match the text's, and the text was pasted into the selection as it was, as OK on
    /// Excel's "Selection size doesn't match clipboard" alert does.
    /// </summary>
    SizeMismatch,
}
