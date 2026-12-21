using System.Buffers.Binary;
using MacExcelReader;
using Xunit;

namespace MacExcelReader.Tests;

public class LanguageTests
{
    [Fact]
    public void FromResources_ReadsTheFrench101sTables()
    {
        // The French 1.01's resources, as its application has them (spec §7, §11, §15): reading them gives back the
        // built-in French language.
        var french = ExcelLanguage.French;
        var read = ExcelLanguage.FromResources(FrenchResources());
        Assert.Equal(Enumerable.Range(0, 208).Select(french.FunctionName), Enumerable.Range(0, 208).Select(read.FunctionName));
        Assert.Equal(french.ErrorTexts, read.ErrorTexts);
        Assert.Equal(
            (french.General, french.YearLetter, french.DayLetter, french.RowLetter, french.ColumnLetter),
            (read.General, read.YearLetter, read.DayLetter, read.RowLetter, read.ColumnLetter));
        Assert.Equal((french.ArrayColumnSeparator, french.ArrayRowSeparator), (read.ArrayColumnSeparator, read.ArrayRowSeparator));
        Assert.Equal(french.BuiltInNames, read.BuiltInNames);
        Assert.Equal(french.HeaderCodes, read.HeaderCodes);
        Assert.Equal(french.BuiltInFormats.Select(f => (Hex(f.Descriptor), Hex(f.Body))), read.BuiltInFormats.Select(f => (Hex(f.Descriptor), Hex(f.Body))));
    }

    [Fact]
    public void FromResources_LeavesEnglishWhatTheForkLacks()
    {
        var read = ExcelLanguage.FromResources(Fork([("STR#", 259, StringList("#A", "#B", "#C", "#D", "#E", "#F", "#G"))]));
        Assert.Equal(["#A", "#B", "#C", "#D", "#E", "#F", "#G"], read.ErrorTexts);
        Assert.Equal("SUM", read.FunctionName(4));
        Assert.Equal("General", read.General);
        Assert.Equal(ExcelLanguage.English.BuiltInNames, read.BuiltInNames);
    }

    [Theory]
    [InlineData("=SOMME(1,2)", "=SUM(1,2)")]
    [InlineData("=SI(VRAI,1,FAUX)", "=IF(TRUE,1,FALSE)")]
    [InlineData("=#VALEUR!", "=#VALUE!")]
    [InlineData("={1.2;3.4}", "={1.2;3.4}")]
    [InlineData("={1.5.2;3.4.4}", "={1.5,2;3.4,4}")]
    [InlineData("=CHERCHEV(1,$A$1:$B$2,2)", "=VLOOKUP(1,$A$1:$B$2,2)")]
    public void Parse_InFrench_IsTheEnglishFormula(string french, string english)
    {
        // A full stop separates array columns in French, and a number between braces takes at most one point
        // (docs/ExcelBugs.md: Excel itself counts every point as a separator).
        var sheet = ExcelDocument.CreateWorksheet(ExcelLanguage.French);
        var formula = ExcelFormula.Parse(french, sheet, ExcelVersion.Excel101);
        Assert.Equal(english, formula.ToText(sheet, ExcelLanguage.English));
        Assert.Equal(french, formula.ToText(sheet, ExcelLanguage.French));
        Assert.Equal(formula.Expression.ToArray(), ExcelFormula.Parse(english, sheet, ExcelVersion.Excel101, language: ExcelLanguage.English).Expression.ToArray());
    }

    [Theory]
    [InlineData("=SOMME(1;2)")]
    [InlineData("={1,2;3,4}")]
    [InlineData("=#VALUE!")]
    public void Parse_InFrench_RefusesTheEnglishPunctuationAndErrors(string text)
        => Assert.Throws<ExcelFormulaSyntaxException>(() => ExcelFormula.Parse(text, ExcelDocument.CreateWorksheet(ExcelLanguage.French), ExcelVersion.Excel101));

    [Fact]
    public void CreateWorksheet_InFrench_HasTheFrenchBuiltInNames()
        => Assert.Equal(
            ["Base_de_données", "Critères", "Enregistrement", "Impression_des_titres", "Zone_d_impression"],
            ExcelDocument.CreateWorksheet(ExcelLanguage.French).Names.Select(n => n.Name));

    private static string Hex(byte[] bytes) => Convert.ToHexString(bytes);

    // The French 1.01's STR# 257, 259, 261 and 256, STR 484 and FRMT 256, made from the built-in French language.
    private static byte[] FrenchResources()
    {
        var french = ExcelLanguage.French;
        // STR# 257 lists TRUE and FALSE (functions 34 and 35) first, then the other functions in order.
        // Numbers Excel 1.01 has no name for (Excel 1.5's) are left empty, as unused slots are in the resource.
        var names = new List<string> { french.FunctionName(34) ?? "", french.FunctionName(35) ?? "" };
        names.AddRange(Enumerable.Range(0, 208).Where(n => n is not (34 or 35)).Select(n => french.FunctionName(n) ?? ""));
        var strings = Enumerable.Repeat("?", 125).ToArray();
        string[] builtIn = [french.DatabaseName, french.CriteriaName, french.PrintAreaName, french.PrintTitlesName, french.RecorderName];
        builtIn.CopyTo(strings, 29);
        strings[115] = "LClc";
        strings[118] = "&" + french.HeaderCodes;
        strings[120] = "[]{}.;";
        return Fork([
            ("STR#", 256, StringList(strings)),
            ("STR#", 257, StringList([.. names])),
            ("STR#", 259, StringList([.. french.ErrorTexts])),
            ("STR#", 261, StringList("Standard", "AM/PM", "A/P", "XXX")),
            ("STR ", 484, PascalString(";#0.%,:/ -+()/\\*amjhmsE/\"")),
            ("FRMT", 256, Formats(french.BuiltInFormats)),
        ]);
    }

    // FRMT: the bodies' total size, the count, the bodies, then each format's body length and descriptor, padded to
    // an even length.
    private static byte[] Formats(IReadOnlyList<ExcelNumberFormat> formats)
    {
        var bytes = new List<byte>();
        int size = formats.Sum(f => f.Body.Length);
        bytes.Add((byte)(size >> 8));
        bytes.Add((byte)size);
        bytes.Add((byte)formats.Count);
        foreach (var format in formats)
        {
            bytes.AddRange(format.Body);
        }

        foreach (var format in formats)
        {
            bytes.Add((byte)format.Body.Length);
            bytes.AddRange(format.Descriptor);
        }

        if (bytes.Count % 2 != 0)
        {
            bytes.Add(0);
        }

        return [.. bytes];
    }

    private static byte[] StringList(params string[] items)
    {
        var bytes = new List<byte> { (byte)(items.Length >> 8), (byte)items.Length };
        foreach (string item in items)
        {
            bytes.AddRange(PascalString(item));
        }

        return [.. bytes];
    }

    private static byte[] PascalString(string text)
    {
        var bytes = System.Text.Encoding.Latin1.GetBytes(text.Replace('é', '\u008E').Replace('è', '\u008F'));
        return [(byte)bytes.Length, .. bytes];
    }

    // A resource fork holding the resources given: the header, the data (each a length and its bytes), and a map with
    // one type entry per type and one reference per resource.
    [Fact]
    public void FromResources_ReadsASystemsInternationalSettings()
    {
        // The second French System of `Intl Probe 2`: its INTL 0 and 1 as a System file's fork holds them.
        var bytes = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Data", "Intl System 2"));
        var system = ExcelInternational.FromResources(Fork([("INTL", 0, bytes[..32]), ("INTL", 1, bytes[32..])]));
        Assert.Equal(system, ExcelInternational.FromIntl(bytes.AsSpan(0, 32), bytes.AsSpan(32)));
        Assert.Equal((',', ' ', ';', '/', '.'), (system.DecimalSeparator, system.ThousandsSeparator, system.ListSeparator, system.DateSeparator, system.TimeSeparator));
        Assert.Equal(" F", system.CurrencySymbol);
        Assert.Equal(ExcelCurrencyFormat.LeadingZero | ExcelCurrencyFormat.TrailingZeros | ExcelCurrencyFormat.MinusSign, system.CurrencyFormat);
        Assert.Equal(ExcelDateOrder.DayMonthYear, system.DateOrder);
        Assert.Equal("juin", system.MonthNames[5]);
        Assert.Equal("mardi", system.DayNames[2]);
        Assert.Equal(1, system.Country);

        // A fork without them gives the American settings.
        Assert.Equal(ExcelInternational.UnitedStates, ExcelInternational.FromResources(Fork([("STR#", 259, StringList("#A"))])));
    }

    [Theory]
    [InlineData(0, ExcelVersion.Excel101, ',')]
    [InlineData(1, ExcelVersion.Excel101, ';')]
    [InlineData(14, ExcelVersion.Excel101, ';')]
    [InlineData(14, ExcelVersion.Excel103, ',')]
    [InlineData(2, ExcelVersion.Excel103, ';')]
    [InlineData(2, ExcelVersion.Excel104, ',')]
    [InlineData(15, ExcelVersion.Excel150, ',')]
    [InlineData(1, ExcelVersion.Excel100, ',')]
    public void WithSystem_KeepsTheCommaWhereTheReleaseForcesIt(byte country, ExcelVersion version, char separator)
    {
        // Excel 1.01 forces a comma between arguments in the United States, 1.03 in Japan and French Canada too, 1.04 in
        // Britain and Australia too; elsewhere the System's list separator (spec §15.4). Excel 1.00 reads no settings.
        var system = ExcelInternational.UnitedStates with { ListSeparator = ';', DecimalSeparator = ',', Country = country };
        var language = ExcelLanguage.English.WithSystem(system, version);
        Assert.Equal(separator, language.ListSeparator);
        Assert.Equal(version == ExcelVersion.Excel100 ? '.' : ',', language.International.DecimalSeparator);
    }

    [Fact]
    public void WithSystem_ReadsAndWritesFormulasAndFormatsInTheSystemsCharacters()
    {
        var system = ExcelInternational.UnitedStates with
        {
            DecimalSeparator = ',', ThousandsSeparator = ' ', ListSeparator = ';', CurrencySymbol = " F", Country = 1,
            CurrencyFormat = ExcelCurrencyFormat.LeadingZero | ExcelCurrencyFormat.MinusSign,
        };
        var language = ExcelLanguage.French.WithSystem(system, ExcelVersion.Excel101);
        var sheet = ExcelDocument.CreateWorksheet(language);
        Assert.Equal((byte)1, sheet.SystemCode);

        var formula = ExcelFormula.Parse("=SOMME(1,5;2)", sheet, ExcelVersion.Excel101, language: language);
        Assert.Equal("=SOMME(1,5;2)", formula.ToText(sheet, language));
        Assert.Equal("=SOMME(1.5,2)", formula.ToText(sheet, ExcelLanguage.French));

        var format = ExcelNumberFormat.Parse("# ##0,00 F", ExcelVersion.Excel101, language);
        Assert.Equal(ExcelNumberFormat.Parse("#,##0.00 $", ExcelVersion.Excel101, ExcelLanguage.French).Body.ToArray(), format.Body.ToArray());
        Assert.Equal("1 234,50 F", format.Format(1234.5, language));
        Assert.Equal("# ##0,00 F", format.ToText(ExcelVersion.Excel101, language));
    }

    private static byte[] Fork(IReadOnlyList<(string Type, short Id, byte[] Data)> resources)
    {
        const int DataOffset = 256, MapHeader = 28;
        var types = resources.GroupBy(r => r.Type).ToArray();
        int dataLength = resources.Sum(r => 4 + r.Data.Length);
        int mapOffset = DataOffset + dataLength;
        int typeList = 2 + 8 * types.Length;
        int mapLength = MapHeader + typeList + 12 * resources.Count;
        var fork = new byte[mapOffset + mapLength];
        BinaryPrimitives.WriteInt32BigEndian(fork, DataOffset);
        BinaryPrimitives.WriteInt32BigEndian(fork.AsSpan(4), mapOffset);
        BinaryPrimitives.WriteInt32BigEndian(fork.AsSpan(8), dataLength);
        BinaryPrimitives.WriteInt32BigEndian(fork.AsSpan(12), mapLength);
        BinaryPrimitives.WriteUInt16BigEndian(fork.AsSpan(mapOffset + 24), MapHeader);
        BinaryPrimitives.WriteUInt16BigEndian(fork.AsSpan(mapOffset + 26), (ushort)mapLength);
        int list = mapOffset + MapHeader;
        BinaryPrimitives.WriteUInt16BigEndian(fork.AsSpan(list), (ushort)(types.Length - 1));
        int data = 0, reference = typeList;
        for (int t = 0; t < types.Length; t++)
        {
            int entry = list + 2 + 8 * t;
            System.Text.Encoding.ASCII.GetBytes(types[t].Key).CopyTo(fork, entry);
            BinaryPrimitives.WriteUInt16BigEndian(fork.AsSpan(entry + 4), (ushort)(types[t].Count() - 1));
            BinaryPrimitives.WriteUInt16BigEndian(fork.AsSpan(entry + 6), (ushort)reference);
            foreach (var (_, id, bytes) in types[t])
            {
                int at = list + reference;
                BinaryPrimitives.WriteInt16BigEndian(fork.AsSpan(at), id);
                BinaryPrimitives.WriteInt16BigEndian(fork.AsSpan(at + 2), -1);
                BinaryPrimitives.WriteInt32BigEndian(fork.AsSpan(at + 4), data);
                BinaryPrimitives.WriteInt32BigEndian(fork.AsSpan(DataOffset + data), bytes.Length);
                bytes.CopyTo(fork, DataOffset + data + 4);
                data += 4 + bytes.Length;
                reference += 12;
            }
        }

        return fork;
    }

    [Fact]
    public void FromResources_RefusesListsOfTheWrongLength()
    {
        Assert.Throws<ExcelFormatException>(() => ExcelLanguage.FromResources(Fork([("STR#", 259, StringList("#A", "#B", "#C"))])));
        Assert.Throws<ExcelFormatException>(() => ExcelLanguage.FromResources(Fork([("FRMT", 256, [0, 1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0])])));

        // Functions past the end of a short list keep their English names.
        var language = ExcelLanguage.FromResources(Fork([("STR#", 257, StringList("VRAI", "FAUX", "NB"))]));
        Assert.Equal(("VRAI", "FAUX", "NB", "IF"), (language.True, language.False, language.FunctionName(0), language.FunctionName(1)));
    }
}
