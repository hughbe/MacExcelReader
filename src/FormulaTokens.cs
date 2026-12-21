using System.Buffers.Binary;

using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// A token of a parsed expression (spec §15).
/// </summary>
/// <param name="Offset">The offset of the token within the expression.</param>
/// <param name="RawCode">The token byte as stored, including its class bits.</param>
/// <param name="Code">The token with its class normalised (bit 6 folded into bit 5, then the low 6 bits).</param>
/// <param name="Length">The total length of the token including operands.</param>
public readonly record struct FormulaToken(int Offset, byte RawCode, byte Code, int Length);

/// <summary>
/// Walks parsed expressions and measures the fix-ups that follow them in a file. All methods work on
/// spans and do not allocate.
/// </summary>
public static class FormulaTokens
{
    // Operand sizes of tokens 0x19–0x37 (from the application's own size table).
    private static ReadOnlySpan<byte> OperandSizes =>
    [
        2, 7, 3, 1, 1, 2, 8, 6, 1, 2, 7, 3, 6, 4, 4, 4, 1, 3, 6, 3, 6, 1, 1, 7, 3, 6, 4, 4, 4, 1, 3,

        // Excel 1.5: 0x38, its in-memory form of a call with an argument count; 0x39 and 0x3A, calls to functions
        // numbered 256 and up, with a fixed argument count and with a count (spec §15.2).
        2, 1, 2,
    ];

    /// <summary>Token: name reference.</summary>
    public const byte Name = 0x23;

    /// <summary>Token: start of an external-sheet reference.</summary>
    public const byte ExternalSheet = 0x1A;

    /// <summary>The end of an external sheet reference.</summary>
    public const byte ExternalSheetEnd = 0x1B;

    /// <summary>Token: array constant.</summary>
    public const byte Array = 0x20;

    /// <summary>Token: memory area.</summary>
    public const byte MemoryArea = 0x26;

    /// <summary>
    /// Normalises a token's class: bit 6 is folded into bit 5 and the low 6 bits are kept.
    /// </summary>
    public static byte Normalize(byte raw)
    {
        int b = raw;
        if ((b & 0x40) != 0)
        {
            b |= 0x20;
        }

        return (byte)(b & 0x3F);
    }

    /// <summary>
    /// Gets a short descriptive name for a normalised token code, such as "Add" or "Reference".
    /// </summary>
    public static string GetName(byte code) => code switch
    {
        0x01 => "ArrayFormula",
        0x02 => "Table",
        0x03 => "Add",
        0x04 => "Subtract",
        0x05 => "Multiply",
        0x06 => "Divide",
        0x07 => "Power",
        0x08 => "Concatenate",
        0x09 => "LessThan",
        0x0A => "LessEqual",
        0x0B => "Equal",
        0x0C => "GreaterEqual",
        0x0D => "GreaterThan",
        0x0E => "NotEqual",
        0x0F => "Intersection",
        0x10 => "Union",
        0x11 => "Range",
        0x12 => "UnaryPlus",
        0x13 => "UnaryMinus",
        0x14 => "Percent",
        0x15 => "Parentheses",
        0x16 => "MissingArgument",
        0x17 => "String",
        0x19 => "Attribute",
        0x1A => "ExternalSheet",
        0x1B => "ExternalSheetEnd",
        0x1C => "Error",
        0x1D => "Boolean",
        0x1E => "Integer",
        0x1F => "Number",
        0x20 => "Array",
        0x21 => "Function",
        0x22 => "FunctionVarArgs",
        0x23 => "Name",
        0x24 => "Reference",
        0x25 => "Area",
        0x26 => "MemoryArea",
        0x27 => "MemoryError",
        0x28 => "MemoryNoMemory",
        0x29 => "MemoryFunction",
        0x2A => "DeletedReference",
        0x2B => "DeletedArea",
        0x2C => "NameReference",
        0x2D => "NameArea",
        0x2E => "DefinitionMemoryFunction",
        0x2F => "DefinitionMemoryNoMemory",
        >= 0x30 and <= 0x37 => "Marked" + GetName((byte)(code - (code == 0x37 ? 0x13 : 0x0D))),
        0x38 => "FunctionVarArgsInternal",
        0x39 => "FunctionHigh",
        0x3A => "FunctionVarArgsHigh",
        _ => $"Token{code:X2}",
    };

    /// <summary>
    /// Enumerates the tokens of an expression without allocating.
    /// </summary>
    public static TokenEnumerator Enumerate(ReadOnlySpan<byte> expression) => new(expression);

    /// <summary>
    /// Gets the A1-style text of a reference token's operands: a row word (bit 15 a relative row, bit 14 a relative
    /// column, bits 13–0 the row) and a column. In a name definition relative parts are offsets, shown here from A1.
    /// </summary>
    public static string ReferenceText(ushort rowWord, byte column) => FormulaDecompiler.CellText(rowWord, column);

    /// <summary>
    /// Returns a copy of a parsed expression with the bytes Excel leaves over from memory set to zero (spec §15.2),
    /// so that two encodings of the same formula compare equal: the pointer bytes of name (<c>23</c>),
    /// external-sheet (<c>1A</c>, <c>1B</c>), array-constant (<c>20</c>) and deleted-reference (<c>2A</c>) tokens, and
    /// the skip byte of an IF or CHOOSE attribute, and the pointer bytes of a memory area (<c>26</c>) or memory error (<c>27</c>), and the shared-record pointer of an
    /// array formula or table cell (<c>01</c>, <c>02</c>).
    /// </summary>
    /// <param name="expression">The expression.</param>
    /// <param name="definition">Whether it is a name definition, whose fix-ups are applied in place (spec §11).</param>
    public static byte[] ClearStaleBytes(ReadOnlySpan<byte> expression, bool definition = false)
    {
        var copy = expression.ToArray();
        foreach (var token in Enumerate(expression))
        {
            var operands = copy.AsSpan(token.Offset + 1, token.Length - 1);
            switch (token.Code)
            {
                case Name:
                    operands[(definition ? 2 : 0)..].Clear();
                    break;
                case ExternalSheet:
                    operands[..(definition ? 6 : 7)].Clear();
                    break;
                case Array:
                    operands[3..].Clear();
                    break;
                case 0x1B:
                case 0x2A:
                    operands.Clear();
                    break;
                case MemoryArea:
                    operands[..3].Clear();
                    break;
                case 0x27:
                    operands[2] = 0;
                    break;
                case 0x01 or 0x02 when token.Offset == 0:
                    operands.Clear();
                    break;
                case 0x19 when operands[0] is 0x01 or 0x10:
                    operands[1] = 0;
                    break;
            }
        }

        return copy;
    }

    /// <summary>
    /// Validates an expression's token stream and returns the number of tokens.
    /// </summary>
    public static int CountTokens(ReadOnlySpan<byte> expression)
    {
        int count = 0;
        foreach (var _ in Enumerate(expression))
        {
            count++;
        }

        return count;
    }

    /// <summary>
    /// An allocation-free enumerator over the tokens of an expression.
    /// </summary>
    public ref struct TokenEnumerator
    {
        private readonly ReadOnlySpan<byte> _expression;
        private int _position;

        internal TokenEnumerator(ReadOnlySpan<byte> expression)
        {
            _expression = expression;
            _position = 0;
            Current = default;
        }

        /// <summary>Gets the current token.</summary>
        public FormulaToken Current { get; private set; }

        /// <summary>Returns this enumerator.</summary>
        public readonly TokenEnumerator GetEnumerator() => this;

        /// <summary>Advances to the next token.</summary>
        public bool MoveNext()
        {
            int p = _position;
            if (p >= _expression.Length)
            {
                return false;
            }

            byte raw = _expression[p];
            byte code = Normalize(raw);
            int length = 1;
            if (code == 0x17)
            {
                length += 1 + At(p + 1);
            }
            else if (code == 0x19)
            {
                length += 2;
                if ((At(p + 1) & 0x04) != 0)
                {
                    length += At(p + 2) + 1;
                }
            }
            else if (code is 0x01 or 0x02)
            {
                // Array-formula / table reference: a 3-byte pointer to the shared record.
                length += 3;
            }
            else if (code >= 0x19)
            {
                if (code - 0x19 >= OperandSizes.Length)
                {
                    throw new ExcelFormatException($"Unknown token 0x{raw:X2} at offset {p}.");
                }

                length += OperandSizes[code - 0x19];
            }
            else if (code is 0x00 or 0x18)
            {
                throw new ExcelFormatException($"Unknown token 0x{raw:X2} at offset {p}.");
            }

            if (p + length > _expression.Length)
            {
                throw new ExcelFormatException($"Token 0x{raw:X2} at offset {p} runs past the end of the expression.");
            }

            Current = new FormulaToken(p, raw, code, length);
            _position = p + length;
            return true;
        }

        private readonly int At(int index)
        {
            if ((uint)index >= (uint)_expression.Length)
            {
                throw new ExcelFormatException("A token runs past the end of the expression.");
            }

            return _expression[index];
        }
    }

    /// <summary>
    /// Returns true if the expression is an array-formula or table reference (first token 0x01 or 0x02).
    /// </summary>
    public static bool IsSharedReference(ReadOnlySpan<byte> expression)
        => expression.Length > 0 && Normalize(expression[0]) is 0x01 or 0x02;

    /// <summary>The union operator's token, written as the list separator (spec §15.1).</summary>
    internal const byte Union = 0x10;

    // The text of the binary operators, tokens 0x03–0x11 in order (spec §15.1). 0x0F is the space, Excel's
    // intersection operator.
    private static readonly string[] s_binaryOperators = ["+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>", " ", ",", ":"];

    /// <summary>Gets the text of a binary operator token (0x03–0x11), or "?".</summary>
    internal static string BinaryOperatorText(byte code)
        => code is >= 0x03 and <= 0x11 ? s_binaryOperators[code - 0x03] : "?";

    /// <summary>Gets the token of a binary operator's text.</summary>
    internal static byte BinaryOperatorCode(string text)
    {
        int index = System.Array.IndexOf(s_binaryOperators, text);
        return index >= 0 ? (byte)(index + 0x03) : throw new ArgumentException($"'{text}' is not a binary operator.", nameof(text));
    }

    /// <summary>
    /// The word that starts the trailer of an array formula's or table's top-left cell, where other cells hold the
    /// anchor's row; it cannot be a row (spec §12.6).
    /// </summary>
    internal const ushort SharedAnchorMarker = 0x4000;

    /// <summary>
    /// Measures the fix-ups that follow an expression in a cell formula record (spec §12.5, §12.6).
    /// </summary>
    /// <param name="expression">The expression.</param>
    /// <param name="data">The bytes that follow the expression (and its text result, if any).</param>
    /// <returns>The length of the fix-ups in bytes.</returns>
    internal static int MeasureFixups(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> data)
    {
        int position = 0;
        if (IsSharedReference(expression))
        {
            ushort row = ReadWord(data, ref position);
            Skip(data, ref position, 1);
            if (row == SharedAnchorMarker)
            {
                Require(data, position, 10);
                byte sharedLength = data[position + 9];
                Skip(data, ref position, 10);
                if (Normalize(expression[0]) == 0x01)
                {
                    Require(data, position, sharedLength);
                    var shared = data.Slice(position, sharedLength);
                    position += sharedLength;
                    SkipFixups(shared, data, ref position);
                }
                else
                {
                    Skip(data, ref position, 8);
                }
            }

            return position;
        }

        SkipFixups(expression, data, ref position);
        return position;
    }

    private static void SkipFixups(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> data, ref int position)
    {
        foreach (var token in Enumerate(expression))
        {
            switch (token.Code)
            {
                case Name:
                case ExternalSheet:
                    Skip(data, ref position, 2);
                    break;
                case Array:
                    SkipArrayBlock(data, ref position);
                    break;
                case MemoryArea:
                    int count = ReadWord(data, ref position);
                    Skip(data, ref position, count * 6);
                    break;
            }
        }
    }

    /// <summary>
    /// Gets the parts of a cell formula that is a single external reference to absolute cells or a name,
    /// <c>=Budget!$A$1</c> or <c>=Budget!Rate</c> (spec §12.5): the 1-based external-document index of its <c>1A</c> token, the offset of
    /// the cell, area or name token, and for a name its index in that document's names.
    /// </summary>
    internal static bool TryGetExternalLink(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> fixups, out int document, out int referenceOffset, out ushort nameIndex)
    {
        document = -1;
        referenceOffset = -1;
        nameIndex = 0;
        var tokens = Enumerate(expression);
        if (!tokens.MoveNext() || tokens.Current.Code != ExternalSheet || !tokens.MoveNext())
        {
            return false;
        }

        // A name, or a cell or area whose rows and columns are all absolute.
        var reference = tokens.Current;
        bool absolute = reference.Code switch
        {
            Name => true,
            0x24 => (BinaryPrimitives.ReadUInt16BigEndian(expression.Slice(reference.Offset + 1)) & RowWord.Flags) == 0,
            0x25 => ((BinaryPrimitives.ReadUInt16BigEndian(expression.Slice(reference.Offset + 1))
                | BinaryPrimitives.ReadUInt16BigEndian(expression.Slice(reference.Offset + 3))) & RowWord.Flags) == 0,
            _ => false,
        };
        if (!absolute || !tokens.MoveNext() || tokens.Current.Code != 0x1B || tokens.MoveNext())
        {
            return false;
        }

        int position = 0;
        document = ReadWord(fixups, ref position);
        if (reference.Code == Name)
        {
            nameIndex = ReadWord(fixups, ref position);
        }

        referenceOffset = reference.Offset;
        return true;
    }

    /// <summary>
    /// Renumbers the name tokens of an expression after names are reordered. In a cell formula the index is a fix-up word
    /// (spec §12.5), in a name definition the token's first operand word (spec §11), so <paramref name="indices"/> is the
    /// formula's fix-ups or the definition itself.
    /// </summary>
    internal static void RemapNames(ReadOnlySpan<byte> expression, Span<byte> indices, NameMap map, bool definition)
    {
        var renumberer = new NameRenumberer(indices, map);
        VisitNames(expression, indices, definition, ref renumberer);
    }

    /// <summary>Gets whether <see cref="RemapNames"/> would change any index.</summary>
    internal static bool IsRemapped(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> indices, NameMap map, bool definition)
    {
        var comparer = new NameMapComparer(map);
        VisitNames(expression, indices, definition, ref comparer);
        return comparer.Differs;
    }

    /// <summary>Sets <paramref name="used"/>[index] for each of the document's own names an expression refers to.</summary>
    internal static void MarkNames(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> indices, bool definition, Span<bool> used)
    {
        var marker = new NameMarker(used);
        VisitNames(expression, indices, definition, ref marker);
    }

    // Calls the visitor with each name token's index and where in `indices` it lies. A name token inside an external
    // reference indexes that document's names (spec §10); the visitor is given that document's 1-based index, else 0.
    private static void VisitNames<TVisitor>(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> indices, bool definition, ref TVisitor visitor, int start = 0)
        where TVisitor : struct, INameVisitor, allows ref struct
    {
        if (IsSharedReference(expression))
        {
            // An array formula's anchor holds the shared expression and its fix-ups after a 10-byte header.
            var anchor = indices[start..];
            if (!definition && Normalize(expression[0]) == 0x01 && anchor.Length >= 13
                && BinaryPrimitives.ReadUInt16BigEndian(anchor) == SharedAnchorMarker && anchor.Length >= 13 + anchor[12])
            {
                VisitNames(anchor.Slice(13, anchor[12]), indices, definition: false, ref visitor, start + 13 + anchor[12]);
            }

            return;
        }

        int position = start, external = 0;
        foreach (var token in Enumerate(expression))
        {
            switch (token.Code)
            {
                case ExternalSheet:
                    external = definition ? expression[token.Offset + ExternalIndexInDefinition] : ReadWord(indices, ref position);
                    break;
                case ExternalSheetEnd:
                    external = 0;
                    break;
                case Name:
                {
                    int at = definition ? token.Offset + 1 : position;
                    position = at;
                    visitor.Visit(at, ReadWord(indices, ref position), external);
                    break;
                }

                case Array when !definition:
                    SkipArrayBlock(indices, ref position);
                    break;
                case MemoryArea when !definition:
                    Skip(indices, ref position, ReadWord(indices, ref position) * 6);
                    break;
            }
        }
    }

    // Where a definition's external-sheet token keeps its document's index (spec §11).
    private const int ExternalIndexInDefinition = 7;

    private interface INameVisitor
    {
        void Visit(int position, ushort index, int external);
    }

    private readonly ref struct NameRenumberer(Span<byte> indices, NameMap map) : INameVisitor
    {
        private readonly Span<byte> _indices = indices;
        private readonly NameMap _map = map;

        public void Visit(int position, ushort index, int external)
            => BinaryPrimitives.WriteUInt16BigEndian(_indices[position..], _map.Get(index, external));
    }

    private ref struct NameMapComparer(NameMap map) : INameVisitor
    {
        private readonly NameMap _map = map;

        public bool Differs { get; private set; }

        public void Visit(int position, ushort index, int external) => Differs |= _map.Get(index, external) != index;
    }

    private readonly ref struct NameMarker(Span<bool> used) : INameVisitor
    {
        private readonly Span<bool> _used = used;

        public void Visit(int position, ushort index, int external)
        {
            if (external == 0 && index < _used.Length)
            {
                _used[index] = true;
            }
        }
    }

    internal static void SkipArrayBlock(ReadOnlySpan<byte> data, ref int position)
    {
        Require(data, position, 1);
        int columns = data[position++];
        if (columns == 0)
        {
            columns = 256;
        }

        int rows = ReadWord(data, ref position);
        for (int i = 0; i < rows * columns; i++)
        {
            Require(data, position, 1);
            byte type = data[position++];
            if (type == 2)
            {
                Require(data, position, 1);
                Skip(data, ref position, 1 + data[position]);
            }
            else
            {
                Skip(data, ref position, 8);
            }
        }
    }

    private static void Require(ReadOnlySpan<byte> data, int position, int count)
    {
        if (position + count > data.Length)
        {
            throw new ExcelFormatException("A formula's fix-ups run past the end of the cell data.");
        }
    }

    internal static void Skip(ReadOnlySpan<byte> data, ref int position, int count)
    {
        Require(data, position, count);
        position += count;
    }

    internal static ushort ReadWord(ReadOnlySpan<byte> data, ref int position)
    {
        Require(data, position, 2);
        ushort value = BinaryPrimitives.ReadUInt16BigEndian(data.Slice(position));
        position += 2;
        return value;
    }

    /// <summary>
    /// Returns the array-constant blocks (spec §12.5) for the <c>0x20</c> tokens of an expression, in token order,
    /// from fix-up data laid out as in a cell formula.
    /// </summary>
    internal static IReadOnlyList<byte[]> ReadArrayBlocks(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> fixups)
    {
        if (CountArrays(expression) == 0)
        {
            return [];
        }

        var blocks = new List<byte[]>();
        int position = 0;
        foreach (var token in Enumerate(expression))
        {
            switch (token.Code)
            {
                case Name:
                case ExternalSheet:
                    Skip(fixups, ref position, 2);
                    break;
                case Array:
                    int start = position;
                    SkipArrayBlock(fixups, ref position);
                    blocks.Add(fixups[start..position].ToArray());
                    break;
                case MemoryArea:
                    Skip(fixups, ref position, ReadWord(fixups, ref position) * 6);
                    break;
            }
        }

        return blocks;
    }

    /// <summary>
    /// Reads one array-constant block per <c>0x20</c> token of <paramref name="expression"/> from consecutive data
    /// (as in the array data after the defined names, spec §11).
    /// </summary>
    internal static IReadOnlyList<byte[]> ReadConsecutiveArrayBlocks(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> data, ref int position)
    {
        if (CountArrays(expression) == 0)
        {
            return [];
        }

        var blocks = new List<byte[]>();
        foreach (var token in Enumerate(expression))
        {
            if (token.Code == Array)
            {
                int start = position;
                SkipArrayBlock(data, ref position);
                blocks.Add(data[start..position].ToArray());
            }
        }

        return blocks;
    }

    /// <summary>Counts an expression's array constants, each of which has a block of data (spec §12.5).</summary>
    internal static int CountArrays(ReadOnlySpan<byte> expression)
    {
        int count = 0;
        foreach (var token in Enumerate(expression))
        {
            if (token.Code == Array)
            {
                count++;
            }
        }

        return count;
    }

    /// <summary>Gets whether bytes are one whole array-constant block and nothing more (spec §12.5).</summary>
    internal static bool IsArrayBlock(ReadOnlySpan<byte> data)
    {
        int position = 0;
        try
        {
            SkipArrayBlock(data, ref position);
        }
        catch (ExcelFormatException)
        {
            return false;
        }

        return position == data.Length;
    }

    /// <summary>
    /// The fix-up words of a cell formula (spec §12.5), in token order: for each name token its 1-based name index,
    /// and for each external-sheet token its external-document index. A <c>foreach</c> over it allocates nothing.
    /// </summary>
    public readonly ref struct FixupWordCollection
    {
        private readonly ReadOnlySpan<byte> _expression;
        private readonly ReadOnlySpan<byte> _fixups;

        internal FixupWordCollection(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> fixups)
        {
            // An array formula's or table's cell holds a reference to the shared record, not fix-up words.
            bool none = IsSharedReference(expression) || fixups.IsEmpty;
            _expression = none ? default : expression;
            _fixups = none ? default : fixups;
        }

        /// <summary>Gets an enumerator over the words.</summary>
        public FixupWordEnumerator GetEnumerator() => new(_expression, _fixups);

        /// <summary>Gets the number of words.</summary>
        public int Count
        {
            get
            {
                int count = 0;
                foreach (var _ in this)
                {
                    count++;
                }

                return count;
            }
        }

        /// <summary>Copies the words into a new array.</summary>
        public ushort[] ToArray()
        {
            var words = new ushort[Count];
            int i = 0;
            foreach (ushort word in this)
            {
                words[i++] = word;
            }

            return words;
        }
    }

    /// <summary>
    /// An allocation-free enumerator over a cell formula's fix-up words; array and memory-area blocks are skipped.
    /// </summary>
    public ref struct FixupWordEnumerator
    {
        private TokenEnumerator _tokens;
        private readonly ReadOnlySpan<byte> _fixups;
        private int _position;

        internal FixupWordEnumerator(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> fixups)
        {
            _tokens = Enumerate(expression);
            _fixups = fixups;
            _position = 0;
            Current = 0;
        }

        /// <summary>Gets the current word.</summary>
        public ushort Current { get; private set; }

        /// <summary>Advances to the next word.</summary>
        public bool MoveNext()
        {
            while (_tokens.MoveNext())
            {
                switch (_tokens.Current.Code)
                {
                    case Name:
                    case ExternalSheet:
                        Current = ReadWord(_fixups, ref _position);
                        return true;
                    case Array:
                        SkipArrayBlock(_fixups, ref _position);
                        break;
                    case MemoryArea:
                        Skip(_fixups, ref _position, ReadWord(_fixups, ref _position) * 6);
                        break;
                }
            }

            return false;
        }
    }
}
