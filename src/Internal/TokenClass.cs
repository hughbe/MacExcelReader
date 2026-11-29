namespace MacExcelReader.Internal;

/// <summary>A token's class, bits 6–5 of its code (spec §15.2): how its operand is taken.</summary>
internal enum TokenClass
{
    /// <summary>No class: tokens below 0x20.</summary>
    None = 0,

    /// <summary>A reference, taken whole (<c>0x2x</c>).</summary>
    Reference = 1,

    /// <summary>A single value (<c>0x4x</c>).</summary>
    Value = 2,

    /// <summary>An array, taken whole (<c>0x6x</c>).</summary>
    Array = 3,
}
