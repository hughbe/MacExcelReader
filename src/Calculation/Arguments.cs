namespace MacExcelReader;

/// <summary>
/// Names a function's arguments: <c>var (text, start, count) = arguments;</c> gives each its operand, one left out
/// (past the end of the call's arguments) <see cref="Operand.Missing"/>.
/// </summary>
internal static class Arguments
{
    public static void Deconstruct(this ReadOnlySpan<Operand> arguments, out Operand first, out Operand second)
    {
        first = At(arguments, 0);
        second = At(arguments, 1);
    }

    public static void Deconstruct(this ReadOnlySpan<Operand> arguments, out Operand first, out Operand second, out Operand third)
    {
        (first, second) = arguments;
        third = At(arguments, 2);
    }

    public static void Deconstruct(this ReadOnlySpan<Operand> arguments, out Operand first, out Operand second, out Operand third, out Operand fourth)
    {
        (first, second, third) = arguments;
        fourth = At(arguments, 3);
    }

    public static void Deconstruct(this ReadOnlySpan<Operand> arguments, out Operand first, out Operand second, out Operand third, out Operand fourth, out Operand fifth)
    {
        (first, second, third, fourth) = arguments;
        fifth = At(arguments, 4);
    }

    public static void Deconstruct(this ReadOnlySpan<Operand> arguments, out Operand first, out Operand second, out Operand third, out Operand fourth, out Operand fifth, out Operand sixth)
    {
        (first, second, third, fourth, fifth) = arguments;
        sixth = At(arguments, 5);
    }

    public static void Deconstruct(this ReadOnlySpan<Operand> arguments, out Operand first, out Operand second, out Operand third, out Operand fourth, out Operand fifth, out Operand sixth, out Operand seventh)
    {
        (first, second, third, fourth, fifth, sixth) = arguments;
        seventh = At(arguments, 6);
    }

    public static void Deconstruct(this ReadOnlySpan<Operand> arguments, out Operand first, out Operand second, out Operand third, out Operand fourth, out Operand fifth, out Operand sixth, out Operand seventh, out Operand eighth)
    {
        (first, second, third, fourth, fifth, sixth, seventh) = arguments;
        eighth = At(arguments, 7);
    }

    public static void Deconstruct(this ReadOnlySpan<Operand> arguments, out Operand first, out Operand second, out Operand third, out Operand fourth, out Operand fifth, out Operand sixth, out Operand seventh, out Operand eighth, out Operand ninth)
    {
        (first, second, third, fourth, fifth, sixth, seventh, eighth) = arguments;
        ninth = At(arguments, 8);
    }

    // Whether an argument was given: present and not left empty.
    public static bool IsGiven(this in Operand argument) => argument.Kind != OperandKind.Missing;

    private static Operand At(ReadOnlySpan<Operand> arguments, int index) => index < arguments.Length ? arguments[index] : Operand.Missing;
}
