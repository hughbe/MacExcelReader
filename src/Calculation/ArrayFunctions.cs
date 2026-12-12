using MacExcelReader.Internal;

namespace MacExcelReader;

// The functions that return arrays: TRANSPOSE and the regressions LINEST, TREND, LOGEST and GROWTH (docs/Calculation.md).
internal static partial class WorksheetFunctions
{
    /// <summary>
    /// TRANSPOSE: an array-class reference (a union's first area) or an array turned on its side. Anything else is the
    /// one value it gives, so in a normal formula a range is the cell in the formula's row or column, or #VALUE!.
    /// </summary>
    private static Operand Transpose(FormulaEvaluator e, in Operand operand)
    {
        if (!operand.IsArrayLike)
        {
            return Operand.Of(e.ToValue(operand));
        }

        var source = operand.Kind == OperandKind.Reference ? Operand.Of(operand.GetArea(0)) : operand;
        var (rows, columns) = FormulaEvaluator.Dimensions(source);
        var result = new ExcelValue[columns, rows];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                result[c, r] = e.Element(source, r, c);
            }
        }

        return Operand.Of(result);
    }

    /// <summary>
    /// LINEST (49), TREND (50), LOGEST (51) and GROWTH (52) (<c>41.00</c> in 1.00): least squares of y on one x, the x
    /// values 1, 2, 3 … when left out. Σx, Σx², Σy and Σxy are added up element by element (row by row), y taken as
    /// ln y for LOGEST and GROWTH; then with D = nΣx² − (Σx)², m = (nΣxy − ΣxΣy)/D and b = (ΣyΣx² − ΣxΣxy)/D, each
    /// through EXP for LOGEST and GROWTH. Any overflow or division by zero is #NUM!. LINEST and LOGEST give {m, b};
    /// TREND gives x·m + b and GROWTH b·mˣ for each new x, each element #NUM! on its own overflow. A plain value where
    /// a range or array belongs is #VALUE!, a union #REF!, and x values of another shape #REF!.
    /// </summary>
    private static Operand Regression(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, FunctionNumber number)
    {
        var (knownYs, knownXs, newXs) = arguments;
        bool logarithmic = number is FunctionNumber.Logest or FunctionNumber.Growth;

        // LINEST and LOGEST compare the shapes of the known values before reading them, so LINEST(D3,E1:E3) of a text
        // cell is #REF!; TREND and GROWTH read the y values first, and TREND(D3,E1:E3,4) is #VALUE! (`Calc Sweep`).
        if (number is FunctionNumber.Linest or FunctionNumber.Logest && arguments.Length >= 2 && knownXs.Kind != OperandKind.Missing
            && TryDimensions(knownYs, out int shapeRows, out int shapeColumns, out _) && TryDimensions(knownXs, out int xShapeRows, out int xShapeColumns, out _)
            && (shapeRows != xShapeRows || shapeColumns != xShapeColumns))
        {
            return Operand.Of(ExcelError.Reference);
        }

        if (!TryRegressionValues(e, knownYs, out var ys, out int yRows, out int yColumns, out var error))
        {
            return error;
        }

        double[]? xs = null;
        if (arguments.Length >= 2)
        {
            if (knownXs.Kind == OperandKind.Missing)
            {
                return Operand.Of(ExcelError.Value);
            }

            if (!TryDimensions(knownXs, out int xRows, out int xColumns, out error))
            {
                return error;
            }

            if (xRows != yRows || xColumns != yColumns)
            {
                return Operand.Of(ExcelError.Reference);
            }

            if (!TryRegressionValues(e, knownXs, out xs, out _, out _, out error))
            {
                return error;
            }
        }

        ref var arithmetic = ref e.Arithmetic;
        double sumX = 0, sumXX = 0, sumY = 0, sumXY = 0;
        for (int i = 0; i < ys.Length; i++)
        {
            double y = logarithmic ? ExcelMath.Ln(ref arithmetic, ys[i]) : ys[i];
            sumY = arithmetic.Add(y, sumY);
            double x = xs is null ? i + 1 : xs[i];
            sumX = arithmetic.Add(x, sumX);
            sumXX = arithmetic.Add(arithmetic.Multiply(x, x), sumXX);
            sumXY = arithmetic.Add(arithmetic.Multiply(x, y), sumXY);
        }

        int n = ys.Length;
        double denominator = arithmetic.Subtract(arithmetic.Multiply(n, sumXX), arithmetic.Multiply(sumX, sumX));
        double m = arithmetic.Divide(arithmetic.Subtract(arithmetic.Multiply(n, sumXY), arithmetic.Multiply(sumX, sumY)), denominator);
        if (logarithmic)
        {
            m = ExcelMath.Exp(ref arithmetic, m);
        }

        double b = arithmetic.Divide(arithmetic.Subtract(arithmetic.Multiply(sumY, sumXX), arithmetic.Multiply(sumX, sumXY)), denominator);
        if (logarithmic)
        {
            b = ExcelMath.Exp(ref arithmetic, b);
        }

        if (arithmetic.Failed)
        {
            arithmetic = default;
            return Operand.Of(ExcelError.Number);
        }

        if (number is FunctionNumber.Linest or FunctionNumber.Logest)
        {
            return Operand.Of(new ExcelValue[,] { { m, b } });
        }

        // The new x values: the last argument (the known x values when there are only two), or 1, 2, 3 … in the shape
        // of the y values.
        var newX = arguments.Length switch { >= 3 => newXs, 2 => knownXs, _ => default };
        int rows = yRows, columns = yColumns;
        if (arguments.Length >= 2 && (newX.Kind == OperandKind.Missing || !TryDimensions(newX, out rows, out columns, out error)))
        {
            return newX.Kind == OperandKind.Missing ? Operand.Of(ExcelError.Value) : error;
        }

        var result = new ExcelValue[rows, columns];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                double x = r * columns + c + 1;
                if (arguments.Length >= 2)
                {
                    var value = e.Element(newX, r, c);
                    if (value.Kind != ExcelValueKind.Number)
                    {
                        // Worked out whole, in an array formula or an array-class call, the result is #VALUE!; a normal
                        // formula that takes one value works out only its first element.
                        if (e.CallClass == TokenClass.Array || e.IsArrayFormula)
                        {
                            return Operand.Of(ExcelError.Value);
                        }

                        result[r, c] = ExcelValue.FromError(ExcelError.Value);
                        continue;
                    }

                    x = value.Number;
                }

                double y = logarithmic ? arithmetic.Multiply(arithmetic.Power(m, x), b) : arithmetic.Add(arithmetic.Multiply(x, m), b);
                result[r, c] = arithmetic.Failed ? ExcelValue.FromError(ExcelError.Number) : y;
                arithmetic = default;
            }
        }

        return Operand.Of(result);
    }

    private static bool TryDimensions(in Operand operand, out int rows, out int columns, out Operand error)
    {
        error = default;
        (rows, columns) = FormulaEvaluator.Dimensions(operand);
        if (operand.Kind == OperandKind.Reference && operand.AreaCount != 1)
        {
            error = Operand.Of(ExcelError.Reference);
            return false;
        }

        // A single value is not an array or a reference.
        if (operand.Kind == OperandKind.Value)
        {
            error = Operand.Of(ExcelError.Value);
            return false;
        }

        return true;
    }

    // A regression's values, row by row: every one must be a number, or it is #VALUE!.
    private static bool TryRegressionValues(FormulaEvaluator e, in Operand operand, out double[] values, out int rows, out int columns, out Operand error)
    {
        values = [];
        if (!TryDimensions(operand, out rows, out columns, out error))
        {
            return false;
        }

        values = new double[rows * columns];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                var value = e.Element(operand, r, c);
                if (value.Kind != ExcelValueKind.Number)
                {
                    error = Operand.Of(ExcelError.Value);
                    return false;
                }

                values[r * columns + c] = value.Number;
            }
        }

        return true;
    }
}
