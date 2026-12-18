namespace MacExcelReader;

// The operators: arithmetic, comparison, joining text, and the reference operators' union, range and intersection
// (spec §15.1).
internal sealed partial class FormulaEvaluator
{
    private void Binary(byte code)
    {
        if (!Require(2))
        {
            return;
        }

        var leftOperand = _stack[_count - 2];
        var rightOperand = _stack[_count - 1];
        _count--;
        if (leftOperand.IsArrayLike || rightOperand.IsArrayLike)
        {
            // Element by element, over the larger of each dimension (docs/Calculation.md).
            var (leftRows, leftColumns) = Dimensions(leftOperand);
            var (rightRows, rightColumns) = Dimensions(rightOperand);
            var result = new ExcelValue[Math.Max(leftRows, rightRows), Math.Max(leftColumns, rightColumns)];
            for (int r = 0; r < result.GetLength(0); r++)
            {
                for (int c = 0; c < result.GetLength(1); c++)
                {
                    result[r, c] = Operate(code, Element(leftOperand, r, c), Element(rightOperand, r, c));
                }
            }

            _stack[_count - 1] = Operand.Of(result);
            return;
        }

        _stack[_count - 1] = Operand.Of(Operate(code, ToValue(leftOperand), ToValue(rightOperand)));
    }

    private ExcelValue Operate(byte code, ExcelValue left, ExcelValue right) => code switch
    {
        >= 0x03 and <= 0x07 => Calculate(code, left, right),
        0x08 => Concatenate(left, right),
        _ => Compare(code, left, right),
    };

    // A unary operator, on each element of an array.
    private void Unary(Func<ExcelValue, ExcelValue> operation)
    {
        if (!Require(1))
        {
            return;
        }

        ref var top = ref _stack[_count - 1];
        if (!top.IsArrayLike)
        {
            top = Operand.Of(operation(ToValue(top)));
            return;
        }

        var (rows, columns) = Dimensions(top);
        var result = new ExcelValue[rows, columns];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                result[r, c] = operation(Element(top, r, c));
            }
        }

        top = Operand.Of(result);
    }

    // An operator returns the error of its first operand that has one (docs/Calculation.md).
    private ExcelValue Calculate(byte code, ExcelValue left, ExcelValue right)
    {
        if (!TryNumber(left, out double a, out var error) || !TryNumber(right, out double b, out error))
        {
            return ExcelValue.FromErrorCode((byte)error);
        }

        if (code == 0x06 && b == 0)
        {
            return ExcelValue.FromError(ExcelError.DivideByZero);
        }

        double result = code switch
        {
            0x03 => _arithmetic.Add(a, b),
            0x04 => _arithmetic.Subtract(a, b),
            0x05 => _arithmetic.Multiply(a, b),
            0x06 => _arithmetic.Divide(a, b),
            _ => _arithmetic.Power(a, b),
        };

        // An overflow makes this operation's result the error, which ISERROR and TYPE then see (`Calc Types`).
        return _arithmetic.TakeError() is { } failed ? ExcelValue.FromError(failed) : result;
    }

    private const int MaxTextLength = 255;

    private ExcelValue Concatenate(ExcelValue left, ExcelValue right)
    {
        if (!TryText(left, out string a, out var error) || !TryText(right, out string b, out error))
        {
            return ExcelValue.FromErrorCode((byte)error);
        }

        // Text is at most 255 characters: a longer join is cut short (`Joins and Times 1.00`).
        if (b.Length == 0 && a.Length <= MaxTextLength)
        {
            return a;
        }

        if (a.Length == 0 && b.Length <= MaxTextLength)
        {
            return b;
        }

        var first = a.AsSpan(0, Math.Min(a.Length, MaxTextLength));
        return string.Concat(first, b.AsSpan(0, Math.Min(b.Length, MaxTextLength - first.Length)));
    }

    // Comparisons return the first error; otherwise numbers sort before text and text before TRUE and FALSE
    // (docs/Calculation.md).
    private static ExcelValue Compare(byte code, ExcelValue left, ExcelValue right)
    {
        if (left.Kind == ExcelValueKind.Error)
        {
            return left;
        }

        if (right.Kind == ExcelValueKind.Error)
        {
            return right;
        }

        int order = CompareValues(left, right);
        return code switch
        {
            0x09 => order < 0,
            0x0A => order <= 0,
            0x0B => order == 0,
            0x0C => order >= 0,
            0x0D => order > 0,
            _ => order != 0,
        };
    }

    // Numbers in order, the negative zero of a -0 constant just below +0: (-0)<0 is TRUE and 0=(-0) FALSE
    // (`Fuzz Questions 3`).
    private static int CompareNumbers(double left, double right)
        => left == 0 && right == 0 ? double.IsNegative(right).CompareTo(double.IsNegative(left)) : left.CompareTo(right);

    /// <summary>
    /// Orders two values as Excel's comparisons do: an empty cell as 0, empty text or FALSE beside the other, numbers
    /// before text before TRUE and FALSE, and text without regard to case.
    /// </summary>
    public static int CompareValues(ExcelValue left, ExcelValue right)
    {
        if (left.IsEmpty)
        {
            left = EmptyLike(right);
        }

        if (right.IsEmpty)
        {
            right = EmptyLike(left);
        }

        int rank = Rank(left) - Rank(right);
        if (rank != 0)
        {
            return rank;
        }

        return left.Kind switch
        {
            ExcelValueKind.Number => CompareNumbers(left.Number, right.Number),
            ExcelValueKind.Text => ExcelText.Compare(left.Text, right.Text),
            _ => left.Boolean.CompareTo(right.Boolean),
        };

        static ExcelValue EmptyLike(ExcelValue other) => other.Kind switch
        {
            ExcelValueKind.Text => string.Empty,
            ExcelValueKind.Boolean => false,
            _ => 0,
        };

        static int Rank(ExcelValue value) => value.Kind switch
        {
            ExcelValueKind.Number => 0,
            ExcelValueKind.Text => 1,
            _ => 2,
        };
    }

    private void Negate() => Unary(value
        => TryNumber(value, out double number, out var error) ? ExcelValue.FromNumber(ExcelArithmetic.Negate(number)) : ExcelValue.FromErrorCode((byte)error));

    private void Percent() => Unary(value
        => TryNumber(value, out double number, out var error) ? _arithmetic.Divide(number, 100) : ExcelValue.FromErrorCode((byte)error));

    // The reference operators: intersection (space), union (comma) and range (colon).
    private void ReferenceOperator(byte code)
    {
        if (!Require(2))
        {
            return;
        }

        var left = _stack[_count - 2];
        var right = _stack[_count - 1];
        _count--;
        if (left.Kind != OperandKind.Reference || right.Kind != OperandKind.Reference)
        {
            _stack[_count - 1] = Operand.Of(left.IsError ? left.Value.Error : right.IsError ? right.Value.Error : ExcelError.Value);
            return;
        }

        _stack[_count - 1] = code switch
        {
            0x10 => Union(left, right),
            0x11 => Operand.Of(Bounds(left, right)),
            _ => Intersection(left, right),
        };

        if (code != 0x11)
        {
            GrowToUnion(_stack[_count - 1]);
        }
    }

    // Excel 1.00 to 1.04 grow a worksheet's cells in use (spec §6.1) to take in the areas a union or intersection in a
    // macro gives on it, as the format commands do: `=AREAS((!A1:A2,!E1:E2))` takes columns C to E in, and so does
    // SELECT of a union, which a single range does not (`Union Growth`). Excel 1.5 grows nothing.
    private void GrowToUnion(in Operand result)
    {
        if (Version >= ExcelVersion.Excel150 || result.Kind != OperandKind.Reference
            || Current.Document.Kind != ExcelDocumentKind.MacroSheet)
        {
            return;
        }

        for (int i = 0; i < result.AreaCount; i++)
        {
            var area = result.GetArea(i);
            if (area.Source?.Document is { Kind: ExcelDocumentKind.Worksheet } sheet)
            {
                sheet.GrowCellsInUse([new ExcelRange(area.FirstRow, area.FirstColumn, area.LastRow, area.LastColumn)]);
            }
        }
    }

    private static Operand Union(in Operand left, in Operand right)
    {
        var areas = new CellArea[left.AreaCount + right.AreaCount];
        for (int i = 0; i < left.AreaCount; i++)
        {
            areas[i] = left.GetArea(i);
        }

        for (int i = 0; i < right.AreaCount; i++)
        {
            areas[left.AreaCount + i] = right.GetArea(i);
        }

        return Operand.Of(areas);
    }

    // The range operator: the smallest area holding every area of both operands.
    private static CellArea Bounds(in Operand left, in Operand right)
    {
        var bounds = left.GetArea(0);
        Widen(ref bounds, left);
        Widen(ref bounds, right);
        return bounds;

        static void Widen(ref CellArea bounds, in Operand operand)
        {
            for (int i = 0; i < operand.AreaCount; i++)
            {
                var a = operand.GetArea(i);
                bounds = new CellArea(Math.Min(bounds.FirstRow, a.FirstRow), Math.Max(bounds.LastRow, a.LastRow),
                    Math.Min(bounds.FirstColumn, a.FirstColumn), Math.Max(bounds.LastColumn, a.LastColumn)) { Source = bounds.Source };
            }
        }
    }

    // The intersection operator: the cells both operands share, #NULL! when there are none.
    private static Operand Intersection(in Operand left, in Operand right)
    {
        var found = new CellArea[16];
        int count = 0;
        for (int i = 0; i < left.AreaCount; i++)
        {
            var a = left.GetArea(i);
            for (int j = 0; j < right.AreaCount; j++)
            {
                var b = right.GetArea(j);
                int firstRow = Math.Max(a.FirstRow, b.FirstRow), lastRow = Math.Min(a.LastRow, b.LastRow);
                int firstColumn = Math.Max(a.FirstColumn, b.FirstColumn), lastColumn = Math.Min(a.LastColumn, b.LastColumn);
                if (firstRow <= lastRow && firstColumn <= lastColumn && count < found.Length)
                {
                    found[count++] = new CellArea(firstRow, lastRow, firstColumn, lastColumn) { Source = a.Source };
                }
            }
        }

        return count switch
        {
            0 => Operand.Of(ExcelError.Null),
            1 => Operand.Of(found[0]),
            _ => Operand.Of(found[..count].ToArray()),
        };
    }
}
