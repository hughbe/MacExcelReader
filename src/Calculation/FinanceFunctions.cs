using MacExcelReader.Internal;

namespace MacExcelReader;

// The financial functions: NPV, PV, FV, PMT, NPER, RATE, IRR and MIRR.
internal static partial class WorksheetFunctions
{
    /// <summary>
    /// NPV (<c>42.00</c>, the callbacks 20 and 12 of <c>12.02</c>, <c>42.01</c>): the first value as it is, each later one divided by a factor
    /// multiplied up by g = 1 + rate, the sum then divided by g once: (v₁ + v₂/g + v₃/g² + …)/g.
    /// </summary>
    private static Operand Npv(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        if (arguments is not [var rateArgument, ..])
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryNumber(e, rateArgument, out double rate, out var error))
        {
            return error;
        }

        using var numbersLease = ScratchList<double>.Rent(out var numbers);
        if (!TryNumbers(e, arguments[1..], numbers, out var code))
        {
            return Operand.Of(code);
        }

        // No numbers at all is 0, or #DIV/0! at a rate of -1 (`Calc Types`).
        return Settle(e, NetPresentValue(ref e.Arithmetic, rate, numbers));
    }

    private static double NetPresentValue(ref ExcelArithmetic arithmetic, double rate, List<double> numbers)
        => arithmetic.Divide(DiscountedSum(ref arithmetic, rate, numbers), arithmetic.Add(1, rate));

    // v₁ + v₂/g + v₃/g² + … with g = 1 + rate, the factor multiplied up by g for each value after the first (the
    // callbacks 20 and 12 of 12.02).
    private static double DiscountedSum(ref ExcelArithmetic arithmetic, double rate, List<double> numbers)
    {
        double g = arithmetic.Add(1, rate), factor = 1, total = numbers.Count == 0 ? 0 : numbers[0];
        for (int i = 1; i < numbers.Count; i++)
        {
            factor = arithmetic.Multiply(factor, g);
            total = arithmetic.Add(arithmetic.Divide(numbers[i], factor), total);
        }

        return total;
    }

    /// <summary>
    /// PV, FV, NPER and PMT (<c>2f.08</c>–<c>2f.0c</c>), in Excel's order of operations: g = (1 + rate)^nper by the power
    /// operator, k = (g − 1)/rate, times (1 + rate) for payments at the start (type ≠ 0); then PV = −(k·pmt + fv)/g,
    /// FV = −(pv·g + k·pmt), PMT = −(pv·g + fv)/k and NPER = ln((c − fv·rate)/(c + pv·rate))/ln(1 + rate) with
    /// c = pmt, times (1 + rate) for type ≠ 0. At a rate of 0, PV and FV are −(nper·pmt + the other) and PMT and NPER
    /// −(pv + fv) over the other.
    /// </summary>
    private static Operand Annuity(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, FunctionNumber number)
    {
        Span<double> x = stackalloc double[5];
        if (!TryNumbers(e, arguments, x, out var error))
        {
            return error;
        }

        return Settle(e, AnnuityValue(ref e.Arithmetic, number, x, hasFourth: arguments.Length >= 4, start: arguments.Length >= 5 && x[4] != 0));
    }

    // PV, FV, NPER or PMT of rate, nper or pmt and the rest, as Annuity describes.
    private static double AnnuityValue(ref ExcelArithmetic arithmetic, FunctionNumber number, ReadOnlySpan<double> x, bool hasFourth, bool start)
    {
        double rate = x[0];
        if (rate == 0)
        {
            // PV and FV: -(nper·pmt + fv or pv); PMT and NPER: -(pv + fv)/(nper or pmt).
            double sum = number is FunctionNumber.Pv or FunctionNumber.Fv ? arithmetic.Multiply(x[1], x[2]) : x[2];
            if (hasFourth)
            {
                sum = arithmetic.Add(sum, x[3]);
            }

            return ExcelArithmetic.Negate(number is FunctionNumber.Pv or FunctionNumber.Fv ? sum : arithmetic.Divide(sum, x[1]));
        }

        double onePlus = arithmetic.Add(rate, 1);
        if (number == FunctionNumber.Nper)
        {
            double c = start ? arithmetic.Multiply(onePlus, x[1]) : x[1];
            double lnRate = ExcelMath.Ln(ref arithmetic, onePlus);
            double denominator = arithmetic.Add(arithmetic.Multiply(x[2], rate), c);
            double numerator = hasFourth ? arithmetic.Add(-arithmetic.Multiply(x[3], rate), c) : c;
            return arithmetic.Divide(ExcelMath.Ln(ref arithmetic, arithmetic.Divide(numerator, denominator)), lnRate);
        }

        double g = arithmetic.Power(onePlus, x[1]);
        if (arithmetic.Failed)
        {
            // The power operator ends with its error (4a.00), so a g that overflows is #NUM! (`Calc Sweep`:
            // PV(0.1,32767,100) and PV(1E+100,10,100)).
            return g;
        }

        double k = arithmetic.Divide(arithmetic.Subtract(g, 1), rate);
        if (start)
        {
            k = arithmetic.Multiply(k, onePlus);
        }

        double result = number switch
        {
            FunctionNumber.Pv => arithmetic.Divide(hasFourth ? arithmetic.Add(arithmetic.Multiply(k, x[2]), x[3]) : arithmetic.Multiply(k, x[2]), g),
            FunctionNumber.Fv => hasFourth ? arithmetic.Add(arithmetic.Multiply(x[3], g), arithmetic.Multiply(k, x[2])) : arithmetic.Multiply(k, x[2]),
            _ => arithmetic.Divide(hasFourth ? arithmetic.Add(arithmetic.Multiply(x[2], g), x[3]) : arithmetic.Multiply(x[2], g), k),
        };
        return ExcelArithmetic.Negate(result);
    }

    // A result, or the error the formula's arithmetic flagged.
    private static Operand Settle(FormulaEvaluator e, double value)
        => e.Arithmetic.TakeError() is { } error ? Operand.Of(error) : Operand.Of(value);

    /// <summary>
    /// RATE (<c>4a.02</c>, <c>4a.04</c>): the rate at which FV(rate, nper, pmt, pv, type) comes to fv, found as IRR
    /// finds its rate. The guess defaults to 0.1.
    /// </summary>
    private static Operand Rate(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        // x is FV's arguments: the rate being tried, then nper, pmt, pv and type.
        Span<double> x = stackalloc double[5];
        x.Clear();
        var (periods, payment, presentValue, futureValue, type, guessArgument) = arguments;
        if (!TryNumberOr(e, periods, 0, out x[1], out var error) || !TryNumberOr(e, payment, 0, out x[2], out error)
            || !TryNumberOr(e, presentValue, 0, out x[3], out error) || !TryNumberOr(e, futureValue, 0, out double fv, out error)
            || !TryNumberOr(e, type, 0, out x[4], out error)
            || !TryNumberOr(e, guessArgument, arguments.Length > 5 ? 0 : 0.1, out double guess, out error))   // an empty guess is 0
        {
            return error;
        }

        bool start = type.IsGiven() && x[4] != 0;
        return FindRate(e, guess, static (ref ExcelArithmetic arithmetic, double rate, ref RateProblem problem) =>
        {
            problem.Arguments[0] = rate;
            return arithmetic.Subtract(AnnuityValue(ref arithmetic, FunctionNumber.Fv, problem.Arguments, hasFourth: true, problem.Start), problem.Target);
        }, new RateProblem(x, fv, start, null));
    }

    /// <summary>
    /// IRR (<c>4a.02</c>, <c>4a.03</c>): the rate at which the values' NPV is 0, from a guess that defaults to 0.1. The
    /// value it searches on is NPV's sum before its last division by 1 + rate (v₁ + v₂/g + …), which decides the path
    /// and when it stops.
    /// </summary>
    private static Operand Irr(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (values, guessArgument) = arguments;
        // A guess left out of IRR(values,) is 0, as in the annuity functions.
        double guess = arguments.Length > 1 ? 0 : 0.1;
        if (guessArgument.IsGiven() && !TryNumber(e, guessArgument, out guess, out var error))
        {
            return error;
        }

        // The values are read when the NPV is first worked out, after the guess is checked.
        if (NotAboveMinusOne(ref e.Arithmetic, guess))
        {
            return Operand.Of(ExcelError.Value);
        }

        // An error among the values is #VALUE! (4a.03), whatever the error; with no numbers among them, a cell of text,
        // a logical value or nothing, the search finds no rate, #NUM! (`Calc Sweep`: IRR(D3,0.1)).
        using var numbersLease = ScratchList<double>.Rent(out var numbers);
        if (!TryNumbers(e, arguments[..1], numbers, out _))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (numbers.Count == 0)
        {
            return Operand.Of(ExcelError.Number);
        }

        return FindRate(e, guess, static (ref ExcelArithmetic arithmetic, double rate, ref RateProblem problem)
            => DiscountedSum(ref arithmetic, rate, problem.Values!), new RateProblem(default, 0, false, numbers));
    }

    private ref struct RateProblem(Span<double> arguments, double target, bool start, List<double>? values)
    {
        public Span<double> Arguments = arguments;
        public readonly double Target = target;
        public readonly bool Start = start;
        public readonly List<double>? Values = values;
    }

    private delegate double RateFunction(ref ExcelArithmetic arithmetic, double rate, ref RateProblem problem);

    private static bool NotAboveMinusOne(ref ExcelArithmetic arithmetic, double rate) => ExcelArithmetic.Sign(arithmetic.Add(rate, 1)) <= 0;

    /// <summary>
    /// The secant search RATE and IRR share (<c>4a.02</c>): a rate of −1 or less as the guess is #VALUE!. f is worked
    /// out at the guess x₀ and at x₁ = x₀ ± 0.001 (towards 0 for f below 0), then the two points take turns: the older
    /// is replaced by x − (x − x_old)·f(x)/(f(x) − f(x_old)), from the newer point x. Where the two values of f are
    /// equal the older point first moves 0.001 towards the newer, and it is #NUM! if they are still equal. The search
    /// ends when |f| ≤ 0.0001, with #NUM! after 20 rounds of two steps or at a rate of −1 or less. Each value of f takes
    /// the arithmetic's flags with it: an overflow or a division by zero since the last one is that error.
    /// </summary>
    private static Operand FindRate(FormulaEvaluator e, double guess, RateFunction f, RateProblem problem)
    {
        ref var arithmetic = ref e.Arithmetic;
        if (NotAboveMinusOne(ref arithmetic, guess))
        {
            return Operand.Of(ExcelError.Value);
        }

        double step = 1 / 1000.0, tolerance = 1 / 10000.0;
        double x0 = guess;
        if (!TryEvaluate(ref arithmetic, f, x0, ref problem, out double f0, out var error))
        {
            return error;
        }

        double x1 = arithmetic.Add(ExcelArithmetic.Sign(f0) < 0 ? -step : step, x0);
        if (!TryEvaluate(ref arithmetic, f, x1, ref problem, out double f1, out error))
        {
            return error;
        }

        for (int round = 0; round < 20; round++)
        {
            // The older point x0 is replaced from x1.
            if (ExcelArithmetic.Sign(arithmetic.Subtract(f1, f0)) == 0)
            {
                x0 = arithmetic.Add(ExcelArithmetic.Sign(arithmetic.Subtract(x0, x1)) > 0 ? -step : step, x0);
                if (!TryEvaluate(ref arithmetic, f, x0, ref problem, out f0, out error))
                {
                    return error;
                }
            }

            if (!TrySecant(ref arithmetic, f, ref x0, ref f0, x1, f1, tolerance, ref problem, out bool found, out error))
            {
                return error;
            }

            if (found)
            {
                return Found(e, x0);
            }

            // Then x1 from x0.
            if (ExcelArithmetic.Sign(arithmetic.Subtract(f0, f1)) == 0)
            {
                x1 = arithmetic.Add(ExcelArithmetic.Sign(arithmetic.Subtract(x1, x0)) > 0 ? -step : step, x1);
                if (!TryEvaluate(ref arithmetic, f, x1, ref problem, out f1, out error))
                {
                    return error;
                }
            }

            if (!TrySecant(ref arithmetic, f, ref x1, ref f1, x0, f0, tolerance, ref problem, out found, out error))
            {
                return error;
            }

            if (found)
            {
                return Found(e, x1);
            }
        }

        return Operand.Of(ExcelError.Number);
    }

    // Replaces the older point with the secant from the newer one; #NUM! where f is the same at both.
    private static bool TrySecant(ref ExcelArithmetic arithmetic, RateFunction f, ref double older, ref double fOlder, double newer, double fNewer, double tolerance, ref RateProblem problem, out bool found, out Operand error)
    {
        found = false;
        double difference = arithmetic.Subtract(fNewer, fOlder);
        if (ExcelArithmetic.Sign(difference) == 0)
        {
            error = Operand.Of(ExcelError.Number);
            return false;
        }

        double shift = arithmetic.Divide(arithmetic.Multiply(arithmetic.Subtract(newer, older), fNewer), difference);
        older = ExcelArithmetic.Negate(arithmetic.Subtract(shift, newer));
        if (!TryEvaluate(ref arithmetic, f, older, ref problem, out fOlder, out error))
        {
            return false;
        }

        found = ExcelArithmetic.Sign(arithmetic.Subtract(Math.Abs(fOlder), tolerance)) <= 0;
        return true;
    }

    // f at a rate: the flags raised since the last value, its own arithmetic's included, make it an error.
    private static bool TryEvaluate(ref ExcelArithmetic arithmetic, RateFunction f, double rate, ref RateProblem problem, out double value, out Operand error)
    {
        value = f(ref arithmetic, rate, ref problem);
        bool failed = arithmetic.Failed;
        error = failed ? Operand.Of(arithmetic.Error) : default;
        arithmetic = default;
        return !failed;
    }

    private static Operand Found(FormulaEvaluator e, double rate)
        => NotAboveMinusOne(ref e.Arithmetic, rate) ? Operand.Of(ExcelError.Number) : Settle(e, rate);

    /// <summary>
    /// MIRR (<c>42.09</c>, <c>42.0a</c>, and the native callback 18 of <c>12.02</c> for each value): the values above 0
    /// discounted at the reinvestment rate and the rest at the finance rate, each by its own factor multiplied up for
    /// every value, P = Σ vᵢ/(1 + rr)ⁱ and N = Σ vᵢ/(1 + fr)ⁱ; then (−P·(1 + rr)ⁿ/(1 + rr)/N)^(1/(n − 1)) − 1 by the
    /// power operator. A value counts as above 0 when the top 16 bits of its double, taken as signed, are.
    /// </summary>
    private static Operand Mirr(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (values, financeRate, reinvestRate) = arguments;
        using var numbersLease = ScratchList<double>.Rent(out var numbers);
        if (!TryNumbers(e, arguments[..1], numbers, out var code))
        {
            return Operand.Of(code);
        }

        if (!TryNumber(e, financeRate, out double finance, out var error) || !TryNumber(e, reinvestRate, out double reinvest, out error))
        {
            return error;
        }

        ref var arithmetic = ref e.Arithmetic;
        double financeFactor = 1, reinvestFactor = 1, positive = 0, negative = 0;
        double financeGrowth = arithmetic.Add(1, finance), reinvestGrowth = arithmetic.Add(1, reinvest);
        foreach (double value in numbers)
        {
            if ((short)(BitConverter.DoubleToInt64Bits(value) >> 48) > 0)
            {
                positive = arithmetic.Add(arithmetic.Divide(value, reinvestFactor), positive);
            }
            else
            {
                negative = arithmetic.Add(arithmetic.Divide(value, financeFactor), negative);
            }

            reinvestFactor = arithmetic.Multiply(reinvestFactor, reinvestGrowth);
            financeFactor = arithmetic.Multiply(financeFactor, financeGrowth);
        }

        int n = numbers.Count;
        if (n >= 65536)
        {
            return Operand.Of(ExcelError.Number);
        }

        double ratio = arithmetic.Divide(ExcelArithmetic.Negate(arithmetic.Divide(arithmetic.Multiply(positive, reinvestFactor), reinvestGrowth)), negative);
        double power = arithmetic.Divide(1, n - 1);
        return Settle(e, arithmetic.Subtract(arithmetic.Power(ratio, power), 1));
    }
}
