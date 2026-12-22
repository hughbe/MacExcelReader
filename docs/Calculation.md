# How Excel 1.x calculates

The format records each formula's last result, but not how Excel worked it out. This records what Excel 1.00
calculates, as measured: 347 formulas in `tests/Data/calc-1.00.txt`, each with the exact double Excel stored
(samples `Calc 1`, `Calc 2` and `Calc 3`; a test checks the file against them). The library's `ExcelCalculator`
follows these rules; every formula Excel calculated in the samples comes out bit for bit but those listed in
`tests/Data/calc-differences.txt`, which its test keeps in step.

## Method

The formulas were built into two worksheets with `dumper sheet --worksheet`, each formula given `FF FF` at offset 8
of its record so that Excel 1.00 puts it on the list of formulas waiting to be recalculated when it opens the file
(spec §12.3), then opened and saved by Driver (docs/Testing.md). Marking the whole sheet as needing
recalculation instead (its state word 0x018 set to 1, `recalc 1` in the formula list) works as well (`Calc 3`). Two things that do not work: a macro sheet, whose
formulas Excel calculates only when they run as a macro, and CALCULATE.NOW on formulas that are not waiting.

Besides formulas written to test one function, random formulas nesting the functions in one another, of every type
and with arguments of the wrong type among them, were built from fixed seeds: 2,900 of the 1.00 functions calculated
by Excel 1.00 (`tests/Data/calc-random-1.00.txt` and `calc-random-s2-1.00.txt` to `calc-random-s4-1.00.txt`, `calc-random-s8-1.00.txt`; the
`Calc Random` samples), 600 each calculated by the French Excel 1.01, 1.03 and 1.04 (`calc-random-s7-1.01.txt`,
`calc-random-s5-1.03.txt`, `calc-random-s6-1.04.txt`) and 2,356 of the 1.5 functions
calculated by Excel 1.5 (`calc-random-1.5.txt`, `calc-random-s16-1.5.txt` to `calc-random-s18-1.5.txt`). `ExcelCalculator`
gives every one as Excel did but lookups that read memory and a `PPMT` that takes an earlier formula's payment
(Excel bugs); those it did not at first led to the
rules on lookups, `AND` and `OR`, `TEXT`, `NPV`, overflow, `INDEX` with 0, powers of negative zero, `SEARCH`, `LOG`,
1.03's `DATE` and date parts, `COUNT` of number text, and the French `DOLLAR` and logical values below. They also showed that a branch `IF`
does not take must still pass over its array constants: their elements are stored after the formula in order, so
the next array would otherwise read the skipped one's.

A sweep then gave every worksheet function, in each argument in turn, each of 52 values: numbers at the edges of a
word, a long and a double (0, ±0.5, 255, 32767, 32768, 65536, 2³¹, ±1E+300), text that does and does not read as a
number, logical values, errors, cells of each kind, ranges, unions, intersections, arrays and an empty place, with
the other arguments a working call's; and every operator each of 16 operands (`dumper calc-sweep`, docs/Testing.md).
Excel 1.00 calculated 11,729 such formulas (`Calc Sweep 01`–`118`) and Excel 1.5 16,320 (the 1.5 `Calc Sweep 01`–`164`).
`ExcelCalculator` gives every one as Excel did but three that read memory (Excel bugs); the 400 it did not at first
led to the rules on arguments below, and to the limits of `ROUND`, `DATE`, `MID`, `REPT`, `FIXED`, the lookups,
`INDEX`, the database functions, `LINEST`, `PV` and `NPER`, and Excel 1.5's text functions. Then 1,000 random formulas
of each release's functions nested three deep from the sweep's values (`calc-sweep --random`, seeds 9 and 19;
`tests/Data/calc-fuzz-s9-1.00.txt` and `calc-fuzz-s19-1.5.txt`, the `Calc Fuzz` samples) differed in nine: they showed
that an error in an earlier argument comes before a later one's refusal, the order of `TEXT`'s and the database
functions' arguments, and that `TREND` and `GROWTH` compare shapes first; the other two are a `CELL` that reads the
harness's window and a flag `LOGEST` leaves set for the next formula (Excel bugs). A second round of 3,000 each (seeds
10 and 20, `calc-fuzz-s10-1.00.txt` and `calc-fuzz-s20-1.5.txt`) differed in eighteen, and the probes that followed
(`Fuzz Questions`, `2` and `3`, in 1.00, 1.01, 1.03, 1.04 and 1.5) settled what lay behind them: the negative zero of a
`-0` constant, `VALUE` of a number, an overflow inside a function, a lookup over a single value, `REPLACE`'s errors,
and dates and times with a sign or a separator around them. All now agree but the harness's `CELL`. A third round of
4,000 each (seeds 11 and 21, `calc-fuzz-s11-1.00.txt` and `calc-fuzz-s21-1.5.txt`) differed in two, and their probes
(`Long Number Text`, `Commas 1.5`, `If Array Condition`, `Array To Reference Argument`, `Index Row Choose`) showed that
number text may be any length, how Excel 1.5 reads commas, and the arrays `INDEX` and `CHOOSE` return and the
arguments that refuse them. A fourth of 5,000 each (seeds 12 and 22, `calc-fuzz-s12-1.00.txt` and
`calc-fuzz-s22-1.5.txt`) differed in Excel 1.5 only in the harness's `CELL`, and in Excel 1.00 in five: a lookup over
an error (`Match After Dollar`), a `MATCH` whose type was −0 (`Match Negative Zero`), and two of Excel's bugs, the
`LOGEST` flag and `LOOKUP` reading past a result.

## Arguments

The function table gives each argument a set of kinds it takes (spec §15.3): number, text, logical, reference,
array.

* An empty place, as in `COUNT(,1)`, is the first kind its argument takes: 0 for a number, empty text for text, FALSE
  for a logical value, and #VALUE! for an argument that takes none of those. So `COUNT(,1)` is 2, `IF(TRUE,,2)` 0,
  `FIXED(1234.5,)` rounds to no decimals and `TEXT(1234.5,)` is empty text. `DCOUNT`'s field, flagged in the table to
  mean left out when empty, and the arguments of a macro-only function stay empty.
* A plain value, not a reference or an array, where an argument takes only references or arrays (`LOOKUP`'s vectors,
  `IRR`'s and `MIRR`'s values, `LINEST`'s y and x, `ROWS`) refuses the call: an error is the result and anything
  else #VALUE! (`LOOKUP(2,3,F1:F3)`), unless an earlier argument was given an error, which comes first:
  `LOOKUP(#N/A,E1:E3,"x")` is #N/A (`Calc Fuzz S9`). `MATCH`, `HLOOKUP` and `VLOOKUP` take a plain value as their array to search
  but find nothing in it: an error is the result, text that is not a number #VALUE!, and anything else #N/A once
  `HLOOKUP`'s and `VLOOKUP`'s index, given as a plain value, has been read: `VLOOKUP(3,3,#DIV/0!)` is #DIV/0! and
  `VLOOKUP(3,3,"a")` #VALUE!, where `VLOOKUP(3,3,0)` is #N/A and `VLOOKUP(3,"x",#DIV/0!)` #VALUE! (`Fuzz Questions`).
  An error there is the result before anything else is read: `HLOOKUP(2,#N/A,#DIV/0!)` and `MATCH(2,#N/A,#DIV/0!)`
  are #N/A (`Match After Dollar`).
* An array that a function gives back (`IF` or `CHOOSE` with an array of conditions or indexes, `INDEX` of one row)
  where an argument takes values and references but no array (`N`'s, `T`'s and the IS functions' value, the database
  functions' field and criteria) refuses the call with #VALUE!: `N(IF({1,2,3},5))`, `ISNUMBER(CHOOSE({1,2},5,6))` and
  `DSUM(J1:L5,IF({1,2},"Price"),J1:J2)`. An array constant there is already its first element, so `N({1,2,3})` is 1
  and `DSUM(J1:L5,{3,2},J1:J2)` reads field 3; an argument that takes values alone takes the first element of either
  (`LEN(IF({1,2,3},"ab"))` is 2). `If Array Condition`, `Array To Reference Argument`, Excel 1.00 and 1.5.
* A number a function takes as a count or place is cut toward zero to a word, a 16-bit signed integer, in one of two
  ways. The word routine (`13.0f` in 1.00) takes the floor and holds it within −32768 to 32767, as commands do
  (Command macros, below); the interpreter's own conversion drops the sign, holds the magnitude at 65535 and reads it
  as signed (Dates and times). A place worked out from such a word is a word too, so it can wrap negative:
  `VLOOKUP(3,K2:L5,32767)` is the table's first column plus 32766, which wraps past the sheet's columns, passes the
  test against the table's last column and names no cell, so it is 0 (Lookups, below).

## Numbers

* The four operators give exactly the IEEE double result: `0.1+0.2` is `3FD3333333333334` (0.30000000000000004,
  shown as 0.3), `100*1.1` is 110.00000000000001 and `1-0.9` 0.09999999999999998, bit for bit what any IEEE double
  arithmetic gives. Excel's floating point runs in the p-code interpreter's own operations (`fadd`, `fmul`, …); it
  does not call the Macintosh's SANE package.
* `^` (`4a.00`) takes a power of ±0.5 as the square root, multiplies out a whole power by repeated squaring, and
  works out any other as exp(|y|·ln x), a negative x then being #NUM!; a negative power is the reciprocal of the
  positive one, or 0 where that overflowed. So `2^0.5*2^0.5` is 1.9999999999999996, `SQRT(2)` (one low, below)
  squared, where a correctly rounded power gives 2.0000000000000004; `(-2)^2` is exactly 4 and `2^-1074` is 0. `0^0`
  and a negative number to a fractional power are #NUM!; only positive zero counts as zero there, so the negative
  zero of a `-0` constant (Excel bugs) or of Excel 1.5's `TRUNC(-0.3)` gives `(-0)^0` 1, while `0*-1` is positive
  zero and `(0*-1)^0` #NUM! (`Index Zero`, the same in 1.00, 1.04 and 1.5). `-2^2` is 4 (the minus binds first) and `2^3^2` is 64 (left
  to right).
* No result is outside the normal double range: overflow (`2^1023*2`, `1E308*10`, `EXP(710)`) is #NUM!, and
  underflow (`2^-1074`, `1E-308/1E10`) is 0, with no denormals. `1/0` and `0/0` are #DIV/0!. The error is the result
  of the operator or function that overflowed, so the formula goes on from it: `ISERROR(2^1023*2)` and
  `ISERROR(TEXT(NPER(-0.05,1,100,0,1),"0.00"))` are TRUE, `TYPE(2^1023*2)` is 16, and `#N/A&NPER(0.01,0,0)` is #N/A,
  the first operand's error (`Calc Types`, Excel 1.00 to 1.5); so are `ISERROR(STDEV(-1E+300,2,0.5))`, where the sum
  of squares overflows, and `#VALUE!&STDEV(-1E+300,2,0.5)` #VALUE! (`Fuzz Questions 2`). `LOGEST` alone leaves the
  flag set past its own result (Excel bugs).
* A product with a zero operand, or a quotient with a zero dividend, is +0 whatever the signs (CODE 1 `0x20fe`,
  `0x2222` in 1.00), and a sum with a zero operand is the other one, the second when both are zero, so `0+-0` is −0
  and `-0+0` +0; a difference negates its second operand first as the interpreter does (below), which makes either
  zero +0, so `-0-0` and `(-0)-(-0)` are +0 (`Fuzz Questions 2`, `3`). `IPMT(0,1,3,1000)` is 0, not −0 (`Functions
  1.5 Math`).
* Excel folds a minus sign into a number constant, so `-0` is negative zero (Excel bugs), which no operation makes
  (`0*-1` and `-A1` of 0 are +0). It is text `-0` (`-0&"x"` is `-0x`, `LEN(-0)` 2), sorts just below +0 (`(-0)<0` is
  TRUE, `0=(-0)` FALSE, `MAX(-0,0)` +0 and `MIN(0,-0)` −0), and passes through `IF`, `CHOOSE` and `SUM`, which starts
  from its first number and keeps that one's zero (`SUM(-0)` and `SUM(-0,-0)` −0, `SUM(0,-0)` +0). `SIGN(-0)` and
  `INT(-0)` are −1 (Excel bugs); `ROUND`, `ABS`, `MOD` and `^1` give +0, and `VALUE(-0)` reads its text `-0` as +0. A
  lookup looks for +0 instead, finding +0 but not −0: `MATCH(-0,{0,1},0)` is 1 and `MATCH(0,{-0,0},0)` 2. The same in 1.00 to 1.5 (`Fuzz Questions 2` and `3`).
* Excel never makes an infinity or a NaN, but it calculates with one a file holds (spec §12.1) by reading the
  exponent field `0x7FF` as a number, so +∞ is 2¹⁰²⁴ and a NaN (1 + its fraction)·2¹⁰²⁴. Each operation checks the
  range only as it packs its result (CODE 1 `0x2096` in 1.00): a result with that exponent or more is #NUM!, so
  `∞*1` and `NaN*1` are #NUM!, but `∞*0.5` is 2¹⁰²³, `∞-∞` 0 and `∞/∞` 1. A zero operand makes a product 0 and a
  zero dividend a quotient 0 before anything else (`∞*0` is 0, `0x20dc`, `0x2200`). An addition returns the larger
  operand unpacked when the other is zero or 55 or more binary places smaller (`0x1f5a`; a subtraction flips the
  second operand first), so `∞+1` is ∞ and a NaN plus 1 the same NaN, while `∞+1E300` is #NUM! (`NaN Cells`).
  `ROUND` rounds the 14 digits of such a number and does not check the range: `ROUND(∞,0)` is 1.7976931348623E+308,
  `ROUND(∞,-300)` 1.79769313E+308, `ROUND(∞,-307)` 2^1024 times 1.001 (18E307, again with the exponent field `0x7FF`),
  and `ROUND(∞,-309)` and `ROUND(NaN,-309)` 0. `INT` and `ABS` keep the infinity or NaN, and `FIXED`, `DOLLAR` and
  `TEXT` of one are #VALUE! (`NaN Rounding`).
* The built-in functions are Excel's own code and are not correctly rounded: `SQRT(2)` is one unit in the last place
  low (`3FF6A09E667F3BCC`), `EXP(1)` one high, `ATAN(1)*4` and `ATAN2(1,1)` two high. Against correctly rounded
  results (`Calc 3`), `LN` and `LOG10` were exact in all 14 cases, `EXP` in 8 of 9, `SQRT` in 3 of 7 (the others
  one low), and `SIN`, `COS`, `TAN`, `ATAN`, `ACOS` and `ASIN` within 2 units for arguments up to 3.
* `SQRT` (`49.00`) estimates √x to 32 bits in integer arithmetic (a linear guess from the top 16 bits of the
  mantissa, refined by Newton steps in 16-bit division, the last dividing all of it), then takes one Newton step in
  doubles, (x/g + g)/2. That gives every `SQRT` the samples hold, the ones a unit low among them.
* `SIGN` goes by the sign bit (`2f.03`): `SIGN(0)` is 0, but `SIGN(-0)` is −1. The interpreter's own sign test
  (`fsign`, CODE 1 `0x22ea` in 1.00) takes the top 16 bits as a signed word, so it too finds −0 negative.
* Negation (`fneg`, CODE 1 `0x22fe`), for the minus sign and inside the functions, flips the sign bit only when the
  top 16 bits are not 0, so `-A1` of 0 or of −0 is 0 and no result Excel works out is −0.
* `LN` (`49.01`) is Cody and Waite's: x = f·2ⁿ with f in [√½, √2), ln f = z + z·w·A(w)/B(w) for z = 2(f − 1)/(f + 1),
  w = z², worked out with extra precision (z again from f and z split into their leading bits and the rest) and
  n·ln 2 added in two parts, 0.693359375 and −2.1219444005469058E−4. `LOG10` is `LN` times log₁₀ e (`2f.02`).
* `EXP` (`49.02`) is Cody and Waite's too: n the nearest whole number to x/ln 2 (halves away from zero), g = x − n·ln 2
  with ln 2 in the same two parts, then (½ + g·P/(Q − g·P))·2ⁿ⁺¹ with w = g². Above 709.78… it overflows (#NUM!),
  below −708.39… it is 0, and below 2⁻⁵⁴ it is 1.
* `SIN`, `COS` and `TAN` (`49.03`–`49.05`) all go through a tangent: the argument (halved for `SIN` and `COS`) less
  the nearest multiple q of π/2, with π/2 in two parts, 1.5707855224609375 and 1.0804333959119231E−5, which is the
  "more precise π"; its tangent t from (r + r·w·A(w))/(1 + w·B(w)), and −1/t for an odd q. `SIN` is 2/(t + 1/t),
  `COS` 1 − 2/(1 + 1/t²) and `TAN` t, so a reduced argument of 2²⁶ or more is #NUM!: `TAN` from 2²⁶, `SIN` and
  `COS` from 2²⁷. Below 2⁻²⁸ `SIN` is x and `COS` 1.
* `ATAN` (`49.06`) is Cody and Waite's: past 1 it takes 1/|x|, past 2 − √3 it reduces again, then a rational
  approximation and π/6, π/2 or π/3 added back. `ATAN2(x,y)` (`4a.05`) is atan(y/x), plus π when x is negative (−π
  when y is too), ±π/2 on the y axis and #DIV/0! at the origin. `ASIN` (`4a.08`) is atan(x/√((2 − (1 − x))(1 − x)))
  with Excel's `SQRT`, ±π/2 at ±1; `ACOS` is π/2 less it. These give every one of the 138 math results in
  `calc-1.00.txt` bit for bit, and all 877 of `calc-math-1.00.txt` (the `Calc Math` samples): each function over
  wide ranges of arguments, near multiples of π/2 and the limits, and powers whole, fractional and half.
* `SIN(PI())` is 1.2246402351403E-16 where the double π gives 1.2246467991473532E-16, so the argument is reduced
  with a π more precise than a double; `COS(PI()/2)` is exactly 2^−52 and `TAN(PI()/2)` 16331326887777000. The
  reduction loses accuracy as the argument grows, `SIN(1E5)` 10 units out and `COS(1E8)` 189, and from somewhere
  between 1E8 and 1E9 the result is #NUM! (`SIN(1E9)`, `COS(1E9)`, `TAN(1E9)`).
* `ROUND` rounds half away from zero on the decimal value: `ROUND(2.5,0)` 3, `ROUND(-2.5,0)` −3, `ROUND(1.005,2)`
  1.01 and `ROUND(2.675,2)` 2.68, though neither is exactly representable. A fractional count of digits is
  truncated: `ROUND(15,-1.5)` is 20. The decimal value is Excel's 14-digit conversion, so digits past it are lost
  first: `ROUND(1E15+0.5,0)` is 1E15. The count (`2f.04` in 1.00) is a word: 32768 or more overflows and stands for 100
  places, so `ROUND(2.567,32768)` is 2.567; −32768 or less leaves nothing, so `ROUND(2.567,-1E+300)` is 0; and the
  digits kept, the count plus the number's decimal exponent, are a word too, so `ROUND(2.567,32767)` wraps and is 0
  (`Calc Sweep`). `INT` rounds down (`INT(-2.7)` is −3).
* `MOD` (`2f.05`) works out f = ⌊x/y⌋, splits y into its leading 26 bits yh and the rest yl so that f·yh is exact,
  and gives (x − f·yh) − f·yl: so `MOD(100,0.000001)` is 4.5251888174114E−15, not 0. It takes the sign of the
  divisor: `MOD(-7,3)` is 2 and `MOD(7,-3)` −2. A quotient of 2²⁷ or more is #NUM!:
  `MOD(134217727,1)` is 0 and `MOD(134217728,1)` #NUM!, `MOD(100,0.000001)` works and `MOD(100,0.0000001)` does
  not, and so do `MOD(1E20,7)`, `MOD(1E10,3)` and `MOD(1E15+1,7)` (`MOD Limit`).
* `PV`, `FV`, `PMT` and `NPER` (`2f.08`–`2f.0c`) work out g = (1 + rate)ⁿ with the power operator and
  k = (g − 1)/rate, times (1 + rate) for payments at the start; then PV = −(k·pmt + fv)/g, FV = −(pv·g + k·pmt),
  PMT = −(pv·g + fv)/k and NPER = ln((c − fv·rate)/(c + pv·rate))/ln(1 + rate) with c = pmt, times (1 + rate) at the
  start. A g that overflows ends the function with #NUM! (`PV(0.1,32767,100)`, `PV(1E+100,10,100)`). NPER's
  ln(1 + rate) of a rate of −1 or less raises the flag and leaves 1 + rate as it is (`49.01` tests the sign and
  exponent first), and NPER divides by it at the end, so `NPER(-1,-100,1000)` is #DIV/0! and `NPER(-2.5,-100,1000)`
  #NUM! (`Calc Sweep`). `NPV` (`42.00`, the callbacks 20 and 12 of `12.02`, `42.01`) is (v₁ + v₂/g + v₃/g² + …)/g, the factor
  built up by repeated multiplication. As in `SUM`, a reference or an array gives only its numbers, while a value
  given directly is converted (`NPV(0.1,TRUE)` and `NPV(0.1,"1")` count 1, `NPV(0.1,"a")` is #VALUE!); with no
  numbers at all `NPV` is 0, or #DIV/0! at a rate of −1 (`Calc Types`). `VAR` (`42.08`) adds up Σx and Σx² as it goes and gives (Σx² − (Σx)²/n)/(n − 1), 0 if that is
  negative; `STDEV` is its square root.
* `SUM` of one argument, which the compiler writes as an attribute (spec §15.2), takes only numbers given directly in
  Excel 1.5: `SUM(TRUE)`, `SUM(FALSE)`, `SUM("3")` and `SUM(IF(TRUE,TRUE))` are #VALUE!, where `SUM(TRUE,1)` is 2 and
  `SUM("3",1)` 4. Excel 1.00 to 1.04 convert the value as `SUM` of more arguments does (1 and 3). A reference or an
  array gives only its numbers in every release (`Sum One`, `Sum Match` in `Lookups`).
* `RATE` and `IRR` (`4a.02`) share a secant search. A guess (0.1 if left out, 0 if its place is empty) of −1 or
  less is #VALUE!. f is worked out at the guess x₀ and at x₁ = x₀ ± 0.001, minus for f(x₀) below 0; then the two
  points take turns, the older replaced by x − (x − x_old)·f(x)/(f(x) − f(x_old)) from the newer x. Where the two
  values of f are equal the older point first moves 0.001 towards the newer, and it is #NUM! if they are still
  equal. The search stops at the first |f| ≤ 0.0001, and is #NUM! after 20 rounds of two steps or at a rate of −1
  or less. Each value of f is checked for an overflow or a division by zero since the last one, which is #NUM! or
  #DIV/0!. So `RATE(10,-100,1000)` is 6.99E−9, not 0, and `RATE(360,-599.55,100000)` (about 0.005) is #NUM!.
* `RATE`'s f is FV(rate, nper, pmt, pv, type) − fv (`4a.04`), and `IRR`'s is NPV's sum before its last division,
  v₁ + v₂/g + … (`4a.03`), so its search stops on a smaller f than NPV's and goes another way: `IRR` of
  `{-5000,1000,0,-50}` from 0.2 is #NUM!, where a search on NPV would find a rate of 5.6E7. Any error among `IRR`'s
  values is #VALUE!; text and logical values in an array or a range are left out, and with no numbers at all, as in
  `IRR(D3,0.1)` of a text cell, `IRR` is #NUM! (`Calc Sweep`).
* `MIRR` (`42.09`, `42.0a`, and callback 18 of `12.02` for each value) discounts each value by its own factor,
  multiplied up for every value: those whose top 16 bits are above 0 by 1 + rr, P = Σ vᵢ/(1 + rr)ⁱ, and the rest,
  0 and −0 among them, by 1 + fr, N = Σ vᵢ/(1 + fr)ⁱ. It is then (−(P·(1 + rr)ⁿ/(1 + rr))/N)^(1/(n − 1)) − 1, by the
  power operator: #DIV/0! with nothing at or below 0 or with one value, −1 with nothing above 0, and the values'
  first error if they hold one.

## Dates and times

* Serial numbers are days from 1 January 1904 (0), up to 31 December 2040: `DATE(2040,1,1)` is 49674 and
  `DATE(2041,1,1)` and `DATE(1903,12,31)` are #NUM!. From Excel 1.03 a year of 2040 with a month past February, or
  February with a day past 6, is #NUM! too (`Date Limits`, the same in 1.5; 1.01 as 1.00). `DATE` (`2f.0e`, `11.20`) adds 1900 to any year below 1904,
  moves the year by (month − 1)/12 truncated (so month 0 stays 0), and counts a day past 28 on from the 1st; it then
  asks the Macintosh ROM's Date2Secs for the seconds since 1904, which counts the days in a 16-bit word and the
  seconds in 32 bits, both wrapping, and turns the seconds back into days, taking a count past 2³¹ as 24,855 days on.
  That is where its odd dates come from ([Excel bugs](ExcelBugs.md)). `TIME` (`2f.0f`) is #NUM! for any negative
  part, carries seconds into minutes and minutes into hours, and wraps the hours at 24.
* `DAY`, `MONTH`, `YEAR`, `WEEKDAY`, `HOUR`, `MINUTE` and `SECOND` (`09.1b`, `2f.10`) add half a second to the
  serial, convert it to seconds without its sign and split them with the ROM's Secs2Date. Excel 1.03 (`07.1b` in
  1.03) drops the sign before adding the half second, so a negative serial gives its magnitude's parts there:
  `HOUR(-2.5)` is 11 in 1.00 and 1.01 (2.5 less half a second) and 12 from 1.03 (`Date Parts Negative`). The interpreter's conversion of a number to
  a whole number drops its sign and holds it at 65535, read as a signed word: `DAY(-1)` is 1, `DATE(1984,1,-1)` is
  1 January 1984, `DATE(1904,1,65535)` has day −1, and `DATE(1984,1,65536)` and `DATE(1984,1,1E+300)` are
  `DATE(1984,1,65535)` (`Calc Sweep`). `TIME`'s parts are held at 32767 and its carries are 16-bit words, so
  `TIME(100000,0,0)` is 7:00 and `TIME(0,32767,32767)` #NUM!. These give all 694 formulas of
  `calc-dates-1.00.txt` (`Calc Dates 01`–`07`): `DATE` over a grid of years, months and days in and out of range,
  `TIME` at its limits, and every date part of serials around 0, 2³¹ and 2³² seconds.
* A month or day past the end rolls over (`DATE(1984,13,1)` is 1 January 1985, `DATE(1984,2,30)` 1 March 1984).
* `TIME(25,0,0)` wraps to 1:00; a negative time is #NUM!. `HOUR`, `MINUTE` and `SECOND` round the time to the
  nearest second first, so 0.999995 (23:59:59.57) is 0, 0 and 0, and half a second is 1 second.
* `WEEKDAY` counts from Sunday = 1; day 0 is a Friday (6).
* See [Excel bugs and quirks](ExcelBugs.md) for the dates Excel gets wrong.

## Text and conversion

* Text is at most 255 characters, and longer is cut short: `REPT("x",300)` gives 255, and so do a join
  (`LEN(REPT("a",200)&REPT("b",100))`, Excel 1.00 and 1.5) and REPLACE and SUBSTITUTE (`Joins and Times`,
  `Functions 1.5 Edges`).
* Typed dates and times (FORMULA's typed values, `VALUE`, `DATEVALUE` and `TIMEVALUE`) are read as numbers of up to
  four digits and words: a month's name, the start of its full name three letters or more (`Jan`, `Janu`, `Sept`,
  `January`, any case; `Ja`, `Janx` and `Januaryx` are none, `Month Spellings`), or AM or PM or the start of either
  (`1:30 A`, `1:30 p`; `Typed Date Code`). VALUE, arithmetic and a database's criteria read every form as FORMULA does
  (`Value Typed`, `Arithmetic Typed`, `Criteria Typed`), in every release. A date runs from 1 January 1904 to 6
  February 2040, where the Macintosh's date routines end, a year of one or two digits in the 1900s (`Joins and
  Times`, `Functions 1.5 Info` and `Edges`). The formats typed dates and times get are under FORMULA below.
* Excel 1.00 reads the text in one pass (`11.1d` in 1.00; `Typed Entries`, `Text Around Times`, `Time Then Date`,
  `Typed Date Code`). The separator after a number puts it in a group: `/`, `-` or `,`, or spaces and a month's name,
  the date; `:`, or spaces and AM or PM, the time. Spaces followed by a number or the end of the text continue the
  group the number is in and close it, so a number that opens a group needs a separator: `Jan 31, 1984`, `Jan 31,84`,
  `31 Jan` and `1:30 5/6/84` are read, `Jan 31 1984` and `31 Jan 1984` are text. Spaces may come anywhere (`" 1:30"`,
  `1:30PM`), but a full stop, or any other character, makes the text no date (`12:00:30.5`).
  * In the date, a first number from 1 to 12 is the month and a larger one the day (d-mmm); then come the day and the
    year. A month's name may come first, or after a number, which then becomes the day (`1-Jan`). Three numbers are
    m/d/yy (`1/31/84`, `1-3-84-`, `1/3/084`); a month given as a number needs a day and a year, so two numbers are no
    date (`1/31`). A month's name needs a day or a year: with no year, a number after it is the year (`Jan 31` is
    January 1931, `Feb 30` February 1930) and one before it a day in the clock's year (`31 Jan`).
  * In the time the numbers are the hour, to 23, then the minute and the second, each to 59 (`24:00` and `1:75` are
    text; `1:30:` is 1:30). AM or PM needs an hour to 12 (`13:30 PM` is text) and may be followed only by the date's
    separators: `5/6 1:30 PM-5` is 6 May 1905 at 1:30 PM, where `5/6 1:30-5` is text.
* Excel 1.01 and later read the text as up to seven tokens, each followed by a separator (`11.20` in 1.01, `0f.20` in
  1.04, `14.21` in 1.5; `Time Then Date`, `Text Around Times`, `Month Spellings`, `Typed Date Code`, `Typed Time
  Range`); an eighth refuses it (`1/3/84 1:30-1-3-84`).
  * A token is a number of up to four digits, three or four worth 100 or more (`1/3/084` and `1:30-0001` are text,
    `1:30-0100` 1:30); a month's name; or AM or PM after spaces (`1:30PM` is text). Spaces where a token should start
    make one with no value, and the numbers and words after it then fall one place behind the separators: `1:30- 5`
    and `1:30 - 5/6` are text. The text may end in spaces but not start with them (`" 1:30"` is text, `" 5"` a number).
  * A separator is spaces, `/` or `-`, `:`, `, ` (the long date's, read from the system's international resources),
    or nothing before a letter or digit. Anything else is no date: `Jan 31,1984`, `1:30,5/6` and `1:30--` are text.
  * The time starts at the first token followed by `:` and runs over those followed by `:`, then one more; if that is
    a word it is AM or PM and the hour must be to 12. The token before the time must be followed by spaces, and no
    `:` may follow the time (`1:30 AM PM` takes `PM` as the last token, so `AM` becomes the seconds; see below).
  * The date is the tokens before the time, or after it when the time starts the text; tokens after a time that
    follows the date are not read (`5 1:30 6`, `1-3 1:30-5/6` and `5/6/84 1:30-5` give only the date before the
    time). A single token is no date and adds nothing: `1:30-9999`, `1:30 Jan`, `1:30:Jan` and `1:30-` are 1:30. A date
    is two or three tokens, followed by spaces or nothing (`1-3-84-` and `1:30-5/6-` are text): three numbers joined
    by `/` or `-` are m/d/yy; with a month's name, a `, ` after the first or second token makes month, day and year
    (`Jan 31, 1984`; `31 Jan, 1984` is text); otherwise a month's name and a number are mmm-yy (`Jan 31` is January
    1931, `Feb 30` February 1930, `1:30 Jan 5` January 1905), and a number, a month's name and a number a day, a
    month and a year (`31 Jan 1984`, `31-Jan`).
* Excel 1.03 (1.04 and 1.5 the same) adds three forms:
  * Two numbers joined by `/` or `-` are m/d in the clock's year when they are a day (`1/31`, `1:30-5/6`, `12 AM-5/6`,
    `12 AM 5/6`), otherwise m/yy (`5/32` May 1932, `12/99`, `1/1984`; `5/0` and `13/32` are text).
  * A month's name and a number to 31 are that day in the clock's year (`Jan 31`, `1:30 Jan 5`); a day past the
    month's end is text (`Feb 30`, `Sept 31`).
  * A minus sign straight before a date or time makes it negative: `-1-3` is −(3 January), `-1:30 PM` −0.5625,
    `-1-3 1:30` and `-1:30-5/6` a negative date and time, where `- 1-3`, `--1-3` and `+1-3` are text (`Fuzz Questions
    2` and `3`).
* Excel 1.01 and 1.03 take any number of months' names and AMs or PMs, Excel 1.04 one of each. A word's value takes
  the place of a number: a month's is its number negated, AM's −22 and PM's −21 (Excel bugs). In 1.03 `Jan Feb` is
  January's day −2, 29 December of the year before. A word read as a minute is signed and one read as a second an
  unsigned 16-bit number: `12 AM PM` is 12:00 less 22 minutes, `1:30 AM PM` 13:30 and 65,514 seconds and `1:30 PM AM`
  1:30 and 65,515 (`Typed Date Code`, `Typed Time Range`).
* Excel 1.01 to 1.04 count a time's parts as they are, rolling over into the next units: `24:00` is 1,
  `1:75` 2:15 and `1:30:99` 1:31:39. Excel 1.5 refuses an hour past 23 and a minute or second past 59, as 1.00 does
  (`Typed Time Range`).
* `VALUE` and arithmetic accept number text in any form Excel can enter: `"1,234"`, `"$5"`, `"12%"`, `"1E3"`,
  `" 12 "`, `"(5)"`, dates and times (`VALUE("1/2/84")` is 29221). Like a typed constant (spec §15.4), the text is read to 14
  significant digits, the rest dropped: `VALUE("123456789012345678")` is 123456789012340000 (`Typed Numbers`). Other text is #VALUE!, as is text in `AVERAGE` or `MAX`.
  `VALUE` of a number takes it as text, General's 14 digits, and reads that back, so `VALUE(1/3)` is 0.33333333333333
  and `VALUE(2/3)*3` 2.0000000000000098 (`Fuzz Questions`).
* Joining a number to text formats it as General (`"a"&1/3` is `a0.33333333333333`); TRUE joins as `TRUE`. A logical
  value becomes text under the names of the functions TRUE and FALSE (spec §15.3), so the French 1.01's join as `VRAI`
  and `FAUX`, here and wherever a function takes it as text (`Calc Random 1.01 S7`).
* `MID` from position 0 or with a negative length is #VALUE!; past the end it is empty. `MID`'s start and length and
  `REPT`'s count are #VALUE! when negative, −0.5 among them, or 32768 or more (`REPT("ab",32767)` is 255 characters,
  `Calc Sweep`).
* `VALUE` of an empty cell is #VALUE! (`Calc Sweep`).
* `FIXED(0.5,0)` is `1`; `DOLLAR` puts a negative in parentheses. The function table gives them the built-in formats 4
  and 6 (spec §7), `#,##0.00` and `$#,##0.00;($#,##0.00)`, with as many decimals as asked, so the French 1.01's
  `DOLLAR` takes its own format 6: `DOLLAR(-100)` is `-100.00 $` (`Calc Random 1.01 S7`). As in `TEXT`, a result
  past 255 characters is #VALUE! (`FIXED(1E+300,1)`, `FIXED(1234.567,255)`, `Calc Sweep`).
* `TEXT` reads its value first, so an error there comes before anything wrong with the format (`Calc Fuzz S9`). It
  takes a logical value as its format in no release, and a number as its text, which Excel 1.00's compiler
  refuses when it holds a digit outside a placeholder: `TEXT(1234.5,0)` is `1235` in every release, `TEXT(1,5)` is
  `5` in 1.01 and later and #VALUE! in 1.00 (`Calc Sweep`). A point with no digit placeholders still prints, so
  Excel 1.5's `TEXT(1234.5,2.5)` is `2.5`. Up to Excel 1.04 it formats only a number: TRUE and FALSE as 1 and 0 (from a
  cell too), text that reads as a number (`TEXT("1/2/84","0")` is `29221`) and an empty cell as 0; other text, `""`
  among it, is #VALUE!. Excel 1.5 formats text that reads as a number too, but gives other text back unchanged and a
  logical value as `TRUE` or `FALSE`, whatever the format (`Calc Types`).
* Excel 1.00's format compiler takes as literals only its separators (space, `(`, `)`, `+`, `,`, `-`, `/`, `:`), so a
  format with any other character outside quotes is #VALUE! in `TEXT` (`TEXT(12,"0 kg")`, `TEXT(1,"5")`). Excel 1.01
  and later take any character that is not part of a format as a literal (`12 kg`, `5`); a format letter still has
  to make a format, so `TEXT(12,"y")` and `TEXT(12,"0E")` stay #VALUE!. The French 1.01 has its own letters (spec
  §7), `a` for the year and `j` for the day: `TEXT(12,"ddd")` is `ddd` and `TEXT(12,"y")` `y`, and `abc`, `a0.0`
  and `AB` are #VALUE!, a single `a` being no year (`Text Formats Plain`, Excel 1.00, 1.01 and 1.03).
* `TEXT` (`43.00`) compiles its format text with the compiler in a mode (`g0826`) that takes neither the word
  General nor a `*` fill, so `TEXT(x,"General")`, `TEXT(x,"General;@")` (1.5 as well) and `TEXT(x,"0*-")` are
  #VALUE!. It then formats as a cell does, and is #VALUE! where the value's section is a date Excel cannot show
  (2³² seconds from 1904 or more, so 50039 in `m/d/yy`; a negative date is its magnitude with a minus sign) or the
  result passes 255 characters (`1E+300` in `0`). This gives all but five of the 1,770 `TEXT` results Excel
  calculated in the samples. The other five are padded thousands formats with an exponent, whose digit count Excel
  takes from a byte an earlier `TEXT` call left on the stack (Excel bugs); the library takes it as 0.

## NOW and RAND

* `NOW` (`2f.11`) reads the Macintosh's clock, whole seconds since 1904 in local time, and converts them as `DATE`
  does: it never has a fraction of a second. The calculator reads `TimeProvider`'s local time.
* `RAND` (`2f.0d`) calls the Toolbox's `Random` (the Mac Plus ROM at `0x839C`): the seed times 16,807 modulo
  2³¹ − 1, worked out in 16-bit parts, whose low 16 bits are the result, −32,768 taken as 0. Excel takes the word
  unsigned and divides it by 65,536, so `RAND` runs from 0 up to 1 in steps of 1/65,536. QuickDraw sets the seed to
  1 when Excel starts, and it carries on from one document to the next: the first `RAND` after starting is
  0.2564544677734375 (16,807/65,536). The calculator keeps the seed in `RandomSeed` (`Rand Now 1`, `Rand Now 2`).

## Links to other documents

An external reference (`CASHBUDGET!$B$18`, `SUM(CASHBUDGET!$B$35:$B$41)`, `VLOOKUP(PartNo,INVENTORY!$A$13:$D$28,2)`)
reads the other document's cells, and a name after the `!` is that document's name, worked out there (spec §15.4).
Excel reads a closed document's values from its file as they were saved, and an open one's as they are now; the
calculator reads the linked document's cells as they hold now, through `DocumentResolver`, and a formula whose
document it cannot get keeps its saved result. The entry `00` (`!A1`) and an empty name are the document itself.
Microsoft's samples check it: all 153 formulas of `QUARTER TEMPLATE`, `QUARTER3`, `BREAKEVEN` and `INVOICE TEMPLATE`
that link to `GREAT BRITAIN`, `WEST GERMANY`, `AUSTRALIA`, `JAPAN`, `CASHBUDGET` and `INVENTORY` give the results
Excel 1.5 saved.

## Function macros

A call to a function macro (`'COMMISSION MACROS'!Bonus(SALES)`, spec §15.4) runs its macro sheet from the cell the
name points at, down the column, working out each formula in turn; a cell without one, blank or constant, is passed
over. A formula entered with a function Excel does not have is such a call, to a name added undefined as a name typed
in a formula is (spec §11), and its value is the name's #NAME? until the name is defined (`Clip Shown`: Excel 1.00,
which has no CHAR, enters `="a"&CHAR(9)&"b"` so, and adds the name `CHAR`). The rules are the same in Excel 1.00, 1.03 and 1.5 (`Function Macros`, with the macro sheet `FM saved`):

* `ARGUMENT(name, type)` binds the name to the call's next argument: a value of a kind the type accepts (1 number,
  2 text, 4 logical, added together; 7 when left out) as it is, anything else converted to the first accepted kind
  it can be or #VALUE! (`"5"` is 5 for type 1, `"abc"` #VALUE!, TRUE 1). A range is its cell in the caller's row or
  column first, so `Sq(T1:T3)` beside none is #VALUE!. An argument left out is #N/A; extra ones are passed over. An
  error passes through. A reference from the calling sheet given to type 8 leaves the name as it was (#N/A).
* `RESULT(type)` sets the result's type, the same way: `RESULT(1)` makes a text result #VALUE!.
* `RETURN(value)` ends the run with that value. With no `RETURN` before the sheet's last row the result is #N/A.
* `GOTO(cell)` carries on from that cell; inside `IF` only when the condition takes it.
* Each formula's cell keeps its result after the run, and each name its binding, from one call to the next, so a
  macro that reads another's cell sees the last call's value. Calls nest, on the same sheet or another.
* `RETURN` of a reference: as a value, the call gives the cell in the caller's row or column of the macro sheet's
  range (`RETURN(Z1:Z3)` called from row 2 is Z2's value, from row 18 #VALUE!). Under `RESULT(8)` a call taken whole
  (`SUM(…)`'s argument) gives the same cells on the calling sheet instead: `SUM(Fn())` with `RETURN(Z2:Z4)` adds the
  caller's Z2:Z4. `ARGUMENT(name,8)` binds a reference from the macro sheet itself (a call from another macro).
* `HALT()` ends the run: the call is #N/A. An error in a step does not stop it.
* `SET.VALUE(cells, values)` gives the macro sheet's cells values, formula cells too, which they keep for later
  calls; `CALLER()` is the calling cell, and #REF! in a macro started as a command (`Macro Sweep`).
* `OFFSET(reference, rows, columns)` moves a reference, a range as a whole, the counts rounded down
  (`OFFSET(!D1,0.5,0)` is D1, `OFFSET(!D2,-0.5,0)` D1); past the sheet's edge it is #REF!.
  `ABSREF("R[1]C:R[2]C", reference)` reads R1C1 text relative to the reference's first cell, #REF! for text that is
  no reference or a reference left out, and `RELREF(reference, relative to)` writes it (`R[2]C:R[3]C`), a union's
  areas joined by commas. RELREF of two references on different documents is #VALUE! (`RELREF(E2,!D1)`, `Macro
  Sweep`), and of two on the same one, the active sheet included, is not (`RELREF(!D1,!R2)` is `R[-1]C[-14]`,
  `Macro Probes`). A value given for a reference is #VALUE! in ABSREF and RELREF, and an error is passed on, RELREF's
  first argument's first (`RELREF(IF(TRUE,#N/A),IF(TRUE,#DIV/0!))` is #N/A). `DEREF(reference)` is its value, a
  range's cell in the formula's row or column, 0 for an empty cell; DEREF of any other value is #VALUE!, an error
  passed on (`DEREF(IF(TRUE,1))`, `Macro Probes`, Excel 1.00 and 1.5).
* `GET.FORMULA(cell)` gives its formula as R1C1 text relative to the cell (`=R[-5]C+R2C26` for `=Z1+$Z$2` in Z6,
  a positive offset with no plus sign, `RC[4]`, unlike SYLK's `RC[+4]`), a
  constant as its text and an empty cell as empty text; an error given in place of the cell is passed on
  (`GET.FORMULA(#N/A)`, `Macro Sweep`). Excel 1.5 reads text as FORMULA.GOTO does, R1C1 relative to the active cell
  (`GET.FORMULA("R[1]C[1]")` from R2 reads S3), where 1.00 gives #VALUE! (`Text Values`, `Macro Probes`). A cell of an array formula gives the array's formula
  without its braces, relative to the array's first cell (`=R1C2:R3C2*2` for each cell of `{=B1:B3*2}` in A1:A3),
  and a cell of a table `=TABLE(,R1C7)` (`Formula Gaps`). Excel 1.00 writes a number constant in General; Excel 1.5
  writes one in a date or time format as its formula bar shows it: the date as `m/d/yyyy` when the number has whole
  days or no fraction, the time as `h:mm:ss AM/PM` when it has a fraction, two spaces between (`1/2/1984`,
  `12:00:30 PM`, `1/3/1904  12:00:00 PM` for 2.5 in d-mmm-yy), a negative number with `-` before its magnitude's
  text (`-1/6/1904` for −5 in m/d/yy), and a number past the last date (3000000) in General. `GET.NAME(name)` gives a definition the same way
  (`=R1C11`), or the value `ARGUMENT` bound (`=7`); a name with no definition is an error.
* `SET.NAME(name, value)` defines a name on the macro sheet and gives TRUE: a reference as an absolute one
  (`=R1C25:R2C25` for `Y1:Y2`), one on another document as an external reference to it (`='Test:IW'!R1C5` for
  `!$E$1`), and any other value as that value, worked out at the time (`Y1+Y2` is `=7`), numbers to their last
  digit. With no value the name is deleted, so formulas using it are #NAME?. A name that reads as a reference (`r`,
  `r2`) is refused: an error, and the name stays as it was (Excel 1.5, `Macro Open Items`). A union is defined as its
  areas joined by commas, on the macro sheet or another document, and an array as an array constant
  (`SET.NAME("nm",{1,2;3,4})` is `={1,2;3,4}`, `Macro Sweep`). A function macro that sets a name sees
  it at once (`SET.NAME("sn7",v*2)` then `RETURN(sn7+1)` gives 11 for 5). `STEP()` shows Excel's single-step dialog
  and changes nothing.

Checked in Excel 1.00 (`Macro Functions` and `Macro References`, each folder with its macro sheet `FM saved`;
`SET.NAME` in `Macro Info`, below).

Excel 1.5 adds loops and more functions that read references and documents, checked in command macros run on a
worksheet (`Macro Loops`, with its macro sheet `LM saved`, and `Macro Get`, with `GM saved`):

* `FOR(counter, start, end, step)` runs the cells down to its `NEXT()` while the counter has not passed `end`, NEXT
  adding `step` (1 if left out; down for a negative one, by halves for 0.5). A loop that starts past its end is
  skipped. The counter is a name on the macro sheet holding its value (spec §11), so it ends a step past `end`
  (6 after 1 to 5), and NEXT reads it back (`67.09` in 1.5): a counter defined as one whole number (`1E`) or one
  double (`1F`) takes the step in place, and anything else ends the loop, so SET.NAME of it to 2 inside 1 to 3 makes
  the loop go on from there. A name that reads as a reference, in A1 or R1C1 style (`r`, `r2`, `C3`), cannot be a
  counter: Excel refuses it (`15.08`), no loop starts, the run goes on into the body once, and its NEXT is an
  error. A NEXT or BREAK with no loop is an error, and the run goes on.
  `WHILE(test)` runs to its `NEXT()` while the test is TRUE, skipping when it starts FALSE. `BREAK()` leaves the
  innermost loop, carrying on after its NEXT. Loops nest; a NEXT is matched to its FOR or WHILE down the column.
* `REFTEXT(reference, a1)` gives a reference as absolute text, R1C1 style (`R1C25:R2C25`) unless `a1` is TRUE
  (`$Y$1:$Y$2`), a union's areas joined by commas (`$D$1,$E$1`), with the document's name in front once when it is
  on another (`LW!R1C5`, `Worksheet5!$D$1,$E$1`, `Macro Sweep`).
* `TEXTREF(text, a1)` reads reference text, R1C1 style unless `a1` is TRUE, relative parts from the formula's own
  cell (`R[1]C` in D12 is D13), whole rows too, `R` and `C` alone the cell's own row and column (`TEXTREF("C")` in
  column B is column B, `Macro Probes`), on another document when the text names one (`LW!R1C5:R2C6`).
  Text naming no reference, `!R1C5` included, is #REF!. `INDIRECT(text, a1)` reads it A1 style unless `a1` is
  FALSE and gives its value: a range beside neither the formula's row nor column is #VALUE!, so
  `SUM(INDIRECT("Y1:Y3"))` is #VALUE!.
* `GET.DEF(definition, document)` gives the name defined as the R1C1 text (`R1C25`, `=R1C25` or `5`), on the macro
  sheet or the document named; #NAME? when none is.
* `GET.CELL(type, reference)` reports the reference's first cell, the active cell with none (a reference left empty,
  `GET.CELL(1,)`, is #VALUE!, `Macro Sweep`): 1 its reference as
  text (A1 or R1C1 as the workspace shows them, with the document's name when on another: `GW!$E$3`, `$Y$1`), 2 its
  row, 3 its column, 4 its value's type as TYPE gives it, but 256 for an empty cell, 5 its value (0 when empty), 6
  its formula as text in the workspace's reference style (`=$B$1:$B$3*2` for an array cell, `=TABLE(,G1)` for a
  table's), a constant as GET.FORMULA gives it (`4`, `hi`, `1/2/1984`), 7 its number format's text, 8 its alignment
  (1 General to 5 Fill), 9 to 12 its left, right, top and bottom borders, 13 shading (always FALSE: Excel 1.x has
  none), 14 locked, 15 hidden, 16 its column's width in characters, the pixels less 5 over the width of `0`
  rounded (spec §6: 150 pixels is 21, 76 and 78 are 10, under 5 is 0), 17 the row height in pixels, 18 and 19 the
  standard font's name and size, 20 bold, 21 italic, 22 and 23 underline and strike-through (always FALSE). Any
  other type is #VALUE!.
* `GET.DOCUMENT(type, name)` reports a document, the active one with no name (`4e.01` in 1.5); a name that is no
  open document, or one left empty (`GET.DOCUMENT(3,)`), is #N/A (`Macro Sweep`): 1 its name, 2 its folder
  (`Test`; #N/A for a document NEW made and nobody saved), 3 its kind (1 worksheet, 2 chart, 3 macro sheet), 4
  whether it has changed since it was saved (a sheet saved needing recalculation has, once opened, spec §6;
  SET.VALUE's values do not count), 5 whether it is read-only, TRUE for a document never saved, 6 a password and 8 protected windows (always FALSE), 7 whether its contents are protected, 9 to 12
  the first and last rows and columns its cells use, 13 how many windows it has, 14 the calculation mode (1
  automatic, 2 automatic except tables, 3 manual), 15 iteration, 16 its most iterations, 17 its largest change, 18
  remote references updating (always FALSE), 19 precision as displayed, 20 the 1904 date system (always TRUE), 21
  and 22 the standard font's name and size, 23 to 26 its bold, italic, underline and strike-through (FALSE). Any
  other type is #VALUE!.
* `GET.WINDOW(type, name)` reports the window named, or the active window with no name: 1 its title, 2 its number, 3 to 6 its place and size (its saved
  content rectangle's left + 1, top − 17, width, and height + 18 for the title bar: `MOVE(30,60)` and
  `SIZE(300,200)` leave left 29, top 77, right 329, bottom 259), 7 hidden (always FALSE), 8 formulas shown, 9
  gridlines, 10 headings, 11 zeros (always TRUE), 12 its gridline colour (0 automatic, else the colour from 1, spec
  §13), 13 and 14 its first column and row showing, 15 and 16 its last column and row showing with the fraction of
  them that shows (3.4266666666667). Rows: the pane's height, the window's less the 14 pixels of the horizontal
  scroll bar and the heading row when headings show, over the row height, after the top row (11.923076923077 for
  a 200-pixel window). Columns: the widths from the first column added up to the pane's right edge, the window's
  width less the 15 pixels of the vertical scroll bar, the last counted with the fraction that shows (Excel takes
  the macro sheet's widths here, [Excel bugs](ExcelBugs.md)). A split window gives 13 to 16 as an array, one value
  for each pane: upper left; upper right, or lower left when it is split only across; lower left; lower right. A
  left pane's columns run from the headings to the vertical split, a right pane's from 4 pixels past it (the split
  bar) to the width less 15; an upper pane's rows from the heading row to the horizontal split, a lower pane's from
  4 pixels past it to the height less 15. A 493 × 274 window split at 253 and 90 gives last columns 3 and 5.96 and
  last rows 6 and 18.769230769231 (`Split Windows`). With its panes frozen a window counts as one pane, the upper
  left, and 13 to 16 are single values (9, 6, 11 and 9 for panes frozen at J10 after `SPLIT(3,4)`, `Formula
  Gaps`). A split hidden because the window is too small (spec §13) still makes panes: the first ones reach across the
  window, and the hidden ones' last column or row is their first. `4e.01` in 1.5 counts the panes from the split widths the window keeps, which freezing clears. 17 the active pane
  (from 1), 18 and 19 whether it is split into left and right or upper and lower panes. A name is read as text, an
  error passed on and a range of cells #VALUE!; it matches a window's title in any case, with or without its window
  number (`WORKSHEET2`, `Worksheet2:1`), and a name that is no open window gives 0 whatever the type, the title and
  the logical values too (`GET.WINDOW(1,"nowhere")` and `GET.WINDOW(8,1)` are 0). A name left empty
  (`GET.WINDOW(3,)`) reads the name the last call was given again, which Excel keeps from call to call: 0 before any
  call named one, a window after a call that named it (`Get Window Names` and `Get Window Missing`, 1.5).
* `GET.WORKSPACE(type)` reports Excel itself: 1 `Macintosh`, 2 its version (`1.5`), 3 fixed decimals (0), 4 whether
  references show R1C1 style, 5 to 7 the scroll bars, status bar and formula bar showing (TRUE), 8 remote requests
  (FALSE), 9 the alternate menu key (#N/A), 10 the mode (0 while a macro runs), 11 and 12 the workspace's place
  (0), 13 the screen's width and 14 the workspace's height, the screen's less the menu bar, the formula bar and
  MESSAGE's line when it shows (`0f.14` in 1.5; 305 pixels on a Mac Plus, 288 with the line), 15 3, 16 and 17 the memory free and in all, 18 a maths coprocessor, 19 a mouse
  (TRUE). Past their last types, all three are #VALUE!.
* `WAIT(time)` pauses until a time; the runner does not wait.

The runner answers GET.CELL whole, and GET.DOCUMENT, GET.WINDOW and GET.WORKSPACE from the document and the
`Windows` it is told about, a document it has edited counting as changed and one NEW made as read-only, and what only the
Mac knows (a document's folder, the screen, memory and a coprocessor) from the `Mac` the host fills in; a
fact left out is not carried out.

The macro sheet has to be open: Excel 1.00 names a document from another disk with its volume (`Test:FM saved`),
so a link without it gives #REF! there ([Excel bugs](ExcelBugs.md)). The calculator runs the macro sheet
`DocumentResolver` gives.

## Command macros

`ExcelMacroRunner` runs a command macro the way a function macro runs (above), with commands that change the
documents. `!A1` references in the macro are to the active document. Checked in Excel 1.00 (`Command Macros`, with
its macro sheet `CM saved`, run with `RUN` on the worksheet in `tests/Data/Command Macros Input`):

* `SELECT(cells, active cell)` selects cells on the active document; the active cell is the first of the selection
  unless given, taken by its row and column alone, so one given on another document is the same cell of this one,
  and with the cells left out (`SELECT(,!D1)`) the selection stays and the active cell moves (`Macro Sweep`). `ACTIVE.CELL()` and `SELECTION()` are references to them. In Excel 1.00 to 1.04 a union or
  intersection a macro works out on a worksheet, in SELECT or any other function, grows the sheet's cells in use to
  its areas, which a single range does not; Excel 1.5 does not, and no release grows a macro sheet for a union of
  its own cells (spec §6.1, `Union Growth`).
* `FORMULA(value, cells)` enters into the active cell only, whatever the selection. Excel 1.5 adds the cells to
  enter into, a reference or R1C1 text read from the active cell as FORMULA.GOTO reads it (`FORMULA(44,"R[2]C[2]")`
  from R2 enters at T4); anything else, or text naming no cells, is #REF!: FORMULA enters at their first cell, on
  whichever document they are, and FORMULA.FILL and FORMULA.ARRAY take them in place of the selection (`Macro Sweep`,
  `Macro Probes`). An array is entered as the formula of its constant in each of the three, so `FORMULA({1,2;3,4})`
  enters `={1,2;3,4}` and FORMULA.ARRAY makes an array formula of it (`Array Entry`, `Macro Probes`). Text starting `=` is a formula in R1C1
  style whatever the reference style: `R2C3` absolute, `R[-1]C` relative to the cell, a part left out the cell's own
  (`=R[-1]C+1` in C3 is `=C2+1`); A1 references in it are refused, and the cell is left as it was
  (`=$C$2*2`). Text the compiler refuses, A1 references, an incomplete formula (`=1+`, `=SUM(1`) or a function
  that is not for the document (a macro sheet's, `=DOCUMENTS()`, on a worksheet; spec §15.3), gives #VALUE! and
  changes nothing, in FORMULA, FORMULA.FILL, FORMULA.ARRAY and DEFINE.NAME alike, in Excel 1.00 and 1.5
  (`Uncompilable Text`). A formula naming another document adds it to the sheet's list of external documents as the
  formula names it, `Test:UP` for `'Test:UP'!R1C1` (spec §10), and grows it if it is an open worksheet, as typing
  does (spec §6.1, `Other Sheet` samples). Other text is read as a typed entry: a number, TRUE or FALSE in any case, an error value (`#n/a`,
  `Sort` samples), a date or time (Text and conversion, below), or else text. A number or logical value given as such
  is entered as it is. Typed, a number is (`Typed Entries`): in parentheses or after a sign, negative or not, then a
  dollar sign, or after it a sign, each followed by any spaces (`- 5`, `$ 5`, `$-5`, `($5)`; `-(5)` is text); then
  digits with commas anywhere among them (`1,23` is 123; Excel 1.5 takes a comma only before three or more digits, so `1,23`
  is text and `1,2345` 12345, `Commas 1.5`), a decimal point and an exponent, however long the text (255 digits are
  a number, `Long Number Text`); then, without a dollar
  sign, a percent sign after any spaces (`5 %`; `5%%` and `$12%` are text). A dollar sign gives it the built-in format
  `$#,##0 ;($#,##0)`, or `$#,##0.00 ;($#,##0.00)` when typed with a decimal point (`$5.00`, `$5.`); a percent sign
  `0%`, or `0.00%` with a decimal point (`12.0%`, `1.5E1%`); a number otherwise General, commas or none. These
  formats go only into a General cell: a cell with a number format of its own keeps it (`1d.02` in 1.00, the store
  typing, FORMULA and Paste share; `Clip Shape`, where `1/2/84` pasted over `0.00` shows 29221.00). A date or
  time gets the built-in format of the form it was typed in (`Typed Formats`): `1/2/84` m/d/yy, `1-Jan-84` and
  `Jan 31, 1984` d-mmm-yy, `1-Jan` d-mmm, `Jan-84` mmm-yy; `12:00` h:mm and `12:00:30` h:mm:ss, each with AM/PM when
  typed with it (`12:00 PM`, `3 PM`); a date with a time, in any of these forms, m/d/yy h:mm. The later releases'
  forms (above) take the same formats: `31 Jan 1984` d-mmm-yy, and from 1.03 a month and a day `Jan 31` d-mmm; two
  numbers `1/31` are m/d/yy in 1.03 and d-mmm from 1.04 (`Typed Entries 1.01`, `1.03`, `1.5` and the `Typed Formats` and
  `Typed Entries 2` of each; `Intl Probe 2` in 1.03 and 1.04). The French 1.01 enters its own names for the logical values, `vrai` and `faux` in any
  case, and keeps `true` as text. Empty text empties the cell and keeps its formats (`Name Removal`), and
  FORMULA.FILL and FORMULA.ARRAY of empty text empty every cell (`Clear Fill`, `Macro Probes`).
* `DEFINE.NAME(name, refers to)` defines a name on the active document, as an absolute reference (`=$D$1`), R1C1
  formula text (A1 text such as `"=$D$2"` gives #VALUE!, `Recalculation` R08) or a value, and with no refers-to as
  the selection, each of its ranges (`=$D$1,$F$3`; `Define Shape`, `Macro Probes`); `DELETE.NAME(name)` leaves
  the name with no definition, so formulas using it are #NAME?, and gives TRUE for a name the document lacks. Text
  that is not a name (`99`, `""`) or an error gives either #VALUE! (`Reference Arguments`, `DEFINE.NAME(#N/A)`), and
  so do `DELETE.NAME()`, DEFINE.NAME of empty text, and DEFINE.NAME with a third argument, a macro's type, on a
  worksheet, even one left empty (`DEFINE.NAME("nm",!D1,)`, `Macro Sweep`), once the refers-to is read:
  `DEFINE.NAME("nm",D6,D6)` is #REF! for the macro sheet's cell (`Macro Probes`). A name left undefined is saved while a
  formula or another name's definition uses it, and the five built-in names always are; once nothing uses it, it is
  gone from the file, the formulas' name tokens renumbered (spec §11; `Name Removal`: `Used`, deleted, then its
  formula cleared, in Excel 1.00 and 1.5). The runner removes such names when it saves
  (`ExcelDocument.RemoveUnusedNames`).
* `CLEAR(1)` empties the selection, `CLEAR(2)` resets its formats (General, left as the type gives, not bold or
  italic) and keeps the values, and `CLEAR(3)` clears its formulas and values and keeps the formats, as `CLEAR()`
  does (`Macro Sweep`).
  `CALCULATE.NOW()` recalculates.
* `ERROR`, `ECHO`, `MESSAGE` and `BEEP` change nothing; a macro called by name (`=Sub()`) runs in turn.
  `COPY.PICTURE()` puts a picture of the selection on the clipboard, so what COPY or CUT put there is gone. `UNDO()`
  takes back the last command (Undo, below).
* A command takes most of its numbers as a word, through one routine (`15.0b` and `13.0f` in 1.00): the number's
  floor, held within −32768 to 32767, then checked against the command's range, the setting kept when the argument is
  left out. So `ALIGNMENT(1.5)` is `ALIGNMENT(1)` and `CLEAR(2.5)` `CLEAR(2)`, `CLEAR(0.5)` and `PRINT(2,-0.5)` give
  #VALUE! (−0.5 is −1), and `PRINT(1,1,1,32768)` prints 32767 copies. ALIGNMENT, CLEAR, NEW, FONT's size,
  PASTE.SPECIAL, SORT, DATA.SERIES, CALCULATION, INSERT and EDIT.DELETE's direction, FORMULA.FIND, SAVE.AS's type,
  the scroll commands, MOVE, SIZE, COPY.CHART, ALERT, PRINT and PRINTER.SETUP take them so, in 1.00 and 1.5 alike
  (`Word Arguments`); a number out of range gives #VALUE! and changes nothing.
* A command given an error where the function table's argument type takes none (spec §15.3) gives #VALUE!, whatever
  the error, and is not carried out (`Error Arguments`: every command the runner carries out, given `#N/A`, `NA()` or
  `#DIV/0!`, in Excel 1.00 and 1.5). LINKS, FILES and DIRECTORY, which only read, give the error back as worksheet
  functions do (the eighth byte of each entry in 1.00's function table, PCOD 0 at `0x1B8C`, is `0x22` for LINKS,
  WINDOWS and DOCUMENTS, `0x1c` for the commands, and `0x20` for ERROR and ECHO). Where the argument takes errors the command carries on: DEFINE.NAME's value defines the name as `=#N/A`.
* Excel converts each argument given to a command to the types its function table entry takes (spec §15.3) before
  the command runs, so text that is not a number, where only a number or logical value will do, gives #VALUE! even
  for an argument the command never reads: `STYLE("a")`, `PRECISION("a")`, `CALCULATION(1,"a")`, `MOVE("a",5)`,
  `ERROR("a")`. A number where a logical value is wanted is TRUE unless 0, so `STYLE(99)`, `DISPLAY(99)` and
  `PROTECT.DOCUMENT(99)` give TRUE. Beyond that (`Command Arguments`: the commands the runner carries out, given
  numbers out of range and text, on Constant Cells in Excel 1.00 and 1.5):
  * A protected document refuses SORT, EXTRACT, DATA.DELETE, TABLE, COLUMN.WIDTH, PASTE.SPECIAL, DEFINE.NAME and
    DELETE.NAME with #VALUE! (each tests protection first: `2c.02`, `4c.15`, `4c.14`, `4b.05`, `07.1e`, `3e.02` and
    `14.11` in 1.00). DATA.FIND, EXTRACT and DATA.DELETE give #VALUE! when the document has no `Database` or no
    `Criteria` name (`4c.13`), or one that names no cells, as after EDIT.DELETE deleted its cells (`Macro Fuzz`).
  * SELECT, FORMULA.GOTO, SORT's keys, TABLE's inputs and COLUMN.WIDTH's columns read a reference through one routine
    (`61.10`): a reference, or text as an R1C1 reference relative to the active cell or a name, a number or logical
    value taken as its text. Text naming no cells gives #REF! (`SELECT(99)`, `SORT(1,"a")`, `TABLE(99)`,
    `COLUMN.WIDTH(12,"a")`), before the command looks at anything else. SELECT's active cell given as text counts
    from the selection's first cell: `SELECT("R1C1:R2C2","R[1]C[1]")` makes B2 active (`Reference Arguments`, on
    Constant Cells unprotected, in Excel 1.00 and 1.5).
  * A SORT key outside the selection gives #VALUE! (`2c.03`), and so does PASTE.SPECIAL with nothing copied. SORT
    reads each key, then checks its order is 1 or 2, before it checks any key against the selection, so a later key
    that names no cells gives #REF! even after an earlier one outside the selection (`Macro Sweep`), and an order
    out of range #VALUE! before a later key that names none (`SORT(1,!D1,100,"x")`, `Sort Order`, `Macro Probes`).
  * Cells on another document, the macro sheet's own among them, give SELECT, DEFINE.NAME, SORT's keys and TABLE's
    inputs #REF!, while COLUMN.WIDTH takes their columns on the active document (`Other Documents`:
    `COLUMN.WIDTH(12,$A$1)` of the macro sheet sets column A). DEFINE.NAME given a union defines the name as it
    (`=$A$1,$B$2`). Both releases agree.
  * `FONT("Nowhere",10)` gives #VALUE! for a font the System lacks, and FONT's size is a word from 4 to 127; a name
    left out keeps the standard font (`FONT(,10)`, `Macro Sweep`), and a size left out the standard size
    (`FONT("Geneva")`, `Macro Fuzz`).
    `CREATE.NAMES` with labels and nothing left to name, as from a single cell, gives #VALUE!. A width over 765
    pixels gives `COLUMN.WIDTH` #VALUE!; Excel 1.00 reads its columns first, so `COLUMN.WIDTH(255,-1)` is #REF!,
    and Excel 1.5 checks the width first, so it is #VALUE! (`Ref Args`, `Macro Probes`).
  * `CALCULATION` looks at the maximum iterations (a word from 1 to 32767) and the maximum change (a number not below
    0) only with iteration on, given or already set: `CALCULATION(1,FALSE,0)` gives TRUE (`27.07`). A count that
    passes is kept even when the change then gives #VALUE!.
  * `DELETE.FORMAT` of text Excel 1.00 does not take as a format (`99`, `"a"`) gives #VALUE!, and so does any format
    the document lacks, the built-in ones among them (`DELETE.FORMAT("0.00")`). Excel 1.5 takes both as formats,
    gives #VALUE! for a built-in one however typed (`DELETE.FORMAT(0)`), and TRUE for another the document lacks,
    removing nothing. Left out or empty, it removes nothing and gives TRUE (`Macro Sweep`).
  Examples: `FORMULA("N"&GET.NAME("gone"))` leaves the cell as it was, and so does `FORMULA(G5)` with G5
  holding `#REF!`, a reference the argument takes as its value (`Open Commands`).

The editing commands were checked the same way (`Editing Commands`: the macro sheet `EM saved`, its `Edit1` run on
`tests/Data/Editing Fill Input` to give `Editing Fill` and its `Edit2` on `Editing Insert Input` to give
`Editing Insert`):

* `FILL.DOWN()` copies the selection's top row into each row below it, and `FILL.RIGHT()` its left column across,
  with the formats. A copied formula's relative references move by as many rows and columns as the cell did
  (`=$D$1+D1` filled right from F1 is `=$D$1+E1` in G1); absolute ones stay. A reference moved off the sheet is
  #REF! (`=J1+1` in J2 copied to J1 is `=#REF!+1`).
* `COPY()` remembers the selection and `PASTE()` copies it, formats and all, into the selection (`3e.0d` in 1.00).
  Each way, a selection one cell across takes one copy, running on from it, and a larger one must hold a whole
  number of copies, which fill it (E1 pasted on Q1:Q3 fills all three); otherwise, or when the copy would run off
  the sheet, `PASTE()` gives #VALUE! and pastes nothing (Excel's alert: "Copy and Paste areas are different
  shapes"; `Paste Fewer Rows Than Copied`, `Paste Rows Not Whole Copies`). Empty cells copy as empty.
* `CUT()` then `PASTE()` moves the cells to the selection's first cell, leaving the source empty, and every
  reference to an area inside what was cut moves with it: `=SUM(M1:M3)` and `=M2` become `=SUM(O5:O7)` and `=O6`
  when M1:M3 is moved to O5. A reference reaching outside what was cut moves each of its two corners that was cut,
  and is then the box around them (Excel bugs): `A3:A5` with A4:A6 cut to H7 is `A3:H8`, and `A4:A6` with A3:A5
  cut to H7 is `A6:H8` (`Array Editing` P13, I15). An intersection Excel keeps in memory (spec §15) has its areas
  worked out again from the moved references (`SUM(A3:A5 A4:A6)` in I15 keeps H7:H8).
* `INSERT()` with whole rows or columns selected inserts that many before the first, and `EDIT.DELETE()` deletes
  them, moving the cells after them. With cells selected, `INSERT(1)` shifts the cells to their right across and
  `INSERT(2)` those below down, only in the selection's rows or columns, and `EDIT.DELETE(1)` and `(2)` shift them
  back. Every reference to cells that move follows them, in formulas and in names: an area grows when cells are
  inserted inside it (`=SUM(D1:D5)` with a row inserted at 3 is `=SUM(D1:D6)`), shrinks when some of its cells are
  deleted (`Rng`, `$D$3:$D$5`, with row 2 deleted is `$D$2:$D$4`) and is #REF! when all of them are; a formula in a
  deleted cell goes with it. With cells shifted, an area that reaches outside the shifted rows or columns does not
  move. With cells selected and no direction, INSERT and EDIT.DELETE shift the way the Insert and Delete dialogs
  offer (`4d.08` in 1.00): when both ways would move cells in use, across for a selection taller than it is wide and
  down otherwise; else the one way that moves cells (below, or to the right); else down for INSERT and across for
  EDIT.DELETE. An insertion that would push cells in use off the sheet both ways gives #VALUE! (`Macro Sweep`).
  INSERT shifting across, whole columns included, inserts only as many columns as the selection has that are not
  hidden (width 0; `4d.02` in 1.00); with all of them hidden it changes nothing and gives FALSE in Excel 1.5, a value
  left over from memory in 1.00 ([Excel bugs](ExcelBugs.md); `Insert Hidden`, `Macro Probes`).
* `FORMAT.NUMBER(text)` gives the selection that format: one of the built-in formats when it is one (`0.00`), one
  the document has, or else a new one added to the document (`0.0%`). `STYLE(bold, italic)` sets or clears the two
  styles, and `ALIGNMENT(n)` aligns as General, left, center, right or fill for 1 to 5. `FORMAT.NUMBER()` and
  `ALIGNMENT()` change nothing and give TRUE (`Macro Sweep`).

What Excel has open was checked the same way (`Macro Info`: the macro sheet `IM saved`, its `Info` run on IW, which
links to `Zed saved`, `Alpha saved` and `IM saved`, with Driver and Excel's `Worksheet1` open too; the runner
learns what is open from `ExcelMacroRunner.Windows`):

* `WINDOWS()` gives the windows' titles front to back as one row, the active document's first and `Worksheet1`, the
  first opened, last; `DOCUMENTS()` gives the open documents in name order (`Driver`, `Test:Alpha saved`, …,
  `Worksheet1`). Excel 1.00 names a document with its volume.
* `LINKS(document)` gives the names of the documents a document links to, in the order its external-document table
  lists them (spec §8), leaving out its entries for itself and the active sheet; with no argument, the active
  document's. A document with no links, or one that is not open, gives #N/A.
* Excel 1.5's `FILES(path)` gives the names of the files in a folder as one row, in the File Manager's order (on a
  flat MFS disk, the order the files were put on it), and `DIRECTORY(path)` makes a folder the current one, the one
  the Open dialog starts in, and gives the current folder's path (`68.16`, `68.1c` and `68.1d` in 1.5; `Files And
  Folders`, run on the harness's MFS disk, `Test`). The File Manager's part, what a folder holds and which folder a
  path names, the runner asks of the host (`ExcelMacintosh.ListFolder` and `CurrentFolder`):
  * FILES splits its text at the last colon: the folder is what comes before, with the colon (`Test:`, `:Old:`, `::`),
    relative to the current folder, and none is the current folder; the pattern is what comes after, matched against
    all of each name with `?` and `*` as wildcards and case ignored, as the criteria match (`fe0?` lists `FE01`
    to `FE09`). With no argument, or empty text, the pattern is `*`. Folders and invisible files are left out. No match,
    a folder there is none of, or nothing after the last colon (`Test:`) give #N/A. Numbers and logicals serve as
    their text, and a second argument is ignored.
  * DIRECTORY's path is relative to the current folder, so `Test:` and `:` name the disk Test at its top, and `Test`
    alone would be a folder named Test in it. A path that names no folder, or empty text, gives #VALUE!. The current
    folder's path is its disk's and folders' names joined by colons: `Test`, or `Test:Old` inside the folder Old.
    On a Mac without HFS in its ROM DIRECTORY gives FALSE.
* `ALERT(message, type)` and `INPUT(prompt, type, title)` wait for someone at the keyboard, so the runner asks the
  `Alert` and `Input` the host sets. ALERT gives TRUE for OK and FALSE for Cancel, which only type 1 offers. INPUT
  gives FALSE for Cancel, and reads an answer this way (Excel 1.5, answered by the harness, `Macro Open Items`):
  * Type 0 gives a formula as R1C1 text relative to the active cell: `=E1*2` with A1 active is `=RC[4]*2`. A
    constant is given as a formula of it: `5` is `=5` and `abc` is `="abc"` (Excel 1.00 and 1.5, `Formula Gaps`), a
    number in General even when typed as a date, time or percentage: `1/2/84` is `=29221` and `5%` is `=0.05`
    (`tests/Data/input-dates.txt`).
  * Any other formula is worked out on the active document and its value given the type: `=1+2` is 3, or `"3"` for
    type 2.
  * Type 8 reads a reference, A1 style, on the active document (`$E$1`), and type 64 an array in braces (`{1,2}`).
  * Where the type takes text (2, 7), anything else is the text as typed: `5` for type 7 is `"5"`.
  * Otherwise the answer is read as a typed entry (Text and conversion, below), an error constant included, and given
    the type as `ARGUMENT` gives its value one: `12%` is 0.12, `1/2/84` 29221, `1` for type 4 TRUE, `#N/A` for 16
    #N/A.
  * An answer the type cannot take (`abc` for type 1) brings up "Number is invalid" and is asked for again.
* `DIALOG.BOX(table)` (Excel 1.5, `49.00`) shows a dialog built from a table and waits for someone at it, so the
  runner hands the dialog to the `DialogBox` the host sets (Excel 1.5, answered by the harness, `Dialog Box`).
  * The table has seven columns: an item's type, its x, y, width and height, its text, and its value. Its first row
    is the dialog: the place and size, the title in the text column, and in the value column the row of the item
    that starts with the focus (3 focuses the item two rows down); without one, the first edit box has it. A place or
    size left blank or 0 is Excel's to choose.
  * The types:

    | Type | Item |
    |---|---|
    | 1 | OK button, the one Return presses |
    | 2 | Cancel button |
    | 3 | OK button |
    | 4 | Cancel button, the one Return presses |
    | 5 | Text |
    | 6 | Edit box for text |
    | 7 | Edit box for a whole number |
    | 8 | Edit box for a number |
    | 9 | Edit box for a formula |
    | 10 | Edit box for a reference |
    | 11 | Group of the option buttons below it |
    | 12 | Option button |
    | 13 | Check box |
    | 14 | Group box |
    | 15 | List box |
    | 16 | List box that fills the edit box above it |
    | 17 | Icon: 1 stop, 2 note, 3 caution, its number the text |
    | 18 | List box, as 15 (meant for files) |
    | 19 | List box, as 15 (meant for folders) |
    | 20 | Text, as 5 (meant for the folder's name) |

    Excel 1.5 for the Mac makes the same item of types 15, 18 and 19 (`49.01` reads every list's cells from its
    text), and only type 16 fills the edit box above it; type 20 makes the same text item as 5 (`49.00`'s item
    kinds). Lists of types 18 and 19 kept their choices 2 and 3 (`Dialog Box` 8).

  * DIALOG.BOX gives #VALUE! for a table narrower than seven columns or shorter than two rows, a type that is not a
    number from 1 to 20 (21, text, or a blank row), an option button with no group above it, an icon other than 1 to
    3, a fifth list box, an edit box whose value its type cannot take (`abc` for type 7), and more than 64 items
    (`49.00` counts them as it makes them). A group with a title and every group box count twice, for their frames:
    64 rows of plain items work, 65 do not, nor 64 holding a titled group or a group box (`Dialog Box` 8).
  * Each item starts from its value. An edit box shows it as its cell shows it in its column (`49.0d`): 3.7
    formatted `0` starts as `4`, 0.123 formatted `0%` as `12%`, and General in the macro sheet's standard column has
    10 characters, so 2147483648.9 starts as `2147483649` and −2147483647.9 as `-2.147E+09`, where a column 220
    pixels wide shows every digit (`Dialog Box` 9 to 11). A formula or reference held as R1C1 text shows in the
    sheet's own style. A check box is ticked by TRUE, clear when empty or FALSE, and grey for anything else, 1, 0 and
    the text `TRUE` included. A group or list box chooses the value cut to a whole number (1.7 is 1), the first for
    blank or below 1, and nothing past its options or for text.
  * A list box's text names its cells R1C1 style on the macro sheet (`R1C13:R3C13`), on the active document after
    `!` (`!R1C13:R3C13`), or by a name of the macro sheet (`Items`). A1 text (`M1:M3`, `'DM saved'!N1:N3`) or a
    formula in the text column gives it no lines.
  * Pressing a Cancel button gives FALSE and changes nothing. An OK button gives its row, the dialog's own row being
    0, and writes each item into its value cell as a constant:

    | Item | Written |
    |---|---|
    | Edit box for text | The text: `5` stays the text `"5"` |
    | Edit box for a whole number | The number cut toward zero, of any size: 2.5 is 2, −2.5 is −2, 1E+20 stays 1E+20 (`49.0b`) |
    | Edit box for a number | The number: 12.5 |
    | Edit box for a formula | R1C1 text relative to the active cell: `=A1+1` with A1 active is `=RC+1` |
    | Edit box for a reference | The active document's name and the R1C1 reference: `$A$1` is `DW!R1C1` |
    | An empty edit box | Nothing: the cell is cleared |
    | Check box | TRUE or FALSE; #N/A while grey |
    | Group or list box | The number of the option or line chosen; #N/A for none |
    | Types 18 to 20 and the rest | Nothing |

  * An edit box its type cannot read when OK is pressed (`abc` for type 7) brings up "Number is invalid", and the
    dialog stays up for another answer. Edit boxes read as INPUT reads answers of type 2 (text), 1 (numbers), 0
    (formulas) and 8 (references).
  * A table on a macro sheet is written without recalculating the macro sheet; on a worksheet the change
    recalculates what it touches.
  * With error checking on (no `ERROR(FALSE)`), a refusal reports itself as a failing command does (Error checking,
    below; `67.0b` in 1.5): a refused cell of the table first brings up "Illegal dialog value at" and the cell
    (`DM saved!E15` for a type of 21), then "Macro error at cell". A table too narrow brings up the second alone. A
    formula giving an error (`=1/0`) brings up neither (`Dialog Box` 12). The runner's `MacroError` hook is asked
    for the second; the first is a note with only OK.
* `MOVE(x, y)` and `SIZE(width, height)` move and size the front window, a sheet's or a chart's (`17.10` and `17.08` in
  1.00, `15.11` and `15.09` in 1.03, `0f.16` and `0f.0e` in 1.5). The content rectangle the file saves goes to left
  x − 1 and top y + 17, or takes the width and the height less 18 for the title bar; a number is taken as a word
  (below: `MOVE(2.7,3.9)` is `MOVE(2,3)`, `MOVE(-0.5,60)` is `MOVE(-1,60)`, and in 1.5 `MOVE(40000,60)` is
  `MOVE(32767,60)`, `Word Arguments`), an argument left out keeps what the window has, and text gives #VALUE!. A
  window given as a first argument is #VALUE! when it is not open (`MOVE("abc",5,5)`, `Macro Sweep`). Then:

  | | Excel 1.00 and 1.01 | Excel 1.03 on |
  |---|---|---|
  | MOVE's x | −screen width to screen width, else #VALUE!; a window entirely left of the screen moves to end at its left edge (`MOVE(-512,342)` on a 310-wide chart: left −310), and one past its right edge to it (`MOVE(600,…)` gives #VALUE!, `MOVE(512,…)` left 511) | −32765 to 32767, else #VALUE!; nothing more (`MOVE(-512,342)`: left −513) |
  | MOVE's y | 0 to the screen's height (342 on a Mac Plus), else #VALUE! | 0 to 32767, else #VALUE! |
  | Both | The title bar stays below the formula bar and MESSAGE's line: the top is at least where a zoomed window's contents start, 55 on a Mac Plus (`MOVE(2.7,3.9)` and `MOVE(512,0)`: top 55) | The same |
  | SIZE's width and height | 0 to the screen's width and height, else #VALUE! | 0 to 32766, else #VALUE! |
  | Least size | A chart 40 by 40; a sheet the room for five-digit row headings in bold digits, 13 more and a scroll bar wide, and a row, 8 more and a scroll bar high (68 by 36 in Geneva 10) | The same |
  | Greatest size | The screen's width by the workspace's height less a formula bar (512 by 289 on a Mac Plus) | A sheet 10000 by 10000, a chart 640 wide by 819 high |

  A sheet then shows the rows and columns its rectangle holds (`SIZE(300,200)` on V: A1:C12, F01), and a chart's
  drawing is its contents less 16 pixels each way for the scroll bars, in twips (spec §16.6; `SIZE(300,200)`: 5680 by
  3320). Moving or sizing a zoomed window starts from its zoomed rectangle and leaves it unzoomed (`17.10`). Excel
  1.00 and 1.5 moved and sized new charts and sheets to every edge and past them (`Move And Size`); the runner gives
  their results and rectangles.

The formatting and settings commands were checked the same way (`Format Commands`: the macro sheet `FM saved`, its
`Fmt1` run on `tests/Data/Format Cells Input` to give `Format Cells`, `Fmt2` on `Format Array Input` to give `Format
Array`, and `Fmt3` to `Fmt5` on new sheets to give `Font Monaco 9`, `Font Geneva 12` and `Format Settings`; the
macro sheet is in `tests/Data/format-commands.txt`):

* `COLUMN.WIDTH(width, columns)` sets the columns of the reference, or of the selection, to the width in characters,
  10 with none given, as spec §6 (`0x042`) stores it; a protected document, or a width over 765 pixels, refuses it
  (`07.1e` in 1.00).
* `BORDER(outline, left, right, top, bottom)` sets each selected cell's edges given TRUE and clears those given
  FALSE, an edge left out staying as it was, and with outline TRUE sets the edges on the outside of its range:
  D2:D3 outlined are left, right and top, and left, right and bottom; a cell with all four then given
  `BORDER(FALSE,FALSE,FALSE,TRUE)` keeps top and bottom. Outline FALSE, and `BORDER()`, change nothing (`Open
  Commands`). Outline sets the outside edges even where they are given FALSE, which clears the inside ones: D2:E3
  with every edge, then `BORDER(TRUE,FALSE,FALSE,FALSE,FALSE)`, keeps only its outline (`Last Commands`).
  `CELL.PROTECTION(locked, hidden)` sets the two flags, one left out staying as it was.
* The format commands (FORMAT.NUMBER, ALIGNMENT, STYLE, BORDER and CELL.PROTECTION) first grow the cells in use to
  take in the selection, then format each range within them and the margin after them (spec §6.1; the range walker
  `03.12` growing the table through `24.08` and `03.15` in 1.00). Unlocking a blank C4 on a sheet using A1:B4 takes
  column C in (`Unlocked Cells`).
* `FONT(name, size)` sets the standard font, the metrics Excel caches from it and every column's width rescaled to
  it, as spec §6 (`0x042`, `0x244`–`0x254`) describes (`07.1a` and `09.1c` in 1.00). Twelve fonts and sizes were
  checked, sizes the System scales among them (the `Fonts` samples: Geneva 5 to 28, New York 6 to 14, Monaco 9 to 18,
  Chicago 12). Its windows' row headings take the new bold digit's width, and the windows show the rows and columns
  that then fit (`Window Commands` P03 and P05: Geneva 12's headings 32 pixels and 16 rows).
* `DELETE.FORMAT(text)` removes a number format the document added; the cells that had it become General.
* `PASTE.SPECIAL(paste, operation)` pastes part of what `COPY` took: 2 the formulas (moved as `PASTE` moves them)
  or constants, 3 the values, a formula's result entered as typed (`=A5*3` showing 3 pastes the integer 3) and a
  constant as it is stored, 4 the formats alone; formulas and values keep the target's formats. An empty copied cell
  empties its target. Operation 2 to 5 adds, subtracts, multiplies or divides the number it lands on by the pasted
  one, entered as typed (10 added to 1 is the integer 11). A formula on either side makes a new formula, each formula
  in parentheses: a copied one when pasting formulas or everything (`=A8+1` added to 3 one column right is
  `=3+(D8+1)`), and the target's (`=1+1` with 5 added is `=(1+1)+5`). On an empty target the copied cell is pasted as
  with no operation (a stored 5 stays a stored number); an empty copied cell, text on either side, and TRUE, FALSE
  or an error landed on leave the target's value, and so does a copied TRUE, FALSE or error, while a copied formula
  still combines (`=1>0` added to 5 is `=5+(1>0)`). Dividing by 0 enters #DIV/0! and overflowing #NUM!, and the
  paste goes on to the next cell (`Array Editing` W22–W25: 1 divided by 0 is #DIV/0!, while `=A3` divided by 0 is
  `=(A3)/0`). A combined formula too long to enter stops the paste with #VALUE!, the cells before it pasted and the
  rest not (W26, W37, W38). Pasting everything takes the copied cells' formats, an empty
  one's included (`Edge Commands`, `Open Commands`, `Last Commands`). Excel 1.00 and 1.5 ignore a third argument on a worksheet (`3e.02`), so `PASTE.SPECIAL(3,1,TRUE)`
  pastes blanks too. After `CUT` it pastes everything, the formulas, the values or the formats as after `COPY`: the
  cut cells stay, the pasted formulas' relative references move as a copy's do and no reference to the cut cells
  changes, and a paste area or overlap a copy would refuse gives #VALUE! (`Series Defaults`: `PASTE.SPECIAL(3)`;
  `Array Editing` W01–W09: `=SUM(C3:C5)` cut from F3 and pasted at H7 is `=SUM(E7:E9)`). The cells stay cut, so a
  `PASTE` after it moves them (W05).
  `CANCEL.COPY()` forgets what was copied.
* `FORMULA.FILL(text)` enters `FORMULA`'s entry into every selected cell, an R1C1 formula's relative references
  from each (`=RC[-1]+1` in I1:I3 is `=H1+1` to `=H3+1`); `FORMULA.ARRAY(text)` enters an array formula over the
  selection, its references relative to the active cell, and any other constant into each cell as FORMULA.FILL does
  (`FORMULA.ARRAY(7)` over a whole array replaces it with 7s).
* `DATA.SERIES(rows or columns, type, date unit, step, stop)` continues each row (1) or column (2) of the selection
  from its first cell, adding the step (type 1) or multiplying by it (type 2), each value entered as typed, until
  one would pass the stop: 1 with step 2 gives 1, 3, 5, 7, 9, and 2 with step 3 and stop 100 gives 2, 6, 18, 54 and
  leaves the fifth cell as it was. Each number comes from the first, plus the step times its place or times the step to
  that power, so rounding errors do not build up: 1 with step 0.4 gives 1.8 third, where adding twice gives
  1.7999999999999998 (`4b.0b`, `Precision Fill`). One that overflows is #NUM!, and the series goes on (`Precision Series`).
  2.5 with step −1 and stop 0 gives 2.5, 1.5, 0.5. Type 3 steps dates by the unit:
  1 days, 2 weekdays, 3 months and 4 years, each date shown as the first is and keeping its time of day (`Edge
  Commands`, `Open Commands`, `Last Commands`). By days the step times the place is added to the first date; by the others the
  first date moves by the step times the place, rounded down (1.5: 1, 3, 4, 6; −0.5: −1, −1, −2, −2; 2.7: 2, 5, 8,
  10). Weekdays count the days and two more for each weekend passed: from Tuesday 1/31/84, 2/1, 2/2, 2/3, then
  Monday 2/6; back, Monday 1/30 then Friday 1/27; from Saturday 2/4/84, Tuesday 2/7. Months and years run a day past
  the month's end on into the next: 1/31/84 by months is 3/2/84, 3/31/84, 5/1/84, 5/31/84, back by months 12/31/83,
  12/1/83, 10/31/83; 2/29/84 by years 3/1/85 and on to 2/29/88. A step of 0 repeats the date. A line whose first cell is not a number, blank or text, is left as it is and the others go on (`Series And Tables`: P1 holding `x` and R1 blank left, Q and S filled; Excel 1.00 and 1.5). Arguments left out are not the last series' but rows, days and a step of 1, and the type is dates when the selection's first cell has a date format, otherwise linear (`4b.07`; `Series Defaults`: after `DATA.SERIES(2,2,1,2)`, `DATA.SERIES()` steps a row by 1, and `DATA.SERIES(2,3)` after months steps days). A protected document gives #VALUE!.
* `CREATE.NAMES(top, left)` names each column after the text in its top row, for the cells below, and each row after
  its left column's text, for the cells right of it: `Alpha` is `=$P$2`, `Gamma` `=$T$1`. With both, the corner's
  text names everything below and right of it (`Corner2` is `=$Q$7:$R$8`). A label's spaces become underscores
  (`Total Sales` names `Total_Sales`); a label that is not text, or not then a name (a letter, then letters,
  digits, `.` and `_`, not reading as a reference or a logical value: `2nd`, `a-b`, `_ok`, `B2`, `R1C1`, `TRUE`),
  names nothing (`Open Commands`, `Last Commands`). The letters include the accented ones a name may hold (spec §11):
  `Café`, `Élan`, `naïve`, `Œuvre`, `Ünit`, `Señor_Pay` are names, while labels starting `ß` or `Â` name nothing
  (`Goto Commands`). Excel 1.00's CREATE.NAMES takes no bottom row or right column. `SET.DATABASE()` and `SET.CRITERIA()` define `Database` and `Criteria` as the selection.
* `CALCULATION(type, iteration, maximum iterations, maximum change)`, `PRECISION(full)` and `A1.R1C1(A1)` change
  Excel's own settings, which every document saves: a document opened after them saves them too. The runner sets
  them on every document it has open, and with manual calculation no longer recalculates after a change
  ("What a change recalculates").
* `DISPLAY(formulas, gridlines, headings)` sets the active window's three, which then shows the rows and columns that
  fit: a row and the headings' width more without headings, and the columns at twice their width with formulas shown
  (`Window Commands` P01 and P08). Excel 1.5 takes two more: a fourth it reads and ignores, and fifth the gridline
  colour, 0 for automatic or a colour from 1 to 8 (spec §13), anything else #VALUE!; text that reads as a logical
  value (`"TRUE"`) gives #VALUE! for the gridlines, headings and fourth, though a number is TRUE unless 0
  (`Macro Sweep`). `PROTECT.DOCUMENT(TRUE)` protects the document with no password.

SORT and the database commands were checked the same way (`Sort Commands`: the macro sheet `SM saved`, each sort run
on `tests/Data/Sort Input`; `Database Commands`: `SM saved`'s and `FD saved`'s macros run on `tests/Data/Database
Input`, a database D1:F8 with criteria H1:H2; the macro sheets are in `tests/Data/sort-commands.txt` and
`database-commands.txt`):

* `SORT(by, key, order, key, order, key, order)` puts the selection's rows (1) or columns (2) in order by up to three
  keys, each the column (or row) of a cell in the selection, 1 ascending or 2 descending; with no key, the first
  column (or row) ascending (`2c.02`, `2c.03` in 1.00). Ascending puts numbers first in their order, then text
  ignoring case, then FALSE, TRUE, then errors, all equal; descending the reverse; blanks go last either way
  (`2a.01`). Excel compares two numbers by their doubles' bits as whole numbers, the other way round when both are
  negative, so −0 comes before 0. Lines whose keys are all equal keep their order: `2a.01` falls back to their
  places, so Excel's heapsort (`2c.06`, `2c.07`) gives the one order any sort would. The cells move whole; a formula
  among them keeps its relative references relative, as a copy does (`=D1` moved 13 rows up is `=#REF!`), and no
  other reference changes: `=D3` beside the range still refers to D3. Whole rows sort across every column, and
  whole columns put in order take their widths with them (`Edge Commands`). A protected document, or a selection
  of several ranges, refuses it.
* `DATA.FIND(TRUE)` looks for the first record that matches the criteria (the database functions' rules, below,
  computed criteria included) below the active cell's row and selects it across the database, the active cell
  keeping its column: from D1 it finds row 3, from E6, itself a match, row 8. From outside the database (A1, H5, or
  E12 below it) it finds the first match, and `DATA.FIND.PREV()` the last, the active cell in the database's first
  column (`Edge Commands`, `Open Commands`). `DATA.FIND.NEXT()` and
  `DATA.FIND.PREV()` move to the next and previous match and give TRUE, or give FALSE and stay at the last or
  first; out of find mode, NEXT finds as DATA.FIND does, and gives #VALUE! on a document with no database
  (`Macro Sweep`). With no match DATA.FIND gives FALSE and leaves the selection. `DATA.FIND(FALSE)` leaves find mode, the record still selected, and gives TRUE.
* `EXTRACT(unique)` empties the cells below the names the selected row holds, then copies those fields from each
  matching record in turn into the rows below, constants as they are stored and a formula's result as typed (70
  from `=E3*10`), and selects the names with what it copied (J1:K1 to J1:K5). It empties the cells below even when
  nothing matches, and keeps those cells' formats: a cell formatted bold and `0.00` takes the copied text and stays
  so. With unique TRUE, a record whose copied fields all equal those of one already copied, text ignoring case (`b`
  and `B`), is left out. Names on more than one row, a name that is no field of the database, or a selection of
  several ranges give #VALUE! (`Edge Arguments`, Excel 1.00 and 1.5); so does SORT on several ranges.
* `DATA.DELETE()` deletes the matching records, the database's cells below each moving up, so `Database` shrinks
  from D1:F8 to D1:F4 for four records.

FORMULA.FIND and TABLE (`Edge Commands`, macro sheet `QM saved` in `tests/Data/edge-commands.txt`, with the sheets
above; `Tables`, whose commands are in `tests/Data/tables-1.00.txt`):

* `FORMULA.FIND(text, in, at, by, direction)` finds the next cell (2: the previous) whose text matches, from the
  active cell along rows (2: down columns), wrapping round and coming to the active cell last (`1e.16` in 1.00).
  In a selection of more than one cell it looks only there, range by range, and moves the active cell; otherwise it
  looks over the sheet's grid and selects the cell. At 1 the text matches all of a cell's text, with `?` and `*` as wildcards and
  case ignored (the criteria's matching, `4c.1f`); at 2 any cell containing it. Empty text finds an empty cell. In 1
  a cell's text is its formula, A1 style (`=D1&"!"`), or its constant as typed (123.5 formatted `0.00` is
  `123.5`; in Excel 1.5 a number in a date or time format is its date and time as GET.FORMULA gives it, so `1984`
  and `PM` find `1/2/84` and `12:00 PM` and `0.5` no longer finds a time, `Formula Find Dates`), leaving out hidden
  formulas on a protected document; in 2 it is the value as displayed (`123.50`),
  leaving out hidden columns. It gives TRUE when it finds one and FALSE, changing nothing, when not. Arguments left
  out take the last search's, and `FORMULA.FIND.NEXT()` and `.PREV()` repeat it forward or back.
* `TABLE(row input, column input)` makes a table (Tables, below) of the selection's cells below its first row and right
  of its first column, with the record spec §12.6 describes. A selection of one row or column gives #VALUE!; one of
  several ranges makes a table of each in turn, and a range of one row or column gives #VALUE! there, the tables
  before it kept (`Series And Tables`: H40:I41 made, then H45:I45 refused). `TABLE()` does nothing and gives TRUE.
  An input of more than one cell, or one inside a range of the selection other than its first cell, gives #REF!; one
  at a range's first cell is taken (`TABLE(!D1,!D1)` with D1:E2 selected is `=TABLE(R1C4,R1C4)`; `Table Select`,
  `Macro Probes`, Excel 1.00 and 1.5). The inputs are checked before the selection, so with a single cell selected a
  number is #REF! and a cell #VALUE! (`TABLE(!D1,1000)` and `TABLE(!D1,!D3)`, `Macro Sweep`). TABLE with
  one argument reads the other from memory ([Excel bugs](ExcelBugs.md)), and Excel 1.5 stops with a system error,
  ID 02, on `TABLE()` and `TABLE(!D1)` run from a macro (`Macro Sweep`).
* `FORMULA.GOTO(reference)` selects the reference, the first cell of its last area active, and scrolls the window
  only as far as it must to show that area whole: a target above or left of what shows comes to the top or left
  edge, one below or right to the last whole row or column; one in view does not scroll (`1e.11` in 1.00, `Last
  Commands`: Z100 shows rows 82–100 and columns U–Z, Z102 after it rows 84–102, B2 after it rows 2–20 and columns
  B–G; AB40:AC45 rows 27–45 and columns X–AC; the union D1, F30 makes F30 active and shows rows 12–30). The rows
  that show are those GET.WINDOW counts, and the scroll moves the window as the window commands below do. With no argument it does nothing. Text is a name or an R1C1 reference,
  or several joined by commas, relative to the front document's active cell: `"Rng"` and `"R100C26"` go to Z100,
  `"R[5]C[3]"` from A1 to D6, and `"R2C2,R40C5"` selects B2 and E40, E40 active, showing rows 22–40. Before a `!`, a
  quoted title names an open document whose window comes to the front: `"'Test:GS'!R100C26"` goes to its Z100, and
  `"'Test:GT'!Rng"` uses GT's name. Anything else is #REF! and changes nothing: A1 text (`"$A$1"`,
  `"'Test:GS'!$A$1"`), a name the document lacks, a title not in quotes (`"GS!R1C1"`, `"Test:GS!R1C1"`), an empty
  one (`"!R3C3"`) and a document not open. A reference on another document makes it the active one and goes there
  the same way (`Goto Commands`, `Goto Commands/Text`). An area larger than the pane shows from its top left, as the
  scroll first brings its last row and column into view and then its first (`1e.0b`): `Z100:AD200` shows rows
  100–118 and columns Y–AD, and `R1C1:R60C3` from A1 does not scroll. In a split window the active pane scrolls, bounded by its split bars,
  even to a cell another pane shows (`Window Commands` QA13 to QD13: Z100 with the upper right pane active shows its
  rows 93–101 and columns X–AA, with the lower left active its rows 91–101 and columns Y–AA); with frozen panes
  (Excel 1.5) the lower-right one, from a pixel past each freeze line, a target in the frozen rows or columns not
  scrolling it that way (`Goto Frozen`: Z100 shows rows 84–100 and columns V–Z). The active pane's phase moves by both
  scrolls, the pane sharing its rows by the rows and the one sharing its columns by the columns, split or not.

The file commands were run by Excel 1.00's Driver on a worksheet, `WINDOWS()` recorded after each (`File Commands`,
`tests/Data/file-commands.txt`). Excel keeps its windows front to back, and so does `ExcelMacroRunner.Windows`; the
runner reads documents through its `DocumentResolver`, and writes and deletes files through `WriteFile` and
`DeleteFile`:

* `NEW(type)` brings up a new worksheet (1) or macro sheet (3) in front, active, named `Worksheet2`, `Worksheet3` …
  or `Macro1` … from a count that closing does not lower (`Worksheet4` after two were closed). Excel's new
  worksheet has the library's new worksheet's settings (`New Worksheet`). `NEW(2)` charts the selection (below).
* `OPEN(name)` and `OPEN.LINKS(name, …)` bring each document up in front, titled with the name as given
  (`Test:F1 saved`); one already open comes to the front. OPEN.LINKS passes over an argument left out or `#N/A`
  (`46.09`), so `OPEN.LINKS(NA())` opens nothing and gives TRUE (`Error Arguments`). For a file it cannot find Excel puts up its Open dialog
  ("Can't find …"), and cancelled, OPEN gives #VALUE! (`Open Missing`, `Typed Entries Driver`). The runner, with no
  one to find the file, gives that Cancel. A
  worksheet whose formulas need a cell table larger than memory OPEN refuses with an error (spec §6.1, `Open
  Refused`), as does the runner (`ExcelDocument.CellTableFitsInMemory`).
* `SAVE()` writes the active document under its title, as the type it was last saved as (Driver's SAVE after
  `SAVE.AS(…,4)` wrote WKS again); `SAVE.AS(name, type)` under the name, normal (1), SYLK (2, [SYLK](Sylk.md)), text
  (3, [Text](Text.md)) or WKS (4, [WKS](Wks.md)), and its window takes the name (`Worksheet2` saved as `Test:N1` is
  titled `Test:N1`).
* `CLOSE()` closes the front window, the next coming to the front; Excel 1.5's `CLOSE(TRUE)` saves it first. In a
  macro a changed document is closed without asking and without saving. `FILE.DELETE(name)` deletes the file. Each
  gives TRUE.

`NEW(2)` makes a chart of the active sheet's selection: of the area holding the active cell, which may not be whole
rows or columns (`34.00` in 1.00). It gives TRUE, even for one blank or text cell, and brings the chart up in front,
active, titled `Chart1`, `Chart2` … from a count that closing does not lower; CLOSE brings the sheet back, and SAVE and
SAVE.AS (normal only) write the chart. Driver charted ranges of two sheets and saved each chart (`New Charts`,
`tests/Data/new-charts.txt` and `new-chart-types.txt`), and `ChartDocument.CreateFromRange` makes each as Excel did, but
for what Excel works out when it draws the chart (spec §16.5). The range divides into series along its rows or its
columns, the first cell along each perhaps the series' name and the first row or column perhaps the categories
(`34.03` in 1.00). A cell is a label when it holds text or a number in a date format (`34.04`, [Display](Display.md)):

* One row: one series in the row. Its first cell is the name when the row has two cells or more and it is a label.
* One column: one series in the column, the first cell its name when it is a label.
* A blank top-left cell: the first row and column are both labels, and the series run along the rows when the range
  has no more rows than columns, along the columns otherwise.
* Otherwise Excel looks along the first row, after the corner, for a label; finding one makes that row labels and takes
  it off the rows counted. It then does the same down the first column, which takes it off the columns. When just one
  of the labels found is a date, the series run across it: along the rows when the row's label is the date. Otherwise
  they run along the rows when the rows counted are no more than the columns. When neither has a label but the corner
  is one, it names the first series: the first column holds the names when the series run along the rows, the first
  row when they run along the columns.

The labels across the series are its categories and those along it the names: with series along the rows, the first
row holds the categories and the first column the names. The categories span the first row or column of the whole
range, less the corner when there are names, and each series' values the rest of its row or column. Every reference
is R1C1 text of an area, `R2C2:R2C2` for one cell, on the sheet's window title (`Test:N`).

A series takes these values from its cells (spec §16.9):

* Values: a number as it is, TRUE and FALSE as 1 and 0, and text, a blank or an error as 0 (`Values Of Each Type`).
* Categories: text when any of the cells holds text, otherwise numbers, dates among them (`Date Categories`, `Mixed
  Categories`); with no categories, none, and Excel plots 1, 2, 3 ….
* The name, and text categories: the cell's text; a number, TRUE as 1 and FALSE or an error as 0, as the cell's
  format shows it (`1.50`, `1/2/84`; TRUE `1`, or `1.00` in 0.00, and #N/A `0`, or `0.00`); a blank as nothing (`Error
  And Blank Names`, `Text Categories Of Each Type`).
* The labels: the name followed by `.X` and `.Y`.
* Number formats: the format the values' cells share and the categories' share, a blank cell counting as General, or
  63 when they differ (`Mixed Value Formats`); custom formats keep their index.

A new chart's window has contents 200 by 310 pixels, and the drawing size that leaves less the scroll bars (spec
§16.6). Its top left is the standard window's, the one NEW gives a worksheet in the standard font (Window commands,
below), stepped 12 pixels down and 8 right while another window starts there and the chart's would still end above
the screen's bottom and left of its right edge (`30.01` in 1.00, `New Chart Windows`). While FULL's zoom flag is set
it opens zoomed to the screen (FULL, below). On a Mac Plus that is (61, 9),
so with Worksheet1 there every chart in `New Charts` went to (73, 17); eight charts open at once stepped to (145, 65)
and the eighth stayed there, on the seventh, and a sheet moved to (73, 17) sent the next chart to (85, 25).
`CreateFromRange` gives (73, 17), and `ExcelMacroRunner` places the window as Excel does.

### Error checking

A command that fails in a macro run with error checking on stops the macro with an alert (`61.06` in 1.00, `67.0b`
in 1.5, `Macro Errors` 1 to 3, in Excel 1.00 and 1.5 alike):

| Result | Alert |
|---|---|
| #VALUE! | "Macro error at cell", with the macro sheet and the cell |
| #REF! | "Illegal reference argument at", with the cell (`SELECT("Nope")`, `FORMULA.GOTO("R1C1:R2C2,Nope")`) |

Each offers Continue, Halt and Step, and Return halts the macro. Continue leaves the cell its error and carries on
with the next cell. A command is a macro-sheet function that gives a logical value (TRUE when done), as every
command in the menus does, and RUN, CHANGE.LINK, DIALOG.BOX, ADD.BAR, ADD.MENU, ADD.COMMAND and GET.BAR, which give
other values: in Excel 1.00 the functions of the function table's command families, `0x1C` and `0x20` (spec §15.3,
`61.06`). The other functions never
bring up an alert, whatever they give: `SUM("a")`, `NA()`, INDEX's #REF!, GET.NAME of a name the sheet lacks, and in
1.5 `GET.CELL(99)` or `FILES(1/0)` give their errors to the cell and the macro goes on, and INPUT is not a command.
ALERT, SET.NAME, SET.VALUE, ECHO and the other macro control functions in family `0x20` (ARGUMENT, RESULT, STEP and
ERROR) are: `ALERT("x",4)` (a type other than 1 to 3, the number truncated, so 3.9 is 3 and 0.5 fails),
`SET.NAME(1/0,1)`, `SET.NAME("1x",1)`, `SET.VALUE(!N5,1)` (cells not the macro sheet's own) and `ECHO("a")` each
bring up "Macro error at cell" (`60.0c` in 1.00, `Macro Errors 4`).

Some commands Excel cannot carry out ask first: OPEN or FILE.DELETE of a file that is not there brings up the file
dialog, and Cancel there makes the command fail. PASTE with nothing copied, `COLUMN.WIDTH(300)`, `ACTIVATE("Nope")`,
`STYLE("a")`, `CALCULATION(9)`, a SELECT whose active cell is outside its cells (`SELECT(!Z1,!A1)`), and FORMULA of
text the compiler refuses or on part of an array each fail; `FORMULA.GOTO("Nope")` is an illegal reference.
DELETE.NAME of a name the sheet lacks, a SELECT of two areas and FORMULA.FIND that finds its own text give TRUE.

`ERROR(FALSE)` turns checking off: a failing command gives its error and the macro goes on. `ERROR(TRUE)` turns it
back on. `ERROR(TRUE, cell)` turns checking off and runs the macro at the cell, on the same macro sheet, when a
command fails, as GOTO does: its RETURN ends the run (`60.0c` in 1.00, `Macro Errors 2`). Each run of a command
macro (RUN, a menu command, a key) starts with checking on and leaves the state as it found it (`60.00` in 1.00);
a function macro runs under its caller's checking.

`ExcelMacroRunner` asks its `MacroError` hook with the cell and the alert; true continues and false halts, and
without the hook a failing command halts the macro. Step is not offered.

### Undo

Excel keeps one level of undo: a record of what the last undoable command replaced (`0e.0d` and `0e.04` in 1.00).
`UNDO()` (`0e.03`) swaps it back and recalculates, and the record then holds what the undo replaced, so a second
`UNDO()` redoes the command and a third undoes it again (`Undo Probes`, in 1.00 and 1.5, which agree). It gives TRUE,
also when there is nothing to undo. Each command's function-table entry says what it does to the record (byte 6,
read by `61.06`):

| Effect | Commands |
|--------|----------|
| Records a new undo | `FORMULA`, `FORMULA.ARRAY`, `FORMULA.FILL`, `CLEAR`, `FILL.RIGHT`, `FILL.DOWN`, `CUT`, `COPY`, `PASTE`, `PASTE.SPECIAL`, `INSERT`, `EDIT.DELETE`, `COPY.CHART`, `COPY.PICTURE` |
| Keeps the undo | `SELECT`, `SELECT.LAST.CELL`, `SHOW.ACTIVE.CELL`, `ACTIVATE`, `ACTIVATE.NEXT`, `ACTIVATE.PREV`, `FORMULA.FIND` (and `NEXT`, `PREV`), `FORMULA.GOTO`, `MESSAGE`, `ALERT`, `BEEP`, the scroll commands, `MOVE`, `SIZE`, `FULL`, `UNLOCKED.NEXT`, `UNLOCKED.PREV`, `CANCEL.COPY` (unless cells were copied), `UNDO` |
| Frees the undo | Every other command, before it runs, even when it then fails: `FORMAT.NUMBER`, `ALIGNMENT`, `COLUMN.WIDTH`, `DEFINE.NAME`, `CALCULATE.NOW`, the file, data and chart commands, `RUN` |

The macro functions that are not commands (`SET.VALUE`, `SET.NAME`, the control functions) leave the record alone:
`CLEAR(1)`, `SET.VALUE(Z1,7)`, `UNDO()` puts the cleared cell back and leaves Z1 at 7.

A recording command first keeps the selection and active cell, before it checks its arguments, so `CLEAR(5)`
(#VALUE!) followed by `SELECT` elsewhere and `UNDO()` selects the cell again and changes nothing else. It then keeps
what it replaces: the cells it enters or clears; the whole cells of a paste, fill or `PASTE.SPECIAL`'s destination,
whatever part was pasted; the clipboard for `COPY`, `CUT`, `PASTE` and the picture commands, so undoing `COPY` puts
back what was copied before; and for `INSERT`, `EDIT.DELETE` and a paste after `CUT` the moved cells and every
reference that followed them, with the column widths of whole columns. Undoing and redoing select the command's
selection again, with its active cell, whatever was selected since.

### Chart commands

Excel 1.00's Driver charted A1:D3 of a sheet, and ranges of one to five series it filled in, with NEW(2), then ran
the chart commands on the chart, alone and one after another, and saved the chart after each (`Chart Commands`,
`tests/Data/chart-commands-*.txt`, 122 charts). Each works on the chart in front and gives #VALUE! with a sheet in
front, before it looks at its arguments (`Macro Sweep`). A format or type number is taken whole (2.7 is 2, 1.9 is 1), and one the command does not have gives
#VALUE!. Without its argument a command shows its dialog. The runner makes each chart as Excel saved it, but for
what Excel works out when it draws the chart (spec §16.5). Excel 1.03, 1.04 and 1.5 give the same results and
change the chart the same way, from their own new chart, but for what 1.5's Line and Scatter formats add (spec §16.10);
the runner makes each release's chart, all 488 as Excel saved them but for a plot-area bit 1.5 changes as it draws
pies.

The chart sweep (`calc-sweep --macros --charts`, `tests/Data/chart-sweep-*.txt`) ran each chart command, and the window
and selection commands that act on a chart, with a chart of a new worksheet in front, each argument given each of the
macro sweep's values: 1,036 formulas in Excel 1.00 (`Chart Sweep`) and 1,299 in 1.5, saving the chart after each sheet.
Three rounds of probes into what the runner had wrong followed (`Gallery Probe`, `Gallery Two`, `Gallery Three`, 62
sheets in each release). The runner gives every result Excel gave and saves every chart with Excel's settings, page
setup included. 1.00 and 1.5 agree on everything both have.

* Without its argument a command does what its dialog's OK would. `GALLERY.AREA()` and the other Gallery commands and
  `COMBINATION()` give the format last chosen in any Gallery dialog, one number for the session that starts at 1, or 1
  when this gallery has fewer formats (column 6 then `GALLERY.PIE()` is pie 6; column 7 then `GALLERY.AREA()` is area
  1). Each Gallery command and COMBINATION sets the number, MAIN.CHART.TYPE, OVERLAY.CHART.TYPE and PREFERRED leave
  it. `MAIN.CHART.TYPE()` keeps the main chart's kind, and `OVERLAY.CHART.TYPE()` the overlay's, or with none means
  none, which gives FALSE. A cell reference as the format or type gives #VALUE! (`GALLERY.AREA(!D1)`).
* `COPY.CHART()` copies the chart as shown and gives TRUE. Copying it as printed lays it out for the printer, which
  gives a chart with no page setup Page Setup's defaults (spec §16.6), so `COPY.CHART(2)` changes the chart Excel
  saves. `COPY.PICTURE()` gives #VALUE! with a chart in front: a chart is copied with COPY.CHART.
* With a chart in front there is no cell: `ACTIVE.CELL()` and `SELECTION()` give #REF!. `FULL(full)` gives TRUE for a
  logical value, a number, logical text or no argument, and #VALUE! for other text, and leaves the window the chart's
  file keeps unchanged.
* Excel 1.5's `GET.DOCUMENT(type)` of a chart gives its name (1), #N/A for its folder while it was never saved (2),
  2 for a chart (3), TRUE for read-only (5) and FALSE for contents protected (7); a type below 1 or past the last gives
  #VALUE!, and with a document's name, `GET.DOCUMENT(type, name)`, #N/A for any name. `GET.WINDOW(type)` gives the
  window's title (1), number 1 (2), its place and size as a sheet's window gives them (3 to 6) and FALSE for hidden
  (7); with a window's name it gives 0 for any name, as a missing window does. A new chart at (73, 17) gives 18, 56,
  310 and 218, and while FULL has it zoomed the screen's 1, 38, 512 and 306, the file keeping its own window (`Zoom
  Probe`). In the sweep the chart came up zoomed, as sweep 11 on the same disk had left the zoom on.

* `GALLERY.AREA(n)`, `GALLERY.BAR`, `GALLERY.COLUMN`, `GALLERY.LINE`, `GALLERY.PIE`, `GALLERY.SCATTER` and
  `COMBINATION(n)` give the main chart Gallery format *n* (spec §16.10) and TRUE: Area has 5 formats, Bar, Column and
  Line 7, Pie 6, Scatter 5 and Combination 4, one more than the Gallery's dialog shows for each but Pie, Area and
  Combination.
* `MAIN.CHART.TYPE(type)`, 1 to 6 for area, bar, column, line, pie and scatter, changes only the main chart's type
  and bar flag, its X-axis scale (a scatter chart's is new and automatic, any other kind has none) and the series it
  plots; the gridlines, stacking and the rest stay.
* `OVERLAY.CHART.TYPE(type)`, 1 for none and 2 to 7 for the kinds above: none removes the overlay, and gives FALSE when
  there is none; another kind changes an overlay's type, bar flag and X-axis scale as MAIN.CHART.TYPE does, or adds a
  new overlay of that kind (spec §16.10).
* `PREFERRED()` removes the overlay and gives the main chart a new chart's record (spec §16.5), legend and all: the
  preferred format until Chart > Set Preferred Format changes it.
* `LEGEND(show)` adds the legend (TRUE) or deletes it (FALSE), and without the argument turns it over; text gives
  #VALUE!. Excel works out the legend's box when it draws the chart.
* `SELECT.CHART()` and `COPY.CHART(as)` give TRUE; COPY.CHART takes 1 (as shown) or 2 (as printed), and only copying
  as printed changes the chart (below).

### Menu functions

Excel 1.5's Driver added, changed and deleted bars, menus and commands with the menu functions, with a worksheet and
then a chart in front, and recorded what each gave (`Menu Functions`, `tests/Data/menu-functions-*.txt`, 269
commands); `ExcelMacroRunner` keeps the bars as Excel does and gives the same. The menus stay changed after the macro
ends, until Excel quits.

* **Bars.** Bar 1 is shown with a worksheet or macro sheet in front, 2 with a chart and 3 with no document. ADD.BAR
  adds a bar with no menus and gives its number, the lowest free one from 7 to 21, and #VALUE! once all 15 are taken;
  4 to 6 name no bar. `SHOW.BAR(bar)` shows an added bar; SHOW.BAR() and SHOW.BAR of a built-in bar go back to the bar
  of the document in front. `GET.BAR()` gives the bar shown: the added bar, which stays when a chart comes to the
  front, or else the built-in bar of the document in front. `DELETE.BAR(bar)` deletes an added bar that is not shown.
* **Menus.** A bar's menus are numbered from 1 without the Apple menu: bar 1 has File, Edit, Formula, Format, Data,
  Options, Macro and Window, bar 2 File, Edit, Gallery, Chart, Format, Macro and Window, and bar 3 File, Edit and
  Window. `ADD.MENU(bar, ref)` adds a menu at the bar's end and gives its number: the reference's first row names it
  and each row after holds a command's name and macro; a reference of one row gives #REF!. `DELETE.MENU(bar, menu)`
  deletes an added menu, and those after it move up.
* **Commands.** `ADD.COMMAND(bar, menu, ref)` adds a command for each row of the reference at the menu's end and gives
  the first one's number. A menu's items are numbered from 1, separators and Excel's own items counted: File has 13 on
  bars 1 and 2 and 6 on bar 3, Edit 12, 7 and 5, Formula 11, Format 7 on both bars, Data 10, Options 15, Macro 5,
  Gallery 9 and Chart 12. The Window menu, which lists the open windows, takes no commands. `ENABLE.COMMAND(bar, menu,
  command, enable)`, `CHECK.COMMAND(bar, menu, command, check)`, `RENAME.COMMAND(bar, menu, command, name)` and
  `DELETE.COMMAND(bar, menu, command)` work on the commands a macro added, separators among them (CHECK.COMMAND of
  one gives TRUE); Excel's own items give #VALUE!, and so does command 0. The logical value may be a number; the new
  name must be text.

A bar is a number taken whole (TRUE is 1, text that reads as a number that number). A menu or command is text, its
name, matched whole as names are, without regard to case or accents (`cafe` names `Café` and `aeon` names `Æon`;
`Thr` does not name `Thr…`, nor `Café ` `Café`, and the text `15` names no command 15), the
first that matches; or a number taken whole, its position. Each gives #VALUE! for a bar, menu or command that is not
there and for an argument it cannot convert.

The window commands were run by Excel 1.00's Driver on a 512 by 342 pixel Mac Plus screen, on a worksheet whose
window showed 19 whole rows, saving it after most (`Window Commands`, `tests/Data/window-*.txt`): scrolling on V,
SELECT on S, FULL on F and Z, NEW.WINDOW on N, and on two windows of W with WINDOWS() after each. Each gives TRUE
when carried out.

* `ACTIVATE(text)` brings a window to the front (`17.1a` in 1.00). The text is a document's name, then perhaps a colon
  and the window's number; the name ends at the first colon, and what follows must be digits, kept in a 16-bit word.
  Without a number it is 1. Of a document with *k* windows, number *n* is the one *k* − min(*n*, *k*) from the front
  of its list, so a number beyond *k* names window *k*. A name no window has, a number that is not digits, and
  0 give #VALUE!. A title with a volume (`Test:W01`, `Test:W01:2`) therefore never names a window in 1.00: every
  ACTIVATE of one gave #VALUE!, case aside, as did `Nope`.
* `ACTIVATE.NEXT()` brings the second window to the front and sends the front one behind the last, so four windows
  go round in four steps; `ACTIVATE.PREV()` brings the last window to the front (`17.26` and `17.25` in 1.00). NEXT
  does nothing while the window in front is not a document's, such as the Clipboard's.
* `NEW.WINDOW()` opens another window on the front sheet, in front of the rest (`17.2c` in 1.00), placed as NEW
  places a new sheet's (`17.16`). Its place is counted from pixel 54: the menu bar's 20 pixels, the formula bar's
  16 (a line of the system font) and 18 more. The standard window has as many rows as fit between pixel 54 and 19
  pixels above the screen's bottom, and is that many rows and 14 pixels tall; its columns are those from A whose
  widths fit the screen less the row headings (as wide as three bold digits and 5 pixels), the scroll bar and 4
  pixels, the last, which overruns, left out, and it is as wide as the headings, scroll bar and those columns less a
  pixel. It is centred across the screen, and its top halfway between pixel 54 and the bottom less its height: (61, 9) to (335, 502) in Geneva 10 for the standard widths, (61, 32) to (335,
  478) for V's. While an open window starts at its top left corner, the new one starts 12 pixels lower and 8 further
  right, its bottom right corner kept, up to the middle of the screen (N05, and `New Worksheet` at (73, 17) past
  Worksheet1; on a macro sheet too, PM1 and PM2). The new window shows A1 with A1 selected, its pattern phases 0 in
  every font (P04, P06). It shows gridlines and headings, and formulas only on a macro sheet, whatever the front
  window shows (P02, P09). Its lower and right panes keep the rows and columns it was made with, the rows less 2 and
  the columns, the overrunning one counted, less 1 (spec §13); its upper left pane the rows and columns it shows.
* A sheet with several windows titles them `Name:1`, `Name:2` and so on in the order they were made, the oldest 1;
  when one closes the rest are numbered again, and the last left is plain `Name` (N07, NW2). `DOCUMENTS()` lists each
  sheet once.
* A window behind another shows no scroll bars, so it shows more: V's window showed 21 rows behind its second, 19 in
  front (N04, and `Three Windows`, spec §13). A window's rows and columns are worked out again whenever it comes to
  the front or goes behind, and saved so.
* `FULL(full)` zooms the front window to fill the screen, or puts it back (`17.09` in 1.00, which zooms with
  `17.0c`). Excel keeps one flag, zoomed or not, for all windows, and the window it last zoomed: FULL(TRUE) while the
  flag is set and FULL(FALSE) while it is not do nothing, and FULL() turns it over. Unzooming puts the front window
  back to its own rectangle when it is the one last zoomed; otherwise FULL zooms the front window, the flag staying
  set, and a window zoomed before stays large (FW1 to FW3, F12). While the flag is set, a window that comes to the
  front by any means (NEW, OPEN, ACTIVATE, the one CLOSE leaves in front) is zoomed in place of the one last zoomed,
  which goes back to its own rectangle, and becomes the one last zoomed (`17.32` in 1.00): a sheet or chart NEW makes
  then fills the screen, and FULL(FALSE) puts it back to its own size (`Zoom Probe`, in 1.5). A chart zooms as a
  sheet does, sharing the flag. A zoomed window's contents fill the screen's whole
  width, from the workspace's top, pixel 55 (the menu bar's 20, the formula bar's line of 16 and a title bar's 19), to
  a pixel past the bottom: 20 rows of 13 pixels (VPAGE scrolled 20, Z02). It scrolls by what it shows; the file keeps
  the window's own rectangle, with the rows and columns that shows (F02). A value that is not a logical gives #VALUE!.
* `MESSAGE(show, text)` shows the text on a line below the formula bar (`61.0c` in 1.00, `68.11` in 1.5; a show
  left out is FALSE, as `MESSAGE(,"x")` gives TRUE and shows nothing, `Macro Sweep`), a line of
  the system font and a pixel, 17 pixels, that it takes from the top of the workspace. Showing it moves every window
  that starts above the new top, 72, down to it, and shortens one taller than the 271 pixels left: V's window, 61 to
  335, goes to 72 to 343, and stays there after MESSAGE(FALSE) (`Window Message` M01–M08). A zoomed window's own
  rectangle moves the same way, and FULL zooms to the smaller workspace; MESSAGE(FALSE) zooms the zoomed window again
  to the larger one. The standard window of NEW and NEW.WINDOW (`17.16`) and Excel 1.5's GET.WORKSPACE(14) count
  from the same top: 305 pixels on a Mac Plus, 288 with the line showing (`Window Message 1.5`).
* `SHOW.CLIPBOARD()` brings up the Clipboard's window (`68.00` in 1.00). It is not a document, so WINDOWS() leaves it
  out, and the next CLOSE closes it, the document behind in front again.
* `VLINE(rows)` and `HLINE(columns)` scroll by that many rows or columns, down or right for a positive count, the
  count taken as a word (`VLINE(0.6)` does nothing, `HLINE(1.5)` scrolls one and `VLINE(-0.5)` one back,
  `Word Arguments`); `VPAGE(pages)` and `HPAGE(pages)` scroll
  page by page (`18.06`, `18.07`, `18.04` and `18.05` in 1.00). A count beyond ±16,384 down, or ±256 across, is
  #VALUE! (`15.0b`; `HLINE(1000)` and `HPAGE(1000)`, `Macro Sweep`). A page
  down or up is the rows the pane shows whole (19): ⌊(*height* − *row height* + 1) ÷ *row height*⌋ below the heading
  row, ⌊*height* ÷ *row height*⌋ in a pane without one, which leaves out a last row whose bottom line alone is cut off
  that SELECT counts as whole (below); a page right the columns it shows whole, at least one, worked out
  again after each page; a page left goes back over the columns before the left one until their widths fill the
  pane less the row headings and the line after them, leaving out a last column that overruns by more than two
  pixels, and at least one column. A pane too small to show a whole row still scrolls by lines, and a page down or
  up moves it no rows (`SIZE(5,5)`, `Tiny Scroll`, `Macro Probes`). With frozen panes (Excel 1.5) the lower-right pane
  scrolls, and GET.WINDOW, which gives the upper-left pane's first row and column, shows no change (`Frozen
  Scroll`).
* `VSCROLL(position)` and `HSCROLL(position)` scroll to a place along the scroll bar, 0 to 1 (`18.02` and `18.03` in
  1.00): the top row becomes ⌊position × 16,383⌋ and the left column ⌊position × 255⌋ (0.5 gives row 8192 and column
  DX). A position outside 0 to 1 is #VALUE! and scrolls nothing. Excel 1.5 adds a second argument: TRUE takes the
  first as a row or column number, 1 to 16,384 or 256 as a word, scrolling to it, and anything outside that #VALUE!
  (`Macro Sweep`); a position left out is #VALUE! (`VSCROLL(,100)`, `Scroll Args`, `Macro Probes`).
* `SHOW.ACTIVE.CELL()` (`1e.0d` in 1.00) and `SELECT` (`1a.0c`) scroll a window to show the active cell (`1e.10`). A
  row out of view, above the top or past the rows shown whole, comes a quarter of those rows below the top: the top
  becomes the row less ⌊rows ÷ 4⌋, at least row 1. A column out of view, left of the left one or past the last
  shown whole, comes after the columns before it that fill no more than a quarter of the pane: with *room* the
  pane's right edge less the row headings (as wide as the row after the last whole one needs), the left column goes
  back from the column one at a time while the widths before it are no more than (*room* + 2) ÷ 4 and, with its own,
  less than *room*. A row or column in view stays where it is. SELECT(!$Z$100) from A1 made row 96 and column Y the
  top left; S01 to S25 go both ways by wide and narrow columns.
* `UNLOCKED.NEXT()` and `UNLOCKED.PREV()` move the active cell as the Enter key does (`1e.05`, `1e.06` and
  `1e.07` in 1.00; `Unlocked Cells`): forward or back along the rows of its range of the selection, from the end of
  one row to the start of the next, and from the end of the range to the start of the next range, round from the
  last to the first. A cell in a hidden column is passed over, and from one nothing moves. On a protected document
  they stop only at an unlocked cell, and a selection of one cell stands for the cells in use, those of the file and
  any given a value or formatting since (spec §6.1): from A1 with B2 and C4 unlocked, B2, C4, B2. The active cell
  and its range are first kept within the cells in use, so from E10 on a sheet using A1:B4 the next is still B2. With
  nowhere else to go, such as on a protected sheet with no unlocked cell, the active cell stays. A one-cell
  selection moves with the active cell; a larger one stays. Both give TRUE.
* `SELECT.LAST.CELL()` selects the cell in the last row and column of the cell table (spec §6.1), Z100 on a sheet
  whose last cells are Z100 and F40, and scrolls only as far as it must to show it, as FORMULA.GOTO does (`1e.12`).

Every scroll goes through one procedure (`18.01` in 1.00), which keeps the rows to 1–16384 and the columns to A–IV
and does nothing for no move. It works out the rows and columns the pane shows, as GET.WINDOW counts them, and moves
the pane's pattern phase (spec §13) by the pixels scrolled right less those scrolled down, modulo 8, but by 7 for a
scroll longer than 32,767 pixels either way (`VSCROLL(0.5)` from row 4: 106,444 pixels, phase 7 to 6); the pane
sharing its rows moves by the rows, the one sharing its columns by the columns. It then sets the row headings' width
(`18.00`) for the number of the last row that shows: three digits up to row 999, four up to 9999 and five above, the
width growing by the digit's width with each (29, 37 and 45 pixels in Geneva 10, the room beside the digits
5 pixels, as NEW.WINDOW's do).

In a split window every one of these commands, FORMULA.GOTO and SELECT.LAST.CELL among them, scrolls the active
pane (spec §13), in its own rectangle (`09.00` in 1.00): an upper pane runs from the window's top to the horizontal
split and a lower one from 4 pixels past it to the scroll bar, a left pane from the left to the vertical split and a
right one from 4 pixels past it; only the upper panes show the heading row and only the left ones the row headings.
A scroll of rows moves the pane beside the active one too, a scroll of columns the one above or below it (`18.08`),
and each moves both panes' phases. `18.00` then works out every pane again from its top row and left column: the last
row of the upper and of the lower panes, the row headings as wide as the larger of the two needs, then the last
column and last whole column of the left and of the right panes. With the lower right pane active, VSCROLL(0.6)
shows rows 9830–9840 there and widens the headings to 37 pixels, though the upper panes still show rows 1–9 (`Window
Commands` QD07). Driver ran the same commands with each pane of `Render Split Both` active (QA to QD) and with the
second pane of a window split across (QH) and down (QV). ACTIVATE.NEXT in a macro goes to the next window from a
split one too, not to its next pane (Q11 saved Driver).

Excel 1.5 splits a window and freezes its panes from a macro (`Split Panes`: 62 cases on a 493 × 274 window in Geneva
10, rows 13 pixels, columns 75, row headings 29):

* `SPLIT(columns, rows)` (`0f.47` in 1.5) puts the vertical split after as many columns from the upper-left pane's
  left column, the row headings first: the whole columns' widths (doubled while formulas show), then the fraction of
  the next one's width cut to a pixel (`0f.45`), less a pixel; the horizontal split likewise after the heading row and
  ⌊*rows* × *row height*⌋ pixels, less one (`0f.44`), worked out in 16 bits: a product past 32767 pixels gives
  #VALUE!, and one below −32768 wraps round, so SPLIT(1,-1E+300) splits a pixel down ([Excel bugs](ExcelBugs.md),
  `Macro Sweep`). SPLIT(3,6) splits at 253 and 90, SPLIT(2.5,3.5) at 215 and 57,
  SPLIT(2.7,3.7) at 230 and 60, SPLIT(0.5,0.5) at 65 and 18. A count of 0, or one that comes to no pixels
  (SPLIT(0.1,0.1) without headings: 6 and 0), removes that split; one left out keeps it; text and logical values are
  numbers. A window not split before starts its right panes at the left column plus the whole columns, and its lower
  panes at the top row plus the whole rows (SP02, SP11: from row 82 and column U, SPLIT(2,3) starts them at row 85 and
  column W); a split moved keeps them where they were (SP12). A split that leaves the right or lower panes less than
  19 pixels, the split bar and the scroll bar, is stored negated and makes no pane (SPLIT(20,30): −1528 and −402).
  The active pane loses the side whose split goes (SP30). A negative count gives #VALUE!, but negative rows only after
  the columns have set the right panes' first column (SP05, Excel bugs), and so does SPLIT while the panes are frozen.
* `FREEZE.PANES(freeze)` (`0f.3e` in 1.5) freezes the panes, FALSE unfreezes them and none toggles them; one already
  so does nothing. It gives #VALUE! unless the panes are frozen already or the window is split past the heading row
  with rows left below, or past the row headings with columns left to the right, both when it is split both ways
  (`0e.16`): unsplit, split at 12 pixels with 13-pixel headings, or at 28 with 29-pixel row headings (SP17, FZ18,
  FZ19). The frozen row is the one whose top edge is nearer the horizontal split, at least one below the top row, and
  the frozen column likewise, a column counting when the split passes more than half its width; a split hidden by its
  window's size counts by its size. Each split then moves onto its line (`0f.40`): the rows from the top row to the
  frozen one and the heading row, less a pixel, and the columns from the left one to the frozen one and the row
  headings, less a pixel (SPLIT(1.5,2.5), at 140 and 44, freezes at row 3 and column B, 38 and 103). The lower panes
  start at the frozen row at least, the right ones at the frozen column, a pixel past the line rather than 4 (`09.02`),
  and the lower-right pane becomes active. Unfreezing leaves the splits as they are (SP19, SP34).
* While the panes are frozen, the lines move with the cells they follow (`09.15`): COLUMN.WIDTH (`0d.24`), DISPLAY
  (`0d.1f`), FONT, and INSERT and EDIT.DELETE place them again from the frozen row and column, which keep their numbers
  (FZ01: deleting a wide column A moves the line from 248 to 178; FZ02: Monaco 12, 16-pixel rows, puts it at 63 and
  204).
* `ACTIVATE(text, pane)` (`0f.23` in 1.5) makes pane 1 to 4 active (upper left, upper right, lower left, lower right)
  in the window the text names, or the front one with none; a pane its splits do not make, or a number outside 1 to 4,
  gives #VALUE!, and with frozen panes the lower right one stays active (FZ07–FZ09, FZ26–FZ28).
* SIZE, MOVE and FULL hide a split that leaves the right or lower panes no more than the scroll bar past their split
  bar, and show one hidden again once it fits (`17.0a` in 1.00, `0f.10` in 1.5): SIZE(200,100) on a window split at
  253 and 90 hides both (FZ23).

Whole columns inserted or deleted take their widths with them, and the columns inserted, or left at the right by those
deleted, are the standard width, ten digits and 5 pixels (`4d.03` and `4d.06` in 1.00, `54.03` and `54.06` in 1.5).
INSERT and EDIT.DELETE take a selection of the whole sheet as whole columns (`4d.07` in 1.00, `Print Commands` PB27).

The print commands (`Print Commands`, 86 cases in Excel 1.00 and the same in Excel 1.5, which does the same in every
case but for the printer driver's version in a new print record, docs/Display.md):

* `SET.PAGE.BREAK()` (`50.00`) adds a manual page break above the active cell and one left of it, none above row 1
  or left of column A, each list kept in order and holding a break once (spec §14): from C5, column break 1 and row
  break 3, and from D6 with C5:E8 selected, 2 and 4 (PB01–PB09). `REMOVE.PAGE.BREAK()` (`50.01`) removes both, giving
  #VALUE! when there is neither (`0c.17`), so from C7 it removes the column break C5 set and leaves its row break
  (PB10–PB13).
* A break belongs to the row or column after it: inserting or deleting whole rows or columns moves it with that row or
  column, and deleting that one deletes the break (`50.06`, `50.07`): row 2 deleted moves row break 3 to 2, row 4
  deleted (the break's own number) moves it too, row 5 deleted removes it (PB14–PB27). Shifting part of rows or
  columns and moving cells, whole rows included, leave the breaks where they are.
* `SET.PRINT.AREA()` (`51.35`) defines `Print_Area` as the selection, every range of it, through the name code
  (`14.1a`): `$A$1:$B$2,$D$4:$E$5` (PA01–PA05). `SET.PRINT.TITLES()` (`51.36`) defines `Print_Titles` when the
  selection can be print titles (`51.37`): at most two ranges, each whole rows or whole columns, two of them not both
  rows or both columns, the whole sheet counting as both; otherwise #VALUE! (PT01–PT08).
* After either, a name defined or deleted (`14.19`), a column width, or an edit that moves references (`4f.02`),
  Excel works out the state's print fields again from the names in the third and fourth slots of the name table,
  whatever they are called (`51.38`, `51.39`; spec §6): whether `Print_Area` refers to cells and, when one range,
  that range; the width of the title columns, the sum of their widths, or with a TTY printer chosen of the
  characters it prints each in (`51.27`: 11 for 75 pixels in Geneva 10, `Tty Print Titles`); and the number of title
  rows. Choosing the printer leaves the width as it was until the next of these. Titles that
  cannot be titles count as none (PC01–PC09). SET.DATABASE and SET.CRITERIA do not (`14.1a` alone).
* `PAGE.SETUP(header, footer, left, right, top, bottom, headings, gridlines)` (`51.04`) sets what is given, starting
  from Page Setup's defaults (docs/Display.md) on a document with no print record, and stores the printable rectangle
  the margins leave: the paper less each margin's dots, truncated (0.79 inch is 56 dots down), within the page
  (PS28–PS30). Text and logical values serve as numbers (`"0.5"`, TRUE as 1), and numbers as text (header `1`); empty
  text is no header. A negative margin, margins that leave no room (left 8 inches on US Letter, or 4.3 each side), a
  margin that is not a number, or headings or gridlines that are not logical give #VALUE! and change nothing, a
  document with no print record keeping none (PS04, PS16–PS37). Given gridlines also set the printer message, as the
  text TRUE or FALSE (Excel bugs; PS01, PS08, PS11, PS15), which in the French 1.01 is `VRAI` or `FAUX`, as a logical
  value taken as text is (Text and conversion, above; `Page Setup Gridlines On` and `Off`). With a TTY printer chosen it is
  `PAGE.SETUP(header, footer, left, width, top, length, headings, message)` (`51.05`): the third to sixth arguments
  set the print record's TTY left margin, print width, top margin and print length, numbers taken whole from −32767
  to 32767, and the eighth the printer message, leaving the margins in inches and the gridlines as they were (`TTY
  Setup`).
* `PRINTER.SETUP(type, port, baud)` (`51.03`) chooses the printer: type 1 a Macintosh printer, 2 a TTY printer; port
  1 the printer port, 2 the modem port; baud 1 to 6 for 300, 600, 1200, 2400, 4800 and 9600, kept in the workspace
  (spec Appendix B) as each less 1. Each is a number taken whole (`"2"` and TRUE serve, 2.9 is 2), the one chosen
  when left out. The port and baud rate are looked at only when the type is TTY, given or kept, so with a Macintosh
  printer an out-of-range port or baud rate is not refused, though text that is not a number still is. One out of its
  range gives #VALUE! and changes nothing; otherwise TRUE. A Macintosh printer keeps the TTY port and baud rate chosen
  before. Excel 1.5 gives the same for every call (`Printer Setup`).
* `PRINT(range, from, to, copies, feed)` (`51.07`) prints the active document: range 1 every page or 2 the pages from
  `from` to `to` (1 and 9999 when left out, 0 to 32767, `to` not before `from`), 0 to 32767 copies, and feed 1 or 2;
  `from` and `to` are looked at only for a range of pages, though each argument given must be a number. One out of
  range gives #VALUE!. Excel 1.5 (`58.07`) takes `PRINT(range, from, to, copies, draft, preview, what, color, feed)`:
  a logical fifth argument is passed over and a number there is the feed, as in 1.00; the preview and color are
  logical values, `what` is not looked at, and the ninth is the feed again. Printing gives a document without a print
  record Page Setup's defaults, the record PAGE.SETUP gives it, and TRUE (`Print Arguments`). To a TTY printer it
  gives none, printing with Excel's own TTY settings, and sends the printer message even when there are no pages
  (docs/Display.md, "Printing to a TTY printer").
  * The arguments go into the print record's job (first and last page, copies, and feed 1 continuous or 2 cut sheets),
    and a feed left out is the last PRINT's. Excel prints every copy in turn, each the pages numbered from the first
    to the last asked for of those the sheet has (`51.18`, `51.1c`), and with cut sheets asks for each sheet before its
    page. Each page is drawn as Print Preview records it (Display, "Printing and Print Preview").
  * Excel 1.5's preview argument shows the same pages in Print Preview instead: `PRINT(1,,,1,FALSE,TRUE)` pages 1 to
    3 of three, `PRINT(2,2,3,1,FALSE,TRUE)` from "Preview: Page 2" to 3, and a range past the last page, pages 5 to 9,
    nothing at all; each gives TRUE, closed with Cancel. The pictures in Excel's memory were the library's byte for
    byte (`Print Macro`).
  * A chart prints on one page whatever the range (`51.34`): each copy the header, the chart and the footer, page 1
    (Display, "Printing a chart"). Print Preview refuses a chart with an alert (`0x1D2` in 1.00).
  * The runner hands the pages to the host's `Print` as an `ExcelPrintJob`: the pages, copies, feed, whether it is a
    preview, and each page's picture. A range with no pages hands nothing. A chart's job has its `Chart` and one page,
    whose picture `GetChartPicture` draws with the System's fonts; the runner does not carry out PRINT's preview of a
    chart.

The runner carries out NEW.WINDOW, FULL and MESSAGE given the screen's size (`Mac.ScreenWidth` and
`Mac.ScreenHeight`, the workspace's height as GET.WORKSPACE(14) gives it with no message showing, the screen's less
37).

The runner does not carry out TABLE with one argument, which takes its second input from whatever an earlier
procedure left on the stack (Excel bugs).

### Editing array formulas and tables

An array formula or a table (spec §12.6) is changed whole or not at all. Before most edits Excel 1.00 checks the
rectangle the edit changes (`03.13` in 1.00): an array or table that reaches across an edge of it, overlapping it
without lying inside it, refuses the edit with the alert "Illegal array operation" or "Illegal table operation".
Cells that move are checked for more: a table must move with the row above it, which holds its formulas, and the
column to its left, which holds its values, so one may not start in the moved rectangle's top row or left column,
nor in the row just below it or the column just right of it. Edits that work line by line check instead that no
line splits an array or table (`2c.08` in 1.00): no table cell may be in the range, and an array must lie in a
single row of it (a single column, when SORT puts columns in order). Some refused commands give #VALUE!, others TRUE;
either way a refused edit changes nothing. Checked in Excel 1.00 with an array `{=A3:A5*2}` over C3:C5 and a table
over C10:D13 (`=B10*10` in D10, column input B10), each case on its own sheet (`Array Editing`, 112 cases):

* `INSERT` checks the cells it moves, from the inserted cells to the end of the sheet in the band of rows or
  columns that move; `EDIT.DELETE` the deleted cells, which may hold a whole array or table (I24, A04), and the cells
  it moves. Refused, #VALUE! (A02, A14, T02, I01–I04, I16, I17, P05, P10, Q07).
* `CUT` and `PASTE` checks the cut cells as cells that move and the cells pasted over, leaving out arrays and tables
  inside the cut cells (I08 pastes C3:C5 on C4); refused, #VALUE! (A07, T04, I05, I06, I09, P24). An array or table
  moved whole keeps working: its range, its cells' pointers to its first cell, an array's shared expression and a
  table's inputs all follow (A06, A17, T05).
* `COPY` and `PASTE` within one sheet gives #VALUE! and changes nothing when the paste overlaps the copied cells
  and they are not where one of its copies goes: each way, the copied cells must start a whole number of copies
  from the paste's first cell (`3e.0d` in 1.00, which shows "Selection is invalid"). So A3:A5 pasted at A4, A5 or
  A1 is refused (R24, R31, `Paste Above Copied`), and A3:A4 on A2:A5 (`Paste Tiled Across Copied`), whatever the
  cells hold; pasted onto themselves (P17, Q05), or A3 on A1:A5 and A3:A4 on A1:B4, they are pasted
  (`Paste Cell Tiled Over Itself`, `Paste Tiled Both Ways Over Copied`). Otherwise each copy is checked as it is pasted; a refused one stops the paste with the alert, the
  copies before it stay, and `PASTE` still gives TRUE (A12, P01, P26, Q02). A copied part of an array pastes as an
  array over the cells it lands on, its relative references moved by as far as its first cell is from the copied
  array's: C4 of the array pasted at H7 is `{=F7:F9*2}` (A09). A copied table cell pastes as its value (P25, T12);
  the formula row and input column copy as other cells.
* `PASTE.SPECIAL` pastes formulas as `PASTE` does, arrays and table values included (R06, R09), and values as values
  (I19, R08: values over a whole array replace it). With an operation (`2c.08` in 1.00, called from `3e.05`), a
  paste landing on a table cell is refused, and so is one landing on any array cell when more than one cell was
  copied (R10); with one cell copied, the operation combines the array's formula where it lands on the array's first
  cell (R28, R30: 1 added to `{=A3:A5*2}` is `{=(A3:A5*2)+1}`) and leaves its other cells (R11). Refused, TRUE.
  Copied array and table cells pasted with an operation are not arrays or tables where they land (W10–W20): a table
  cell is its value, entered as typed (10 added to 1 is the integer 11; onto an empty cell the integer 10), and an
  array cell is the array's formula moved to that cell as a copy moves it, an ordinary formula, or its value when
  pasting values. So C5 of `{=A3:A5*2}` over C3:C5 is `=A5:A7*2` moved: copied with C3:C4 to F3:F5, where F3 holds
  `=SUM(C3:C5)`, F4 nothing and F5 `=SUM(A3:A5)`, the operation 2 gives `=(SUM(C3:C5))+(D3:D5*2)`, `=D4:D6*2` and
  `=(SUM(A3:A5))+(D5:D7*2)` (W14).
* `FILL.DOWN` and `FILL.RIGHT` paste the first row (or column) into each of the others as `PASTE` does: from part of
  an array each gets an array of its own (R01: C5 of the array filled into C6:C7 gives `{=A6:A8*2}` and
  `{=A7:A9*2}`; R02: the whole array filled right is `{=B3:B5*2}` over D3:D5), and from a table its values (R03). The
  filled cells are checked: part of an array or table there refuses the fill, which still gives TRUE (A16, I13); a
  whole one is overwritten (I14, P12).
* `CLEAR(1)` and `CLEAR(3)` of part of an array or table give #VALUE!; of a whole one they remove it (A10, A13, T07,
  T08, P15, P22). `CLEAR(2)` and `FORMAT.NUMBER` change formats only and are not checked (I22, I23). `FORMULA` into
  an array or table cell gives #VALUE! (A11, T11); into the formula row or input column it recalculates the table
  (I12, T09, P16). `FORMULA.ARRAY` over a whole array replaces it, over part gives #VALUE! (I10, I11); so does
  `FORMULA.FILL` (P21, P23). `TABLE` checks the table's cells, the selection less its first row and column
  (`4b.06` in 1.00): over part of an array #VALUE! (R15), over a whole table it makes it again (R21).
* `SORT` refuses a range that splits an array or table with #VALUE! (I20, I21); an array that moves whole goes
  with its line, its relative references moving as a copy's do, and keeps the values it had, though what depends on
  its cells is recalculated (R04: the array moved from column C to A is `{=#REF!*2}` still showing 2, 4, 6; R05).
* `DATA.SERIES` refuses a selection that splits an array or table, its lines taken as rows whichever way the series
  runs, and gives TRUE (`4c.14` in 1.00; R12, R23); a one-row array inside it is overwritten (R27).
* `EXTRACT` empties an array or table reaching into the cells below the names, all of it, and fills them as usual
  (R13, R14, W28–W31, W39, W40: names over one results column of a two-column table empty both). A table's formula
  row and input column are other cells: emptied only where they lie below the names, and a table whose input column
  is emptied stays and works out from the empty cells (W28: 0 in each result).

The runner does all of this.

Like Excel, the runner recalculates after each change only what the change touches ("What a change recalculates"
below).

## Tables

A table (the TABLE command, spec §12.6) works out one formula again and again with other values in its input cells.
With a column input the formulas are in the row above the table and the values in the column to its left; with a
row input the formulas are in the column to the left and the values in the row above; with both, the formula is in
the corner and each cell takes the row input from above its column and the column input from the left of its row.
Each cell holds its formula's result with the input cells holding those values, and every formula that depends on
an input, however indirectly, follows it, while `SUM` over an input still leaves out text in it. A blank value is 0
and TRUE 1; text gives #VALUE! wherever the formula does arithmetic on it. A constant where the formula belongs
fills its column (`txt`), and an empty one gives 0. An input cell may hold a formula; the table sets it over. A
deleted input is #REF! (`Tables`, `Table`, `Table Deleted Input`).

## Arrays

Each cell of an array formula shows its own element of the result, by its place in the range: a result one row or
one column wide repeats across the other way, and a cell past the end of a longer one is #N/A (`{=A1:A3*2}` over four
rows ends in #N/A; over two columns both are the same). The token classes the compiler stores (spec §15.2) say how
each operand is taken:

* A value-class range, array or array function gives one value. In an array formula that is the cell's element,
  with the same repeating and #N/A, so `{=A1:A3+B1:B2}` gives #N/A in its third row and `{=SQRT(A1:A3)}` the root
  of each. In a normal formula a range gives the cell in the formula's row or column (or #VALUE!), and an array or
  an array function its first element: `=LINEST(…)` is m, `=TRANSPOSE(A1:A3)` beside neither is #VALUE!. A
  value-class single cell is its value, even in an argument that takes references, where the compiler would have
  written it reference-class: a WKS import leaves `B1` value-class in `HLOOKUP(A1,$A$1:$J$3,B1)`, so text in B1 is
  converted as a value, #VALUE!, where the typed formula's reference to text is #REF! (`WKS Precedence`,
  `Lookup Text Index`; [Import](Import.md#wks-formulas)).
* An array-class range or function result is taken whole, and the operators work on it element by element over the
  larger of each dimension: `{=SUM(A1:A3*B1:B3)}` adds the products, `=INDEX(LINEST(…),2)` is b.
* `IF` with a range or array of conditions picks element by element; `ROW` and `COLUMN` of a longer range give
  arrays of its rows and columns (`{=ROW(A1:A3)}` is 1, 2, 3); `ROW()` and `COLUMN()` give each cell's own.
* `TRANSPOSE` turns an array-class range (a union's first area) or an array on its side; anything else is the one
  value it gives.
* `LINEST`, `TREND`, `LOGEST` and `GROWTH` (`41.00`) fit y = mx + b by least squares on one x, the x values 1, 2, 3
  … when left out. Σx, Σx², Σy and Σxy are added up row by row, y taken as ln y for `LOGEST` and `GROWTH`, then
  with D = nΣx² − (Σx)², m = (nΣxy − ΣxΣy)/D and b = (ΣyΣx² − ΣxΣxy)/D, each through `EXP` for `LOGEST` and
  `GROWTH`. An overflow or a division by zero anywhere is #NUM! (`LINEST({5})`, `LOGEST({1,-2,3})`). `LINEST` and
  `LOGEST` give {m, b}; `TREND` gives x·m + b and `GROWTH` b·mˣ for each new x (the last argument, or the x values),
  each element #NUM! on its own overflow. A y or x that is not a number, empty cells among them, is #VALUE!, as is
  a plain value where a range or array belongs (`LINEST(5)`) or a left-out x before a new x; a union or x values of
  another shape are #REF!. All four compare the shapes before reading the values, so `LINEST(D3,E1:E3)` of a text
  cell and `GROWTH(H1,E1:E3,{"a",TRUE,3})` are #REF! (`Calc Sweep`, `Calc Fuzz S9`). `LOGEST` takes ln of each y as
  it reads it, and stopping at a y that is not a number after one at or below 0 leaves the overflow flag set for the
  next formula (Excel bugs). A new x that is not a number makes the whole result #VALUE! in an array formula or an
  array-class call, but a normal formula works out only the first element, so `=TREND(…,{8,"a"})` gives the
  value at 8 (`Array Formulas`, `Array Formulas 2`).

## Database functions

`DCOUNT`, `DSUM`, `DAVERAGE`, `DMIN`, `DMAX`, `DSTDEV` and `DVAR` (`12.06` in 1.00) take a database, a field and
criteria, each database and criteria one area with at least one row under its first. Otherwise they are #VALUE!. The
database's first row names its fields, and each row after it is a record. The criteria's first row names fields too,
and each row after it is an alternative: a record matches when every cell of some row matches it (`12.03`). The
field's numbers in the matching records are then counted, added and so on as `COUNT`, `SUM`, `AVERAGE`, `MIN`, `MAX`,
`STDEV` and `VAR` do. So no matching numbers give 0 for `DSUM`, `DMIN` and `DMAX` and #DIV/0! for `DAVERAGE`. Text and
logical values are left out, and the first error among them is the result, except for `DCOUNT`, which leaves errors
out too (`Database 01`–`04`, `Database Headers`).

* The field is a column counted from 1 (a number truncated, TRUE as 1), the name of one in the first row without
  regard to case (`4c.12`), or a cell holding either; anything else, 0 or past the last column is #VALUE!. The
  column is worked out in a word, as `VLOOKUP`'s is (Arguments, above): 32768 or more is #VALUE!, and a field far
  enough past the database wraps negative, passes and names no cell, so `DSUM(J1:L5,32767,N1:N2)` is 0 and `DAVERAGE`
  of it #DIV/0!. An error given as an argument is the result, the first from the left (`DSUM(J1:L5,"Price",#N/A)`
  and `DSUM(J1:L5,#N/A,5)` are #N/A, `Calc Sweep`, `Calc Fuzz S9`). Leaving it
  out (`DCOUNT(db,,crit)`) counts the matching records; for the other six it is #VALUE!.
* A criteria name is matched to a field the same way (`4c.11`). An empty criteria cell matches every record.
* A number, TRUE, FALSE or an error in a criteria cell matches a record holding the same: numbers compare by their
  bits as signed 64-bit integers, the two swapped when both are negative, so −0 is below 0. A logical value and an
  error never match each other, and nothing matches an empty record.
* Text (`4c.20`) starts with an optional operator, `<`, `>`, `<=`, `>=`, `=` or `<>`, and the rest is read as a typed
  entry is when it can be: a number with spaces, a sign, `$`, commas or `%`, a date or time, TRUE, FALSE or an error
  (`> -1`, `>$1,000`, `>5%`, `>1/1/84` and `true` all do), the logical values and errors in the release's words, so
  the French 1.01 reads `vrai` and `#VALEUR!` and keeps `true` as text, as its typed entry does (Text and conversion,
  above). Otherwise it is text, which matches only text, compared
  without regard to case or accents. With no operator a record need only start with it (`ap` matches `apple`), and
  with no operator, `=` or `<>` the characters `?` and `*` are wildcards (`4c.1f`; `*e` matches any text with an
  `e`), while after `<`, `>`, `<=` or `>=` they are characters (`>a*` matches every name starting `a`, then a letter).
  `=` alone matches an empty record, `<>` alone any other, and any other operator with nothing after it matches
  nothing.
* A criteria name that names no field, or no name at all, makes its cells computed criteria (`4c.1b`, `4c.1e`). A
  formula there is written for the first record and worked out for each: each reference into the database's columns
  whose row is relative moves down by the record's distance from the first, so `=E3>5` looks at the record after
  each one and `=SUM(E2:E3)>10` at each record and the next. References outside the database's columns, and absolute
  rows, stay put (`=H2>6`, `=E$2>5`). TRUE, a number other than 0 and the text TRUE match; so does a constant of
  those, and an empty cell. Anything else, an error among them, does not.

## References

* An intersection with no cells is #NULL! (the compiler stores it as a memory error, spec §15.2): `=D1 E1`,
  `=SUM(D1:E2 F5:G6)`. Recalculation takes a memory area's cells from its stored list, so one stored empty is #VALUE!
  as a value (`Recalculated`). An intersection of more than one cell beside neither the formula's row nor its column
  is #VALUE! as a value, and `SUM` adds its cells (`Calc Intersections`, the same in 1.00 and 1.03).
* `ROWS` and `COLUMNS` of a reference to more than one area are #REF! (`=ROWS((F1:F2,G3))`, `Typed Formats`), and of a single value #VALUE! (`=ROWS(1+1)`, `Lookup Values`).

## Excel 1.5's worksheet functions

Checked in Excel 1.5 (`Functions 1.5 Text`, `Info`, `Math`, `Stats` and `Edges`, `Matrices Typed 1.5`, recalculated
on opening, and `IS Functions`):

* `LEFT` and `RIGHT` take n characters (1 left out, truncated), all of them past the end; a negative n, −0.5
  among them, is #VALUE!. `FIND` matches case and accents exactly (unlike `SEARCH`), from a start (1 left out)
  between 1 and the length + 1, where empty text is found; anything else, or text not found, is #VALUE!.
  `REPLACE(old, start, n, new)` replaces n characters from start, appending past the end; a start below 1 or past
  255, or an n that is negative or past 255, is #VALUE!, but an error in any argument comes first, the first from the
  left (`REPLACE("abcdef",FALSE,1,#NUM!)` is #NUM!, `Fuzz Questions`). `SUBSTITUTE` replaces each occurrence left to right without
  overlapping (`SUBSTITUTE("aaa","aa","b")` is `ba`), or the instance'th (truncated, below 1 or from 32767
  #VALUE!, whatever the texts: `Substitute Instance`), matching case; empty old text changes nothing. The function table types `FIND`'s start,
  `REPLACE`'s start and n and `SUBSTITUTE`'s instance as text, so each is taken as text and then read as a number,
  as `SEARCH`'s start is: TRUE and an empty cell are #VALUE! (`Calc Sweep`). `EXACT` compares exactly.
* `CODE` is the first character's Mac Roman code (`é` is 142; empty text is #VALUE!) and `CHAR(n)` its character
  for n from 1 to 255, truncated. `UPPER` and `LOWER` change accented letters too. `PROPER` capitalises a letter
  after anything but a letter, digits included (`2Nd`, `O'Neil`). `TRIM` removes spaces before and after and makes
  each run of them one, leaving tabs; `CLEAN` removes the codes below 32 and keeps DEL.
* `T` gives text as it is and anything else empty text, `N` a number as it is, TRUE 1 and anything else 0; both pass
  an error, and take a reference's first cell. `DATEVALUE` gives a typed date's day and `TIMEVALUE` its fraction of a
  day, cut toward zero, so of a negative time `DATEVALUE("-1:30")` is −0 and `TIMEVALUE("-1:30")` −0.0625 (Text and
  conversion, above; `Fuzz Questions 2`).
* `LOG(x)` is `LOG10`; `LOG(x, base)` is LN x / LN base, so `LOG(1000,10)` is one unit low; a base of 0 or 1 is
  #DIV/0! whatever x is (`LOG(-1,1)`), and otherwise x or base not above 0 #NUM! (`Search Log`). `TRUNC` keeps the sign of zero (`TRUNC(-0.5)` is −0). `FACT(n)`
  multiplies n × (n − 1) × … × 2 in that order (`FACT(25)` one unit below the product taken upwards), #NUM! for a
  negative n, −0.5 among them, or past 170.
* `MDETERM`, `MINVERSE` and `MMULT` (`4b.00` in 1.5) take areas or arrays of numbers only; anything else, a single
  number or a single cell included (`MDETERM(D1)`, where `MDETERM({5})` is 5), is #VALUE!, and so is a matrix of the
  wrong shape. The determinant comes from Gaussian elimination
  (`4b.01`): for each column the row below with a strictly larger magnitude is swapped in from that column on, then
  each lower row with a non-zero element there takes f = element / pivot and adds −(pivot row × f) to its later
  columns; the diagonal is multiplied from the top left and negated after an odd number of swaps. So
  `MDETERM({2,1,1;1,3,2;1,0,0})` is −0.9999999999999998. `MINVERSE` reduces the matrix with the identity beside it
  the same way and solves each column from the bottom row up (`4b.02`); a singular matrix divides by zero there,
  #NUM!. `MMULT` adds each row-by-column product in turn. A flag raised on the way makes any of them #NUM!.
* `SLN` is (cost − salvage) / life. `SYD` and `DDB` (`2f.19`, `2f.1a` in 1.5) need a salvage of at least 0, a life
  above 0 and a period above 0 up to the life, or are #NUM! (`2f.18`). `SYD` is (cost − salvage) × ((life + 1) −
  period) / ((life + 1) × life / 2). `DDB`'s book value is cost × (1 − 2/life)^(period − 1) (cost while period − 1
  is not above 0), and it gives the book value times the rate, or the book value less the salvage when that is no
  more, 0 when negative; fractional periods work (`DDB(1000,100,5,2.5)` is 185.90320061796).
* `IPMT(rate, period, periods, pv, fv, type)` (`2f.1b`) is FV of PMT's payment and pv over period − 1 periods (period
  − 2 with payments at the start, 0 in the first period then), times the rate; a period below 1, or past periods + 1,
  is #NUM!. `PPMT` (`2f.1c`) is the payment less IPMT ([Excel bugs](ExcelBugs.md): Excel takes an earlier payment in
  the first period with payments at the start).
* `PRODUCT`, `STDEVP` and `VARP` take numbers as `SUM` does; `PRODUCT` of none is 0, `VARP` is `VAR`'s sums over n,
  and `STDEVP` its square root; no numbers is #DIV/0!. `COUNTA` counts every value but an empty cell, errors and
  empty text included. `DPRODUCT`, `DCOUNTA`, `DSTDEVP` and `DVARP` work as the other database functions; `DCOUNTA`
  counts the field's values of any kind, and with no field it is 0.
* `CELL(type, reference)` reports the reference's first cell, or the active window's active cell, whichever document
  that is. With the document's own window in front that is the document's active cell, which the library reads from
  the window the file saves (`Cell Active Window`: X9, selected before Excel recalculated); recalculated on opening
  under the harness it is Driver's A1 (`CELL("address")` is `Driver!$A$1`, `Cell No Reference`). It gives: `address` (`$D$1`),
  `col`, `row`, `contents` (0 when empty), `protect` (1 locked), `type` (`b` empty, `l` text, `v` otherwise),
  `width` in whole characters as `GET.CELL(16)`, `prefix` (for text `'`, `^` centred, `"` right, `\` fill; nothing
  for other values), and `format`: `G` for General, `D1` d-mmm-yy, `D2` d-mmm, `D3` mmm-yy, `D4` m/d/yy (with or
  without h:mm), `D6` h:mm:ss AM/PM, `D7` h:mm AM/PM, `D8` h:mm:ss, `D9` h:mm, `G` for any other format with a date
  or time part (`d`, `mmmm d, yyyy`, `h`, `m/d`, `mmm`) or no digit placeholder (`@`), or else P (a percentage), S
  (scientific), C (currency) or F with the first section's decimal places, read from the first section alone and
  ignoring commas (`#,##0` F0, `0.000` F3, `0.0;(0.0)` F1, `$#,##0;($#,##0)` C0, `0.00;[Red]-0.00` F2;
  `Formula Gaps`). `filename`,
  `color`, `parentheses` and anything else are #VALUE!.

## Comparisons and logic

* Text compares without regard to case (`"a"="A"`) or accents, letter by letter as names do (spec §11): `"é"="E"`,
  `"Æ"="ae"`, `"ø"="o"` and `"é"<"f"`, but `ß` and `ı` are letters of their own (`"ß"="ss"` is FALSE). `SEARCH` finds
  the same way (`SEARCH("é","cafe")` is 4; `Text Accents`). Text compares as text even when it looks like a number
  (`"10"<"9"`).
  Numbers sort before text, and text before TRUE and FALSE (`1<"a"`, `"a"<TRUE`, `TRUE>1`).
* TRUE and FALSE are 1 and 0 in arithmetic; `"TRUE"` is TRUE in `AND` and `IF`. The French 1.01 reads its own
  names instead, in any case: `AND("vrai")` is TRUE and `IF("faux",1,2)` 2, while `AND("TRUE")` is #VALUE! (`French
  Formats`).
* `AND` and `OR` convert a value given directly (a number is TRUE unless 0, `"TRUE"` is TRUE, other text #VALUE!), but
  take only TRUE and FALSE from a reference or an array, passing over numbers, text and empty cells. With no logical
  value to go by they are #VALUE!: `OR(E1:E3)` of numbers, `OR({1,2,3})`, `AND(F1:F3)` of empty cells. So
  `OR({FALSE,1})` is FALSE and `AND({TRUE,0})` TRUE. An error anywhere is the result (`Calc Types`, Excel 1.00 and
  1.5).
* `IF` works out only the branch its condition takes: the jump after the condition skips the first branch when it
  is false, and the skip after the first branch passes the rest (spec §15.2). So nothing in the other branch is
  worked out, an error, a `RAND` (the generator does not move) or a call to a function macro alike. A condition that
  is not a logical value skips the first branch too, and `IF` gives its error: `IF(A1,B1+B2,FALSE())` with text in A1
  is #VALUE! even when B2 is in a circular reference, which working out `B1+B2` would reach and so keep the formula's
  result (`WKS Precedence`, Excel 1.5). A condition that is a range or array in an array formula takes every branch
  (Arrays, above); a reference to one cell is a single condition.
* `CHOOSE` truncates its index, and with an array of indexes chooses element by element as `IF` does with an array
  of conditions, an index out of range giving #VALUE! there: `SUM(CHOOSE({2,1},D1,D5))` is D5 + D1, `CHOOSE({1},5,6)`
  the array {5} (`Index Row Choose`). `INDEX` of a one-row array with one number takes it as the column and gives
  that element as an array of one (`COLUMNS(INDEX({1,2},1))` is 1), where with a row and a column it gives the value.
  `MATCH` and `SEARCH` ignore case; `MATCH` and `SEARCH` ignore case. `SEARCH`'s start (1 left out) is typed as text,
  so it is taken as text and read as a number (`SEARCH("b","abc",TRUE)` is #VALUE!, `Calc Sweep`), and must be a
  character of the text, so `SEARCH("","abc",3)` is 3 but `SEARCH("","abc",4)` and `SEARCH("","")` are #VALUE! (`Search
  Empty`, the same in 1.5). `?` and `*` are wildcards, as in a criterion: `SEARCH("*","abc",2)` is 2,
  `SEARCH("b?d","abxbcd")` 4 and `SEARCH("a*d","abc")` #VALUE! (`Search Wildcards`).

## Lookups

What Excel 1.00 to 1.5 give in the `Calc Types` and `Lookup Values` samples (Excel 1.00, 1.03 and 1.5; 1.04 the same
as 1.03), the same in every release but for `MATCH`:

* `LOOKUP`, `VLOOKUP` and `HLOOKUP` give the value they find, not a reference to its cell, though `INDEX` gives a
  reference: `ISREF(LOOKUP(2,E1:E3,D1:D3))` is FALSE, `ROWS` of a lookup #VALUE!, `NPV(0.05,LOOKUP(3,E1:E3,D1:D3))`
  of the text in D3 #VALUE!, and `SUM(LOOKUP(4,{1,2,3,4},D1:D4))` of the TRUE in D4 1 (#VALUE! in Excel 1.5, as for
  `SUM(TRUE)`). An empty cell found gives 0.

* `LOOKUP`, `VLOOKUP`, `HLOOKUP` and `MATCH` search only the values of the looked-up value's type, passing over the
  others and empty cells: `LOOKUP("c",{"a",1,"b"})` is `b`, `LOOKUP(1.5,{1,"a",2})` 1, and `LOOKUP(TRUE,{1,2,3})`,
  `LOOKUP("abc",{1,2,3})` and `LOOKUP("1/2/84",E1:E3)` of numbers are #N/A. The search goes from the start and stops
  at the first value of that type greater than the one looked up, so an unsorted vector gives the last value not
  greater before it (`LOOKUP(20,D1:D8)` over 5, −2.5, 12, 0 among text and logical values is 0). An empty cell looked
  up is 0.
* `LOOKUP` searches the first row of a lookup vector wider than tall, otherwise its first column (a single value or
  element included): `LOOKUP(3,{1,2;3,4},{10;20})` searches 1 and 3 and is 20. With two arguments it gives the same
  place in the last row or column. With three it gives the place found in the result vector: a reference is followed
  along its row if it has one row, otherwise down its column, even past its end (`LOOKUP(3,E1:E3,D1:D2)` is D3's
  value, `LOOKUP(2,{1,2,3},D1)` E1's). A result of more than one row and column is #N/A. An array result after an
  array lookup vector is read along the lookup's direction (`LOOKUP(2,{1;2;3},{10;20;30})` is 20). Across an array
  of one column, the first place gives its second element, in every release (`LOOKUP(1,{1,2},{5;6;7})` is 6), and
  later places read past its end. Otherwise what Excel gives depends on what is
  left over in memory: after a lookup vector that is a reference, down an array of one row, or past an array's end,
  the same formula gave different results on different sheets (`LOOKUP(2,{1;2;3},{10,20,30})` #VALUE! and 20,
  `LOOKUP(1,{1},{5,6})` 1 and empty text, `LOOKUP(1,{1;2},{5})` 1 and #VALUE!), and sheets of such lookups have
  stopped Excel 1.00 and 1.03 or lost every cell of the sheet when saved (Excel bugs). The library gives #VALUE!
  there.
* `VLOOKUP` and `HLOOKUP` search first, so a value not found is #N/A whatever the index; then an index below 1 is
  #VALUE! and one past the table #REF!, for a reference as for an array. The index (`45.05` in 1.00) is a number or a
  cell holding a number, a logical value or nothing; a text cell, a range or a union is #REF!, and so is an array up
  to Excel 1.04 (`Lookup Array Index` in 1.03 and 1.04), where Excel 1.5 takes its first element
  (`VLOOKUP(3,K2:L5,{2,1})` is the second column's value, `{TRUE,2}` the first's and `{0,1}` #VALUE!). The
  index goes through the word routine and the row or column through a word (Arguments, above), so
  `VLOOKUP(3,K2:L5,32767)` and `VLOOKUP(3,K2:L5,-1E+300)`, whose −32768 less 1 wraps to 32767, are 0 (`Calc Sweep`).
* `INDEX`'s row, column and area are words the same way: a negative row or column is #VALUE!, an area below 1
  #VALUE! and one past the areas #REF!, and a column that wraps names no cell, so `INDEX(D1:E3,2,32767)` is 0.
  `ROW` and `COLUMN` of a union are #REF! (`Calc Sweep`).
* `MATCH` of a table of more than one row and column is #N/A. A type that is a reference or array not holding a
  number fails the number routine (`15.0c` in 1.00), which reports #REF!, and MATCH goes on with a type left over in
  memory: every such type acted as 1 in Excel 1.00's sweep, and Excel 1.5 gave #N/A for `MATCH(2,E1:E3,{"a",TRUE,3})`
  (Excel bugs; the library takes 1). `45.00` in 1.00 takes the type's sign with the interpreter's sign test, so a type
  above 0 (2 and 0.5 too) finds the last value not greater, below 0 the last not smaller, and 0 the first equal, and
  the negative zero of a `-0` constant counts as below 0: `MATCH(2,E1:E3,-0)` over 1, 2 and 3 is #N/A and
  `MATCH(2.5,{3,2,1},-0)` 1, in 1.00, 1.03 and 1.5 (`Match Negative Zero`). Type 0 matches text as the criteria do, all of it
  (`45.01` in 1.00 calls `4c.1f`): `?` and `*` are wildcards (`MATCH("a*",{"x","abc"},0)` and
  `MATCH("a?c",{"x","abc"},0)` are 2, `Match Wildcards`) and `MATCH("a",{"ab","a"},0)` is 2. Empty text matches empty
  text, and any other text only as memory is left: the matcher reads whether the last piece of an earlier pattern
  began with `*`, which it never sets for an empty one (Excel bugs). Mostly it is set, so `MATCH("",{"a","b"},0)` is 1;
  in Excel 1.5 a MATCH of other text clears it, so `MATCH("",{"x";""},0)` after `MATCH("ab",{"a","ab"},0)` is 2, until
  an HLOOKUP, VLOOKUP or DCOUNT sets it again (`Match Empty`). The library takes empty text as equal to any text. Excel 1.00 gives for type 0 one more than the place of
  the last value of the looked-up type before the one found, rather than its own place: `MATCH("x",{1,2,"x"},0)` is 1,
  `MATCH(3,G1:G3,0)` with G2 empty 2, and `MATCH(FALSE,D1:D8,0)` 5 for the FALSE in D8 after TRUE in D4. Without other
  types or empty cells before it the two are the same. Excel 1.01 and later give the value's own place (Excel bugs;
  `Text Formats Plain`).
* Excel 1.5's `ISTEXT`, `ISNUMBER`, `ISBLANK`, `ISLOGICAL` and `ISNONTEXT` take a reference whole and look at its
  first cell (`ISNUMBER(D1:D2)` beside neither row is TRUE for 5 in D1); `ISERR` takes a value, so a range beside
  neither row is #VALUE!, an error. `ISERR` is TRUE for every error but #N/A. Empty text is text, not blank: only an
  empty cell is blank. TRUE is not a number (`IS Functions`).

## Errors

* An operator returns the error of its first operand that has one: `1/0+NA()` is #DIV/0! and `NA()+1/0` is #N/A.
* `COUNT(1,"a",TRUE,1/0)` is 2: it counts the number and TRUE. A value given directly counts when it converts to a
  number, so text that reads as one counts too (`COUNT("5")`, `COUNT("$5")`, `COUNT("1/2/84")` are 1; `"a"`, `""` and
  `"TRUE"` are not), where text in a cell or an array never does (`Count Text`, the same in 1.00, 1.03 and 1.5).
* `INDEX` outside its array is #REF!, and of a single value, not a reference or an array, #VALUE!
  (`INDEX(GET.WINDOW(13),2)` with frozen panes, `Formula Gaps`); a row or column of 0 is every row or column, in every release: `INDEX(D1:E4,0,2)`
  is the reference E1:E4 (`ROWS` 4, `SUM` its numbers, as a value the cell in the formula's row or #VALUE!) and
  `INDEX({1,2;3,4},0,2)` the array {2;4} (`Index Zero`); `IRR` that does not converge is #NUM!; `STDEV` of one value is #DIV/0!.

## Recalculation and iteration

Measured with sheets whose formulas were all marked waiting (`Order`, `Circ`), or entered by the test harness with
`FORMULA` after `CALCULATION(1,TRUE,max,change)` (`It` sheets), then saved by Excel 1.00 and read back.

* **Order.** One recalculation follows the dependencies, whatever the layout: the chain `A1 = A2+1` … `A9 = A10+1`
  with `A10` = 1, written top to bottom, comes out 10, 9, … 1 at once, as do chains across columns and a `SUM` of
  formulas. The calculate loop (`27.10`) runs a pass (`28.03`, native code) over each open document with formulas
  waiting, and repeats while a pass reports more to do. A pass checks for keystrokes and mouse clicks, so a long
  recalculation can be interrupted.
* **Circular references, iteration off.** Excel says "Can't resolve circular references" (no alert when a macro
  does it) and leaves the cells in the loop with the values they had; formulas that depend on them are not
  calculated either (`Circ`: `A1 = B1+1`, `B1 = A1+1`, `A3 = A1*10` all stay 0). A formula referring to its own
  cell is such a loop: `=SUM($A$3:$H$8)` entered in F5 stays 0, and moved there by a cut it keeps the 6 it had
  (`Array Editing` R20, P13). A formula is in a loop only when working it out reads a cell of the loop: `=IF(FALSE,A1,5)`
  in A1 is 5 (`Loop Lazy Off`).
* **An array formula in a loop** is held back element by element. With `A1 = C1+1`, 5 in A2 and `{=A1:A2+1}` in C1:C2, C1
  stays 0 and C2 is 6 (`Loop Array Partly`); the same goes for `ABS`, `LEN`, `MATCH`, `IF` and `TRANSPOSE` of an array. So an
  array may refer to its own cells: with 10 in A4, `{=A2:A4+1}` in A1:A3 is 13, 12, 11 (`Loop Shift Off`). A function
  that takes the whole array holds back every element: `{=SUM(A1:A2)+A1:A2}` stays 0 in both cells (`Loop Array Sum Off`).
* **Iteration on.** Excel first works out every formula outside a loop, once. It then lists the formulas still waiting,
  those in loops and those that depend on them, and goes through the list again and again (`27.0c`, `27.10`) until, in one
  iteration, every number changes by strictly less than the maximum change, or until it has run the maximum number of
  iterations:
  * `A1 = A1+1` gives exactly 100 with the default settings, and 5 with a maximum of 5;
  * `A1 = A1/2+1` gives 1.9990234375 (2 − 2⁻¹⁰): the 11th iteration was the first to change it by less than
    0.001;
  * with a maximum change of 0.5 it gives 1.75 after 3 iterations, because the second iteration's change of
    exactly 0.5 does not stop it; with a maximum change of 0 every iteration runs, even when nothing changes
    (`Loop Zero Change`).
* **Only a number counts as a change** (`28.05`), by its difference from the number the cell held, or from 0 when the
  cell held something else. A loop of text, logical values or errors stops after one iteration: `=A1&"x"` in A1 gives
  `0x` and `=NOT(A1)` TRUE with a maximum of 5 and 4 (`Loop Text`, `Loop Logical`, `Loop Error`). Beside a loop of numbers it
  goes on as long as they do (`Loop Text Count`).
* **Order.** Each iteration goes row by row across the sheet (`27.11`), whichever formula was entered last, each
  formula taking what the others hold by then: with `A1 = B1+1` in place and `B1 = A1+1` entered, 100 iterations give
  A1 199 and B1 200 (`Loop Entered Last`), and a formula above the loop is one iteration behind it (`Loop Rows`). An
  array formula with no element worked out yet is one step, at its first cell, every element taken from the values
  before it (`Loop Cross On`); once some elements are done the others are steps of their own (`Loop Array Two On`).
* **Afterwards** the formulas stay on the waiting list, with iteration on or off, so every later recalculation goes
  through them again: `A1 = A1+1` with a maximum of 3 is 3, and 9 after `CALCULATE.NOW()` twice, and entering a value
  in an unrelated cell adds another 3 (`Loop Calculate Now`, `Loop Changed`). `CALCULATION` recalculates the waiting
  formulas too, so turning iteration on works out a loop left from before (`Loop Off On`).
* A formula just entered starts from 0, whatever its cell held.
* Excel 1.5 gives the same results (32 of the 55 sheets were run there).
* The settings themselves belong to Excel, not to the sheet: a file's maximum iterations, maximum change and
  iteration flag take effect only when it is the first document opened (spec §6). The library takes them from the
  document it calculates.

With precision as displayed each result is rounded to its cell's format before it is compared, so `A1 = A1/3+1`
formatted `0.0` stops at 1.5 after 5 iterations (`Loop Displayed`). The library does all of this.

### Precision as displayed

With precision as displayed (`PRECISION(FALSE)`) Excel stores numbers rounded
to their cells' formats (`27.05` in 1.00). It takes the format's section for the number's sign, turns the number into at
most 14 significant digits, and rounds those half away from zero to the section's decimal places, two more for each `%`.
A number that rounds to 0 loses its sign. In a section with no places to round to (General, a scientific, date or time
format, or text) only the 14 digits are taken: 2/3 becomes 0.66666666666667. So does a section that Excel 1.5's trailing
commas scale to fewer than no decimal places, such as `#,##0,`, because Excel reads the negative count as a large one
(`Precision Grid 1.5`).

What is rounded, in worksheets and macro sheets alike:

* **Every formula's result**, when it is stored, so formulas that refer to it take the rounded number: each cell of an
  array formula by its own format, and the cells of a running macro (`Precision Arrays`, `Precision Macro`, `Precision
  Run Macro`).
* **Number constants**, for good, when PRECISION turns the setting on (`07.1d`), when a cell is given another number
  format (`07.23`), and when a number is typed (`1d.02`). A typed number is rounded to the format the cell had, before the
  one its text gives it: `$1.239` typed in a General cell stays 1.239 and shows as $1.24 (`Precision Entry`).
* **Paste Special's results**, when an operation combines two numbers (`3e.06`): 0.26 added to a 1.3 formatted `0.0` is 1.6.

Constants that are pasted, filled, or made by DATA.SERIES keep their digits, as do whole numbers stored as integers
(`Precision Paste`, `Precision Fill`, `Precision Series`). Clearing formats rounds and recalculates nothing (`Precision Clear`).

PRECISION does nothing when the setting stays the same (`Precision Twice`). Turning full precision back on recalculates
every formula, but the constants stay rounded (`Precision Full Again`). Excel 1.5 gives the same results.

### What a change recalculates

Excel 1.00 does not recalculate a document after a change, only what the change touches, and every other formula
keeps its stored result, even a wrong one. Measured with sheets built with `dumper sheet` (their formulas saved as 0,
not waiting), whose cells a macro then changed, saving after each change (`Recalculation`, the commands and inputs in
`tests/Data/recalculation.txt`):

* **Opening** recalculates every formula of a sheet saved needing recalculation (spec §6), or of any sheet while
  precision is as displayed (PY2a, opened after PY1's PRECISION(FALSE)), and otherwise only the formulas waiting to be
  recalculated (spec §12.3): `=1` saved as 0 stays 0 (`Format Commands`, `Font Monaco 9`). Excel 1.5 also
  recalculates, on opening, every formula that reads its own cell, and then what depends on those as after a change
  (`Open Recalc 1`–`4` and `WKS Mapping 02` in `tests/Samples/Excel 1.5/Open Recalc`, opened and saved, lists in
  `tests/Data/open-recalc-*.txt`; Excel 1.00 left every one of them as it was, `tests/Samples/Excel 1.00/Open Recalc`).
  A formula reads its own cell when it has ROW() or COLUMN() with no argument; an area taken as a value, an implicit
  intersection (spec §15.2), outside an array formula (`=D40:D41`, `=D40:D41*1`); or a name whose definition does,
  has a relative reference, or ends with an area and is used for a value. `ROW(D40)`, `SUM(D40:D41)`,
  `ISREF(D40:D41)`, an array formula `{=A1:A2*2}`, a name defined as an absolute cell or used in `SUM(X)`, unions and
  volatile formulas are left as they are.
* **A changed cell** (a constant or formula entered or cleared, or a formula whose recalculation it starts) that some
  formula refers to has Excel recalculate every formula that refers to a cell in its row from another column, and
  every formula in its own column that refers to the cell itself; then, in turn, those formulas' dependents the same
  way. With `B30`, `C30` and `D30` holding 1, 1 and 2 and `=B30`, `=C30`, `=D30` in B2 to B4, entering 3 in D30
  recalculates `=D30` and `=C30` but not `=B30`, which refers to its own column's B30 (T1a); entering 4 in B30 then
  recalculates `=B30` (T1b). A formula recalculated from a stale cell takes its stale value: `=C3+1` with C3's `=1`
  saved as 0 comes out 1 when D3 changes (C01).
* **A change is a change whatever the value.** Entering the value a cell already holds recalculates what refers to it
  (U3: 5 again in D20 recalculates `=D20+1`), and a formula recalculated to the result it had passes the change on:
  `=D1*0` in B2 comes out 0 again when D1 changes, and `=B2+1` in B3 is recalculated (U1).
* **A changed cell no formula refers to** recalculates nothing, not even formulas in its row: with `=D1*2` in B2 and
  `=B2+1` in B3, entering 6 in D1 recalculates both, and `=E2` in B4 (B2's row), but not `=E3` in B5, since nothing
  refers to B3 (T2a).
* **An area** refers to every cell it covers: entering 20 in D2, inside `D1:D3`, recalculates `=SUM(D1:D3)` in B5 and
  in D10, its own column, and `=G2` in B7, D2's row (AR1); so does D2 inside `C1:E3` (AT1). So does a **name**: with
  X `=$D$1`, entering 6 in D1 recalculates `=X+1` and `=G1` (N3a).
* **A name** defined, changed or deleted recalculates the formulas that use it and no others: DEFINE.NAME of X as
  `=R2C4` recalculates `=X+1` but not `=Y+1` (N1a), and DELETE.NAME of Y makes `=Y+1` #NAME? and leaves `=X+1` (N2a).
* **Volatile formulas**, those whose first token is `19 01` (INDEX, RAND, NOW, AREAS, ROWS and COLUMNS), are never
  recalculated as dependents (V02–V18). They recalculate only while on the waiting list: one Excel entered stays on
  it, saved with link `FF FF` (spec §12.3), and recalculates after every change: `=NOW()` entered in F3 has moved on
  after the next change while the input's `=NOW()` in B4 stays 0 (R10, R11).
* **INSERT and EDIT.DELETE** recalculate every formula, of whole rows or columns or of cells shifted, even when they
  move nothing a formula refers to (SI1, SD1, SJ1, SK1, SL1, SM1: row 50 inserted below every cell). **CUT and
  PASTE** recalculate what a change does, the formulas whose references they moved among them: cutting D1 to F1
  recalculates `=D1`, now `=F1`, and nothing else (SC1, SX1).
* **CALCULATE.NOW** recalculates only the formulas waiting, not stale ones (R06). **PRECISION** recalculates
  nothing when it leaves the setting as it was (PT1). Turning precision as displayed on recalculates every formula, even
  with calculation manual (PM1); turning it off does too (`Precision Full Again`), except with calculation manual, where
  `=D1` left out of date by a change stays out of date (PUa). CALCULATION, A1.R1C1, the format commands, DEFINE.NAME and SET.DATABASE
  recalculate nothing (F2a–F6b), but with precision as displayed a new number format recalculates the formulas given it
  and what depends on the cells it changes (`Precision Format`).
* **With calculation manual** a change recalculates nothing (PSa). Then CALCULATION(1), back to automatic, recalculates
  every formula, the change's dependents and the rest (`=1` saved as 0 comes out 1, PWa), as does CALCULATION(2)
  (PCa), and so does SAVE.AS before
  saving (PSa); with no change since calculation went manual, neither recalculates anything (PZa, PVa).
* **A macro sheet** is never recalculated: a command on it works out the formulas it enters and nothing else
  (`Macro Sheet Recalculation`, Go run on its own macro sheet): `=2+3` entered in A1 is 5, while `=A1*2+1` keeps 0,
  even after CALCULATE.NOW, and `=IF(A1>0,SELECT(!$B$9),0)` never runs its SELECT. A command in the formula entered
  is worked out, not run: `=FORMULA(7)` entered in A1 is FALSE, and A1 keeps it.

The runner notes what each cell held before a command first changed it and a fingerprint of each name's definition,
notes the cells FORMULA enters, and recalculates what the differences touch (`ExcelCalculator.Recalculate(changed)`).
A cell set back to what it held is no change.

## Translated releases

A translated Excel calculates as the English release it was made from; only its words differ, all of them read from
its resources (spec §7, §11, §15; `ExcelLanguage`). The French 1.01 (`French Entry`, `French Formats`, `Calc Random
1.01 S7`), on an English System:

* **Entry.** FORMULA and typed text read its function names in any case (`=somme(1,2)` is `=SOMME(1,2)`), `VRAI`
  and `FAUX`, its errors (`#VALEUR!`, `#NOM?`, `#NOMBRE!`, `#NUL!`) and `L` for row in R1C1 (`=L1C1+1`,
  `=L[-1]C+1`). An English function name or `TRUE` is a name, #NOM? until defined; `R1C1` is a name too. An English
  error (`#VALUE!`), a comma between array columns (`{1,2;3,4}`) or a semicolon between arguments (`SOMME(1;2)`) is
  refused, and FORMULA leaves the cell empty. The argument separator is the System's, so a comma.
* **Text.** A logical value becomes `VRAI` or `FAUX` (`="a"&VRAI` is `aVRAI`), and text reads as logical only in its
  own words (`AND("TRUE")` is #VALUE!). GET.FORMULA, Save As Text and Copy write values and formulas in French.
  `DOLLAR` takes the French built-in format 6, `-100.00 $`.
* **Names.** A new sheet's built-in names are French, a sheet NEW makes or Open imports among them, and SET.DATABASE, SET.CRITERIA, SET.PRINT.AREA and
  SET.PRINT.TITLES define them, and the database and print commands read them. Like the English names, they start
  with no definition, so `=Base_de_données` on a new sheet is #NOM?.

## The System's settings

From Excel 1.01 Excel copies the Mac's international settings (the System's `INTL` 0 and 1; `ExcelInternational`) when
it starts (`04.0e` in 1.01, `02.11` in 1.03, `02.0d` in 1.04, `01.0c` in 1.5) and reads and writes text with them;
Excel 1.00 reads none of them. Only text changes: the tokens and values are the same on every System. Two experiments on
Systems patched to French settings show it: `Intl Probe` in the French 1.01 (a decimal comma, a point between
thousands, `;` between list items, `F` before an amount, dates d.m.y), and `Intl Probe 2` in 1.01, 1.03, 1.04 and 1.5 (a
space between thousands, ` F` after an amount with a minus sign before a negative one, dates d/m/y, `.` between hours
and minutes, French month and day names).

* **Formulas.** Arguments, the operands of a union and TABLE's text are separated by the System's list separator, but
  where the System's country keeps the comma: the United States from 1.01, Japan and French Canada from 1.03, Britain
  and Australia from 1.04 (spec §15.4). Numbers are written and read with the System's decimal point: on a French
  System `=SOMME(1;2)` and `=1,5+1` are formulas, `=SOMME(1,2)` is SOMME of 1.2, and `=1.5+1` is refused. Array
  constants keep the language's punctuation, so the French 1.01's `{1,5.2;3.4}` is one row of 1.5 and 2 over one of
  3.4.
* **Typed entry.** A number takes the System's decimal point and thousands separator where the American ones would be,
  and they become text: on a System with a point between thousands `1.5` is 15, `5.6.84` 5684 and `1,234.5` text. Excel
  1.5's rule that a thousands separator needs three digits after it holds for the System's (`1 23` is text there, 123
  in 1.01). The System's currency symbol stands where `$` would, before the number if the System puts it first and
  after it otherwise (`F5`, `5 F`, `(5 F)`; `$5` is text), and gives the built-in currency format. A date's three
  numbers come in the System's order (`5/6/84` is 5 June under d/m/y, and `6/13/84` text; the orders that put the year
  between the others make no date), and from 1.03 two numbers in it too: under d/m/y a day and a month when the second
  is a month, otherwise a month and a year; under y/m/d a month and a day when the first is a month, otherwise a year
  and a month. The format stays m/d/yy in 1.03 (`5/13` is May 1913, shown `5/1/13`) and is d-mmm or mmm-yy from 1.04.
  Dates take the System's date separator as well as `/` and `-`, and from 1.5 times take its time separator as well as
  `:`. The month names are the System's (`5 juin 84` and `juin 84` are dates, `5 June 84` text), and so are the words
  for morning and evening (besides `AM` and `PM`), the separators and order of its long date, and the words it puts
  after times, which are passed over.
* **Number formats.** Format text is read and written in the System's characters. The format characters (spec §7)
  have their decimal point, thousands separator, time separator and date separator replaced by the System's, and a
  character is what its first place among them says: on a System with a decimal comma and a point between thousands
  `#.##0,00` is the format other Systems write `#,##0.00`, and `0.00` puts a point between thousands. The System's
  currency symbol is read as the currency token, and `$` on another System is a literal. Shown, a format gives the
  System's decimal point, thousands separator and currency symbol (the built-in currency formats too: `F5` for 5 in
  format 5), and its month and day names, the first three letters for `mmm` and `ddd` (`jui` for both juin and
  juillet). A decimal point in a date's format shows as itself: `d.m.yy` on an American System.
* **Text.** Wherever a number becomes text in General it has the System's decimal point: joins, TEXT, FIXED and DOLLAR
  (whose formats are built in the System's characters, `1.234,5`, `1.234,50 F`), GET.FORMULA, Save As Text, Copy and
  chart labels. Save As Text quotes a field holding a quote or the list separator, so a comma goes unquoted on a System
  whose list separator is `;`. From 1.03 GET.FORMULA and the formula view give a number in a date or time format as
  m/d/yyyy and h:mm:ss AM/PM whatever the System's order (`6/5/1984` for 5 June; `Intl Probe 2` in 1.03 and 1.04).
* **SYLK** is written and read in American settings whatever the System, but the currency formats imports build follow
  it (docs/Import.md).
* **Documents** carry the System's country, the high byte of the version word of its `INTL` 0 (spec §5): 0 in the
  United States, 1 in France. The library gives a new document its language's country (`ExcelDocument.CreateWorksheet`).

The System's metric setting changes only the units of Page Setup's dialog, which the library does not draw.

## Open questions

None. Otherwise what `ExcelCalculator` does not work out as Excel does (`tests/Data/calc-differences.txt`) is Excel's own
bugs, which read memory or an earlier formula's leftovers (Excel bugs), and formulas Excel saved without working them
out.
