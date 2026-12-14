# Formula conformance: pilot results

Spec 59, Task 0. 25 functions, 549 cases, recorded from Excel 16.0.20430 on 2026-11-03 and compared with
XLibur on the same day. How the corpus works and how to refresh it is in
`tools/excel-conformance/README.md`.

## Result

XLibur disagrees with Excel on 20 of 549 cases (3.6%). 16 of the 25 functions have at least one
disagreement. The 20 fall into 11 distinct causes. The sample is weighted toward edge cases on purpose
(coercion, errors, boundaries, wrong argument counts), so this overstates the rate for ordinary use.

The first run found 24 disagreements in 13 causes. The three `MOD` cases (`MOD(1E15,7)`, `MOD(1E20,7)`,
`MOD(3,1E-20)`) were fixed on `main` by #889 while this work was in review, and the runner reported their
known-difference rows as stale. That is the mechanism working as designed.

A fourth case, `COUNTIF(1,1)`, stopped counting when the comparison rules changed: Excel refuses that formula
at entry, and a refused formula now matches XLibur returning any error. A workbook Excel wrote cannot contain
such a formula, so an error value is the same outcome.

The spec's gate sets two outcomes: under about 2%, stop at Task 3 scope; far higher, prioritise Task 4. This
result is between them. It is high enough that the unit tests were agreeing with the code and not with
Excel in several places, and each cause below was invisible to the existing suite. It is not so high that
the cost of the full corpus is in doubt, since it runs 565 tests in about 1.6 seconds.

## Results table

| Function | Family | Cases run | Disagreements |
|---|---|---|---|
| SUM | math | 20 | 2 |
| PRODUCT | math | 17 | 1 |
| ROUND | math | 20 | 1 |
| MOD | math | 20 | 0 |
| INT | math | 20 | 0 |
| POWER | math | 20 | 1 |
| ABS | math | 20 | 0 |
| AVERAGE | statistical | 20 | 1 |
| COUNTIF | statistical | 23 | 0 |
| MEDIAN | statistical | 20 | 1 |
| LEFT | text | 20 | 1 |
| MID | text | 20 | 1 |
| LEN | text | 20 | 4 |
| FIND | text | 23 | 0 |
| SUBSTITUTE | text | 20 | 0 |
| VALUE | text | 28 | 1 |
| TRIM | text | 20 | 1 |
| IF | logical | 23 | 0 |
| AND | logical | 20 | 1 |
| IFERROR | logical | 20 | 1 |
| ISNUMBER | information | 20 | 1 |
| N | information | 20 | 0 |
| VLOOKUP | lookup | 28 | 1 |
| MATCH | lookup | 29 | 0 |
| DATE | date | 38 | 1 |
| **Total** | | **549** | **20** |

Recorded answer types: 271 number, 126 error, 86 text, 33 bool, 33 rejected (Excel refused the formula).

## Disagreements by cause

Ranked by number of cases. Every case is a row in `known-diffs.tsv` with its reason.

| Cause | Cases | Examples |
|---|---|---|
| Double overflow: Excel returns `#NUM!`, XLibur throws `ArgumentException` or passes infinity through | 5 | `SUM(9E307,9E307)`, `PRODUCT(1E200,1E200)`, `IFERROR(9E307*10,"x")`, `ISNUMBER(9E307*10)` |
| Number to text: Excel uses 15 significant digits in plain decimal form | 5 | `LEN(1/3)` is 17 in Excel and 18 in XLibur; `LEN(1E-5)` is 7 and 5; `TRIM(0.1+0.2)` is `0.3` and `0.30000000000000004` |
| Surrogate pair counted as one character by Excel | 2 | `LEN("😀")` is 1 and 2; `MID("😀ab",2,1)` is `a` and half an emoji. XLibur's `LEFT` and `FIND` already agree with Excel |
| `ROUND(1.005,2)` | 1 | 1.01 in Excel, 1 in XLibur |
| `SUM(0.1,0.2)-0.3` | 1 | exactly 0 in Excel, 5.55E-17 in XLibur |
| `MEDIAN(9E307,9E307)` | 1 | 9E307 in Excel, `ArgumentException` in XLibur |
| `POWER(-8,1/3)` | 1 | -1.9999999999999998 in Excel, `#NUM!` in XLibur |
| `VALUE("5-")` | 1 | `#VALUE!` in Excel, -5 in XLibur |
| `AND("")` | 1 | `#VALUE!` in Excel, TRUE in XLibur |
| `DATE(1900,0,31)` | 1 | `#NUM!` in Excel, 0 in XLibur |
| `VLOOKUP` approximate on unsorted data | 1 | `c` in Excel, `#N/A` in XLibur |

By family: math 8 of 137 cases, text 8 of 151, statistical 3 of 63, logical 2 of 63, information 1 of 40,
lookup 1 of 57, date 1 of 38.

## Task 3: generated cases for math, text, logical and information

`tools/excel-conformance/New-CaseFile.ps1` expanded 56 more functions into 1,517 cases, recorded from the
same Excel build. XLibur disagrees on 46 (3.0%), recorded in `known-diffs.tsv`. The whole conformance class
(2,082 tests including the pilot) runs in about 2.5 s. The expansion is mechanical, so most cases are
cheap and most agree. The disagreements come mostly from the argument variants.

The first run found 52. Two `MROUND` cases (`MROUND(0,3)` and `MROUND` of an empty cell) were fixed on `main`
by #885 while this was in review, and the runner reported their rows as stale.

Four `SIN`/`COS` cases failed CI on Linux: XLibur's answer for `COS(1E15)` is a number that differs between
Windows and Linux, so a known-difference row pinning it could not be stable. Excel returns `#NUM!` for an
angle of 2^27 (134,217,728) or more and a value just below it, for `SIN`, `COS` and `TAN` alike (measured
over COM). `TAN` already had that cutoff; `SIN` and `COS` now do too, and the four rows are gone.

| Cause | Cases | Examples |
|---|---|---|
| Array constant as an argument: XLibur throws `UnsupportedFeatureException`, Excel uses the first element | 15 | `LOWER({1,2,3})`, `CONCATENATE("a",{1,2,3})`, `REPT({1,2,3},3)` |
| `FACTDOUBLE`, `MROUND`, `QUOTIENT` take a boolean or multi-cell range: Excel `#VALUE!`, XLibur coerces | 10 | `QUOTIENT(7,TRUE)`, `MROUND(A1:A3,3)` |
| Huge value or digits count: XLibur throws `ArgumentException` | 7 | `ROUNDUP(9E307,2)`, `ROUNDDOWN(2.345,1000000)`, `DEGREES(9E307)` |
| `OR` with a direct text argument: Excel `#VALUE!`, XLibur FALSE | 4 | `OR("x")`, `OR("")` |
| `GCD`/`LCM` with an empty cell reference | 3 | `GCD(A1)` is `#VALUE!` in Excel and 0 in XLibur |
| Text or fractional digits argument: XLibur returns float noise | 3 | `ROUNDUP(2.345,"5")` is 2.34501, `TRUNC(8.9,2.5)` is 8.898649335713818 |
| `ROMAN(1999,TRUE)`, `REPLACE` with an emoji, `SUMPRODUCT` with an error, `TYPE` of a range | 1 each | |

By family: math 25 of 890, text 16 of 383, logical 4 of 50, information 1 of 194. The information functions
agree almost everywhere. The text functions fail on arrays. Several causes share the pilot's themes
(overflow, surrogate pairs, text direct arguments) and could join #894.

## Task 5: date, lookup, statistical, financial and engineering

74 more functions, 2,744 cases, same Excel build. XLibur disagrees on 306 (11.2%), in 48 of the 74 functions.
This is more than three times the rate of the first four families. The whole conformance class (about 4,830
tests) runs in about 4.8 s.

The first run found 359. Fifty-three were formulas Excel refuses at entry where XLibur returned an error value.
Once a refused formula matched any error, those stopped counting.

| Family | Cases | Disagreements |
|---|---|---|
| engineering | 463 | 109 |
| financial | 923 | 95 |
| statistical | 617 | 52 |
| lookup | 149 | 19 |
| date | 592 | 31 |

**Three functions are not implemented.** `ADDRESS`, `CHOOSE` and `LOOKUP` return `#NAME?` for every call
(their registrations in `Lookup.cs` are commented out). 134 generated cases measured only that, so they were
removed from the corpus and the signature table, and are listed here instead. They belong to spec 07's
coverage count and need no known-difference rows.

How the 306 split, by the rule that classified them:

| Mechanism | Cases | Examples |
|---|---|---|
| Boolean or multi-cell range where a number is expected: Excel `#VALUE!`, XLibur coerces | 61 | `WEEKNUM(TRUE)`, `EDATE(43831,TRUE)`, `DELTA(5,TRUE)`, `ERF(1,A1:A3)` |
| Excel refuses the formula at entry, XLibur evaluates it to a value | 1 | `RANK(3,{1,2,3})` is 1 in XLibur |
| Two error arguments: a different argument's error wins | 28 | `GESTEP(#N/A,#DIV/0!)`, `SMALL(#N/A,#DIV/0!)` |
| Huge magnitude or count: XLibur throws `ArgumentException` | 27 | `PMT(0.05,1000000,1000)`, `ERF(9E307)`, `PV(-1,10,-100)` |
| Last digits differ: RATE and IRR converge differently | 22 | `RATE(10,-100,800)` is 0.042774978035587 in Excel and 0.0427749780351 in XLibur |
| Array constant as an argument: `UnsupportedFeatureException` | 9 | `HEX2BIN({1,2,3})`, `CONVERT(1,{1,2,3},"ft")` |
| Other, each recorded as the pair of answers | 158 | below |

Largest groups inside "other":

- **Engineering base conversion.** `BIN2DEC`, `HEX2DEC`, `OCT2DEC` return 0 for an empty cell or empty string in
  Excel and `#NUM!` in XLibur. `DEC2HEX(255,A1)` with an empty cell for the digits argument is `#NUM!` in Excel
  and `FF` in XLibur. `BIN2DEC("-1.5")` and similar throw `ArgumentException`.
- **Statistical text coercion.** `RANK` with a cell holding numeric text is `#VALUE!` in XLibur and a rank in
  Excel. `SMALL(A1:A5,2.5)` is 1 in Excel and 3 in XLibur. `CORREL` and `SLOPE` swap `#N/A` and `#VALUE!` for
  an empty cell, a text argument or an empty string. `MODE` differs in how it treats a text direct argument.
- **Financial edge cases.** `PMT(1E-10,10,1000)` is -100.000000055 in Excel and -99.9999918 in XLibur, which
  looks like cancellation in the closed form for a tiny rate. `NPER` and `PV` differ on a negative or huge rate.
- **Lookup.** `INDEX(A1:B3,2)` is `#REF!` in Excel and `#VALUE!` in XLibur. `HLOOKUP` with a text or empty
  table is `#VALUE!` in Excel and `#N/A` in XLibur.
- **Others.** `YEARFRAC` basis 0 differs near the 1900 leap-day boundary. `TIME(12,-1,0)` is 0.4993 in Excel and
  `#NUM!` in XLibur. `WEEKDAY(43831,A1)` with an empty return type is `#NUM!` in Excel and 4 in XLibur.

These rows are observations, not diagnoses. The reasons in `known-diffs.tsv` for the 158 name the two answers
and nothing more. Task 4 is the step that turns them into causes and fixes.

## Task 4: triage and first fixes

Across the three recordings the corpus has 4,810 cases for 164 functions. Before the fixes below, XLibur
disagreed on 372. After them it disagrees on 329 (6.8%), in 78 of the 164 functions. A second round (logical arguments, below)
brought it to 290 (6.0%), array constants as text arguments to 266 (5.5%), and a multi-cell range argument to 224 (4.7%).

Ranked by family, after the fixes:

| Family | Disagreements | Rate |
|---|---|---|
| engineering | 93 of 463 | 20.1% |
| lookup | 20 of 206 | 9.7% |
| financial | 84 of 923 | 9.1% |
| statistical | 52 of 680 | 7.6% |
| date | 32 of 630 | 5.1% |
| text | 24 of 534 | 4.5% |
| logical | 5 of 113 | 4.4% |
| math | 18 of 1,027 | 1.8% |
| information | 1 of 234 | 0.4% |

The functions with most disagreements: `RATE` 28, `INDEX` 15, `SLOPE` 14, `CORREL` 14, `YEARFRAC` 10,
`HEX2BIN` 9, `BIN2HEX` 9, `RANK` 9.

**Fixed here (43 cases removed, with regression tests in `ExcelConformanceFixesTests`).**

- A non-finite number is `#NUM!`. `ScalarValue.From(double)` now turns NaN and infinity into `#NUM!`, which is
  what Excel has (it holds no infinity). Before, `SUM(9E307,9E307)` and every other overflow threw
  `ArgumentException` from `XLCellValue`, and `ISNUMBER(9E307*10)` was TRUE. One change at the single factory
  cleared overflows in `SUM`, `PRODUCT`, `AVERAGE`, `PMT`, `FV`, `ERF` and others.
- `ROUNDUP`, `ROUNDDOWN` and `TRUNC` work on the 15-significant-digit decimal form, like Excel. They
  returned `2.34501` for `ROUNDUP(2.345,"5")` and `8.898649335713818` for `TRUNC(8.9,2.5)`, and they threw for
  a huge value or a digits count of 1000000, where Excel returns the value unchanged.
- `BIN2DEC`, `HEX2DEC`, `OCT2DEC`, `BIN2HEX`, `HEX2BIN` and the other base conversions: an empty string reads
  as 0, a string of only spaces is `#NUM!`, and a minus sign is `#NUM!` and no longer throws.
- `RADIANS` and `MEDIAN` no longer overflow in an intermediate step when the result fits.

Ten rows stayed as differences with a new XLibur answer: they returned a crash before and `#NUM!` now,
where Excel returns a number (for example `PMT(0.05,1000000,1000)` is -50 in Excel).

**Remaining, in the order I would take them.**

1. Done: a logical or multi-cell range argument where Excel returns `#VALUE!` (71 cases, the Analysis ToolPak
   functions). `FunctionRegistry.RegisterStrictNumeric` registers 23 functions with the numeric parameters
   that reject a logical value (checked per element) and a multi-cell reference (checked in
   `FunctionDefinition` before intersection or lifting). Measured over COM: these functions give `#VALUE!`
   for `A1:A3` under `Formula`, `Formula2` and `FormulaArray`, from any row, where `SIN(A1:A3)`
   intersects or lifts, so the rule needs no array-formula special case. An array constant is not
   rejected: Excel uses its first element, and lifts over it in an array formula (`DEC2BIN({1,2,3})` gives
   1, 10, 11). A single-cell range is not rejected. Not measured: a range in a text parameter such as the
   unit of `CONVERT`, which stays as it was.
2. Done: `ToText` used to throw `UnsupportedFeatureException` for an array constant, where `ToNumber` took its first element. It now takes the first element too, which cleared all 24 rows (`UPPER({1,2,3})`, `SEARCH`, `BIN2DEC` and others).
3. Which of two error arguments wins (28).
4. `RATE` and `IRR` (35 rows in `known-diffs.tsv`, tracked in #915). These are not one problem, and XLibur is
   the more accurate of the two where the digits differ. For `RATE(10,-100,800)` the root, solved to 60
   digits, is 0.0427749780351114616. XLibur returns 0.042774978035113674 (error about 2e-15) and Excel
   0.042774978035587 (about 5e-13). Excel documents a 1e-7 stop, and its own `IRR` answers differ in the
   13th digit depending on the guess. Decision: **do not copy Excel's iteration count or stopping rule**.
   Loosen the comparison and fix the real defects.

   | Rows | Pattern | Action |
   |---|---|---|
   | 17 | Last digits differ, at most 1.4e-10 relative | Per-function relative tolerance of 1e-9 for `RATE`, `IRR` and similar, an explicit list with its reason (default stays 1e-12) |
   | 11 `RATE` | XLibur returns a rate below -1, Excel `#NUM!` | Library fix: a rate at or below -1 is `#NUM!` |
   | 1 `RATE` | XLibur finds -0.921, Excel `#NUM!` (its iteration cap) | Permanent known difference, "Excel gives up" |
   | 2 `RATE` | Different root: -0.9210 against -0.99999874 | Diagnose; likely several roots |
   | 2 `IRR` | Excel finds a root, XLibur `#NUM!` | Library fix: bracketing fallback when Newton fails |
   | 2 `IRR` | `#VALUE!` against `#NUM!` | Library fix: error code |

   1e-9 covers the largest observed gap with a margin of about 7, is far tighter than Excel's 1e-7, and
   still fails on a wrong root. Separately, `SolveIrr` stops on an absolute `|npv| < 1e-7`, which is scale
   dependent (cash flows near 1e6 stop too early, near 1e-3 stop at once), so it should use a relative
   step. The tolerance rule and the below -1 fix clear 28 of the 35 rows.

   Done: 33 of the 35 rows cleared, 2 kept. The runner compares `RATE`, `IRR` and `XIRR` within relative 1e-9
   (`FormulaConformance.ToleranceFor`). `RATE` and `IRR` share one Newton loop that stops on a step below
   1e-12 times the larger of 1 and the rate, so the answer no longer depends on the scale of the values: `IRR`
   at 1e-3 scale was off by 5e-7 and now matches the exact root, as Excel does. That stop needs a residual free
   of rounding noise, so `RATE` computes `((1+rate)^nper-1)/rate` from `expm1(nper*log1p(rate))` near 0 and
   from its binomial series closest to 0, with an analytic derivative; `(1+rate)^nper-1` cancelled to noise
   of about 1e-5 there, and `RATE(12,-100,1200)` never converged. `RATE` at or below -1 is `#NUM!`. When Newton
   fails, `IRR` bisects a sign change found on a doubling grid of `1+rate`. Measured in Excel 16.0 over COM:
   `IRR` is `#VALUE!` for a guess at or below -1 or above about 2^53 (9E15 is solved, 9.0072E15 is not), and
   that is now XLibur's rule too.

   The diagnosis changed two rows from the table above. `RATE(10,1E-10,800)` ("Excel gives up") has no root
   above -1, because every term of its equation is positive there; XLibur's -0.921 was a false stop on an
   absolute residual below 1e-8, and it now gives `#NUM!` like Excel. The two "different root" rows are
   `RATE(10,0,800)`, which is 800(1+r)^10 = 0: one ten-fold root at -1, not several roots. XLibur gives
   `#NUM!`, and Excel stops short of -1 at an answer that moves with the guess (-0.99999874 by default,
   -0.99999872 from 0.5). They stay in `known-diffs.tsv` with that reason.
5. The 150 rows that only state the two answers. The biggest are `INDEX` (15), `SLOPE` and `CORREL` (26),
   `YEARFRAC` (10) and the engineering conversions.
6. Singletons: surrogate pairs (3), number to text (5), `OR` with a text argument (4), `GCD`/`LCM` with an empty cell (3), `ROUND(1.005,2)`, `VALUE("5-")`, `AND("")`,
   `DATE(1900,0,31)`, `ROMAN` with a boolean form, `SUMPRODUCT` with an error, `TYPE` of a range, the
   unsorted approximate `VLOOKUP`.

## Excel's `ODDFYIELD` iteration (#1213)

`ODDFYIELD` differs from Excel when the first period is long, the first coupon is on the last day of a
month and maturity is one coupon period after it. Excel's answer there is not a yield: its own `ODDFPRICE`
at that yield does not return the price. `known-diffs.tsv` pins 15 such rows. The decision for `RATE` and
`IRR` above applies here too: **XLibur does not copy the iteration**.

What Excel does, measured over COM on build 16.0.20527 for the bond
`ODDFYIELD(s,DATE(2013,5,31),DATE(2011,1,10),DATE(2012,11,30),rate,pr,100,2,2)`:

- **The step.** `y - (ODDFPRICE(y) - pr) / slope(y)`, where the slope is the analytic slope of a regular
  bond's price: `n` coupons at `k + DSC/E` periods, `k` from 0, and the redemption with the last. `n` is
  the count of regular coupon dates from settlement to maturity. It is not the slope of `ODDFPRICE`. With
  no coupon, at a price of 130, 100 such steps give Excel's answer to 1.5e-13.
- **The stop.** Excel stops when a step is smaller than 1e-10 and answers the yield before that step. So
  an answer can be about 1e-10 from the root. The gaps of up to 1.6e-10 in the #1188 rows fit that; the
  rows themselves were not traced.
- **The cap.** Excel takes at most 100 steps and then answers the last yield, converged or not. If the step
  first becomes smaller than 1e-10 on the 100th step, it answers `#NUM!`. For a rate of 0.02 and
  settlement on 1 November 2012, it answers a yield at a price of 90.46, `#NUM!` from 90.48 to 90.68, and
  a yield again from 90.70.
- **The guess.** `f * (c + (R - pr) / T) / (R + (pr - R) * (T + 1) / (2T))`, with `c` the coupon for one
  period, `R` the redemption, `f` the frequency and `T` the periods from settlement to maturity (211 days
  over 180 for this bond).

Why the region fails: `ODDFPRICE` counts one more quasi-coupon period to the first coupon when the first
coupon is at a month end and settlement is not (see `WholeQuasiCoupons`). The regular slope does not. With
one coupon after the first, the true slope is then 1.8 to 1.95 times the slope Excel divides by (measured
from the size of successive errors). Each step overshoots the root by almost its own distance, the error
shrinks by 5% to 20% a step or grows, and 100 steps are not enough. With two or three coupons after the
first the ratio is 3/2 or 4/3 and the iteration converges, which is why only this region differs.

How far the model fits. It reproduces all 911 probes of the bond above to a relative 1e-9, including the
`#NUM!` band and answers such as 0.4332 where the yield is 0.0237. It also gives `#NUM!` for the 11
`#1188` rows where Excel does. On 1,800 probes with other frequencies and bases, it agrees with Excel on
1,718 at 1e-8, where XLibur agrees on 1,686: it reproduces 46 of the 114 differences and loses 14 rows
that agree today. Those 14 are yields below 0.015 in magnitude, where both the model and XLibur are within
about 1.2e-10 of Excel, so they are lost only because the corpus tolerance is relative with no absolute
floor. The cost that remains is in the rest of the differences. The day counts of `DSC/E` and `T` for the other bases are not worked out. Where the
error grows at each step, a change in the last digit of one step changes the answer, so a full match would
need Excel's arithmetic digit for digit.

## What the pilot does not cover

- Array and spilling results. The recorder enters formulas with `Range.Formula`, which does not spill, and
  XLibur's public `Evaluate` returns one value. Arrays need the hash form the spec describes.
- Only one Excel build, and one machine locale (en-AU, with `.` and `,` separators).
- Fixing any of the 24. Each is its own change; none was attempted here and no issues are filed yet.

## Findings about the method

- The recorder is deterministic: re-running it against the same Excel reproduced the committed file byte
  for byte.
- Excel refuses a formula holding a literal above about 9.99E307. The first recording measured that limit
  and not the function, so the 13 occurrences of `1E308` were changed to `9E307` and re-recorded.
- XLibur's parser refuses a formula when the value is read, not when the formula is set, so the runner maps
  `ExpressionParseException` from either step to `rejected`.
