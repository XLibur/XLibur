# Excel formula conformance corpus

Spec 59. The corpus holds formulas and the value Excel computed for each. `FormulaConformanceTests`
checks that XLibur agrees. CI never needs Excel, because Excel's answers are stored in the files.

```
src/XLibur.Tests/Resource/Other/FormulaConformance/
    pilot.tsv         cases and Excel's recorded answers
    known-diffs.tsv   cases XLibur is known to answer differently, each with a reason
tools/excel-conformance/Record-Corpus.ps1   the recorder (Windows, desktop Excel, PowerShell 7)
```

## Case file format

One TSV row per case, seven columns:

| column | meaning |
|---|---|
| function | function under test; the case id is `function#n`, n counting rows of that function in file order |
| family | math, text, logical, information, lookup, statistical, date |
| setup | cells to fill, `A1=5;A2="x";A3=#N/A;A4=TRUE;A5==SUM(1,2)`. Nothing after `=` is an empty cell. Use cells A to J |
| formula | entered in `K1`. Written `{=...}`, it is entered as an array formula over `K1` alone, so the case records its top-left value. Written `K1:L3{=...}`, it is entered as one array formula over that range, and the case records every cell |
| excel_value | recorded. Numbers as a round-trip string, text with `\\ \t \n \r` escaped (a lone surrogate as `\uXXXX`), `TRUE`/`FALSE`, or an error code. For a `grid`, each cell as `type:value`, the cells of a row joined with `\|`, the rows with `\|\|` |
| excel_type | recorded: `number`, `text`, `bool`, `error`, `empty`, `rejected` (Excel refused the formula at entry), `grid` (the cells of an array formula over a range) |
| note | free text |

The first lines are `# excel_build:` and `# recorded:`, written by the recorder. The runner rejects a file
without the build stamp and a row without a recorded type.

A file with the line `# date1904: true` holds cases for a workbook in the 1904 date system. The recorder sets
`Workbook.Date1904` for that file, and the runner sets `Use1904DateSystem`. The ids of its cases are counted
apart, as `YEAR@1904#1`, so rows appended to another file do not renumber them.

A file with the line `# multithreaded-calculation: false` is recorded with multithreaded calculation off. Every
other file is recorded with it on, as Excel has it by default. See [Multithreaded calculation](#multithreaded-calculation).

Ids are positional. Append new cases at the end of a function's rows and never reorder or delete, or the
ids in `known-diffs.tsv` stop matching.

## Add or refresh cases

1. Add rows with empty `excel_value` and `excel_type` (leave the tabs in place), or edit nothing to refresh.
2. Close nothing of yours. The recorder starts its own Excel instance and closes only its own workbook.
3. Run `pwsh tools/excel-conformance/Record-Corpus.ps1`. It fills every row from Excel and re-stamps the file.
4. Run `dotnet test src/XLibur.Tests/XLibur.Tests.csproj -f net10.0 --treenode-filter "/*/*/FormulaConformanceTests/*"`.
5. For each failure, fix XLibur, or add a row to `known-diffs.tsv` with a reason that states what was observed.

The recorder enters formulas with `Range.Formula` (legacy semantics, no spilling), so a spilled array result is
not covered. A `{=...}` formula is entered with `Range.FormulaArray` over `K1` alone, so only its top-left value
is recorded; wrap it in `INDEX(...,n)` to record another element. A `K1:L3{=...}` formula is entered with
`Range.FormulaArray` over that range, and every cell is recorded. The text of a cell must not contain `|`. It refuses to run if Excel's decimal and thousands separators are not `.` and `,`.

## Generate cases for a function family

`signatures.psd1` lists each function with its argument kinds, typical values and minimum argument count.
`New-CaseFile.ps1` expands it into `<family>.tsv` with empty answers. No Excel is needed for this step.

Per function it writes the typical call, then each argument replaced by an empty cell, numeric text,
non-numeric text, the empty string, a boolean, an error, a range, an array constant and a cell holding
numeric text. It adds the kind's boundary values, which error wins when two arguments are errors, and calls
with too few or too many arguments. Functions already in an existing file are skipped.

Optional table `S` gives a function the cells every case starts from (lookup and statistical functions); a
case's own setup is written after it. With `S`, the empty-cell variant uses `J10` instead of `A1`. Kind `date`
adds serial-date boundaries: 0, 1, 60, 61, 2958465, 2958466. A function XLibur has not implemented yet (it
returns `#NAME?`) is left out of the table, because its cases would measure only that.

Case ids are positional, so the script refuses to overwrite an existing file. `-Force` discards the recorded
answers. To add a function, add it to the signature table, move the existing family file aside, and put the
new cases in a new file. Then run the recorder on that file.

## Implicit intersection

`Record-ImplicitIntersection.ps1` records where Excel 16 implicitly intersects a range inside a normal
formula (#1232). A formula entered with `Range.Formula` has the semantics of Excel 2016, and
`Range.Formula2` then shows an `@` at each place Excel intersects. The script records two files in
`src/XLibur.Tests/Resource/Other/ImplicitIntersection/`, in place:

- `grid.tsv` holds formulas, each with the cell it is in, because the result depends on the cell. The
  recorded columns are the formula with the `@` Excel added, its value and its type. To add a case, add a
  row with the cell and the formula.
- `argument-contexts.tsv` holds a row for each function, with its minimum and maximum argument counts. To
  add a function, add a row with its name and argument counts. Each recorded column but the last has one
  character for each argument: `@` where Excel writes an `@` before the argument, `-` where it keeps the
  array, `R` where it refuses the argument. The columns are, in order:

  | Argument | Written as | The function is called |
  | --- | --- | --- |
  | A range under an operator | `A1:A3+1` | at the top of a formula, inside `SUMPRODUCT` |
  | An array constant | `{1,91}` | at the top, inside `SUM`, inside `SUMPRODUCT` |
  | A call that returns an array | `ROW(A1:A91)` | at the top, inside `SUMPRODUCT` |
  | A range | `A1:A91` | at the top, inside `SUMPRODUCT` |

  The column `as_argument` has three characters for a call of the function itself, its arguments
  ranges: whether Excel writes an `@` before it as an argument of `SUM`, as the index of `CHOOSE` inside
  `SUMPRODUCT`, and as the row of `INDEX` inside `SUMPRODUCT`.

  The last three columns have a character for each argument written `INDIRECT({"A1";"B1"})`, a call
  that returns an array of references: whether Excel writes an `@` before its array constant, at the
  top, inside `SUM` and inside `SUMPRODUCT`. Where Excel writes the `@` before the call instead, the
  character is `C`.

`ArgumentContextTests` checks XLibur against both files. The tables in `ArgumentContexts`
(`src/XLibur/Excel/CalcEngine/ArgumentContext.cs`) must agree with `argument-contexts.tsv`:

- A parameter needs an entry when its operator columns are not `@-`, or its constant columns are not `@--`.
- A function needs a call result when `as_argument` is `@@@` (`Operand`), `-@@` (`Reference`) or
  `--@` (`Constant`). `---` is `Value`, the default.
- A parameter needs a context for references when the `indirect` columns are not what its context of
  ranges gives.

XLibur does not use the columns for a range yet (#1301).

An array formula in one cell follows the same tables (#1222). Excel shows no `@` in an array formula, so
the `{=...}` rows of the conformance corpus record what it does:

- Where the normal formula writes an `@` before an array constant, the array formula reduces each array to
  its top-left element: a constant, a range, and the array a call returns.
- Where the normal formula keeps a constant, the array formula reduces nothing. It lifts the function over
  a range that the normal formula intersects.
- In the `indirect` columns, `@` is where the array formula reduces the constant of the call too. `C` is
  where it lifts the function over the array of references, because it has no `@` before a call.

An array formula over several cells is evaluated in one of two ways (#1222). The `K1:L3{=...}` rows of
`formula-array.tsv` record what Excel does:

- Whole, when it has no call that keeps a reference for each cell. It reduces nothing, lifts each function,
  and each cell shows the element at its position in the result. A cell outside the result shows `#N/A`.
- Once for each cell, when it has such a call. Each evaluation follows the rules of an array formula in one
  cell, with one change: where those rules take the top-left element, it takes the element at the position
  of the cell in the range of the formula. An array of one row or one column gives the same element to
  every column or row. A cell outside the array gets `#N/A`. The cell then shows the element at its position
  in what its evaluation gives.

A call keeps a reference for each cell when all of these are true:

- The function can return a reference and reduces a constant in one of its parameters: `INDEX`, `INDIRECT`,
  `OFFSET`, `TAKE`, `DROP`, `XLOOKUP`. `IF` and `CHOOSE` do not.
- The rules for one cell reduce an array in its arguments, and the call is lifted over that array.
- The call is in a place that takes a reference: an operand of `:`, a union or an intersection, the value
  of a `LET` name, or an argument for a parameter that takes a range. A parameter that takes a range is one
  whose range the normal formula does not intersect, or whose constant it reads as a range, and whose
  array of references it does not keep. The argument of the nine IS functions (`ISBLANK`, `ISERR`,
  `ISERROR`, `ISLOGICAL`, `ISNA`, `ISNONTEXT`, `ISNUMBER`, `ISREF`, `ISTEXT`) takes a reference too (#1412).
  The operand of a value operator, the top of the formula and a parameter such as the number of `ABS`,
  `N` or `ERROR.TYPE` are not.

So `{=SUM(INDEX(A1:A3,{1;2;3}))}` over `K1:K3` gives 1, 2 and 3, and `{=SUM(ABS(INDEX(A1:A3,{1;2;3})))}`
gives 6 in each cell. `{=SUM(VLOOKUP({2;3},A1:B3,2,0))}` gives 50 in each cell, because `VLOOKUP` returns no
reference. Next to a call that keeps a reference, its constant is reduced for each cell too.

A formula with one of the nine IS functions lifted over an array or a range of more than one cell is
evaluated for each cell too, wherever the call is (#1414). A cell outside that array reads `#N/A`:
`{=ISNA(A3:A4)}` over `K1:K3` is TRUE, FALSE and TRUE, and `{=ISNA(A3:A4)+SUM(ROW())}` is 2, 3 and 7. An IS
function over a single value does not: `{=SUM(ROW())+ISNA(5)}` is 6 in each cell. In the evaluation for a
cell, an `Operand` call such as `IFERROR` is evaluated for the element at the cell alone, so
`{=ISERROR(IFERROR(A2:A3,0))}` is FALSE in `K3`, and `{=IFERROR(ISNA(A3:A4),{5;6;7})}` is 7 there.

Some rules hold in every array formula (#1405, #1406):

- A call lifted over an array of one element gives an array of one element, not a value, so `SUM` skips
  text there: `{=SUM(LEFT({"ab"},1))}` is 0. A normal formula does the same. A call that gives a reference
  keeps it whole, as `INDEX(A1:B3,0,{1})` does.
- A parameter that reads a constant as a range (`R` in `ArgumentContexts`, the index of `HLOOKUP` and
  `VLOOKUP`) is lifted over a reference of one cell too: `{=SUM(HLOOKUP(2,A1:C2,I1,FALSE))}` is 0 for text
  in row 2. `{=SUM(LEFT("ab",I1))}` is `#VALUE!`.
- Where the formula reduces the array a call returns (`Operand` or `Constant` in `ArgumentContexts`), the
  call is evaluated for that element alone: `{=IFERROR(INDIRECT({"A1";"B2"}),0)}` is the value of A1, where
  `{=SUM(IFERROR(INDIRECT({"A1";"B2"}),5))}` lifts `IFERROR` and is 10. At the root or an operator of the
  formula, the element a `Constant` call gives there is read as a value, so a reference is `#VALUE!` unless
  the operator takes a reference: `{=SORT(INDIRECT({"B2";"A1"}))}` and `{=SORT(INDIRECT({"B2";"A1"}))+0}` are
  `#VALUE!`. So does a function of values, and `{=ABS(SORT(INDIRECT({"B2";"A1"})))}` is `#VALUE!` (#1456). A
  function that takes a reference reads the cell, as a normal formula does:
  `{=N(SORT(INDIRECT({"B2";"A1"})))}` and `=SORT(INDIRECT({"B2";"A1"}))` are 1.
- A `LET` or a `LAMBDA` call reduces its array as a `Constant` call does (#1456):
  `{=LET(x,SORT(INDIRECT({"B2";"A1"})),x)}` is `#VALUE!`, and the normal formula is 1 (#1412).
- Inside a `LET`, in its values and its result, and in the arguments of a `LAMBDA` call, the constant of
  `INDIRECT` or `OFFSET` is reduced wherever the formula reduces one, as Excel writes
  `=SUMPRODUCT(LET(x,INDIRECT(@{"A1";"B2"}),IFERROR(@x,0)))`: `{=SUMPRODUCT(LET(x,INDIRECT({"A1";"B2"}),IFERROR(x,0)))}`
  is 1, and over `K1:K2` it is 1 and 20 (#1415). The result of a `LET` and an argument of a `LAMBDA` call
  take a reference as a `LET` value does, so the call is evaluated for each cell:
  `{=SUMPRODUCT(LET(x,1,INDIRECT({"A1";"B2"})))}` over `K1:K3` is 1, 20 and `#N/A` (#1417).
  So does the body of a `LAMBDA`, called in place or by a `LET` name, a parameter or a defined name, as in
  `{=SUMPRODUCT(LAMBDA(y,INDIRECT({"A1";"B2"}))(1))}` (#1432). Excel shows the answer of an evaluation for the
  whole range when such a formula is entered, and these answers after a full calculation, as the recorder reads them.
- Where the formula reduces the array of `IF`, `CHOOSE`, `IFS` or `SWITCH` lifted over its condition, the
  evaluation for one cell takes the condition at the position of the cell and the element of the picked
  branch there, which is `#N/A` where the branch does not reach it, as past the condition: over `K1:K3`,
  `{=IF({1;1;1},ISNA(A3:A4))}` is TRUE, FALSE and `#N/A` (#1456). Where it is not reduced, as in `SUM`, `N`
  or `ROWS`, the call is lifted as before (#1417). A missing branch is 0: `{=ISNUMBER(IF({1;1},,A3:A4))}`
  is TRUE.
- Where `IF` with no third argument is evaluated for one element, a false condition gives the condition
  itself, not FALSE: `{=IF({0;1},7)}` is 0, `{=IF({FALSE},7)}` is FALSE, and over an empty A5:A6
  `{=ISBLANK(IF(A5:A6,7))}` is TRUE. Evaluated whole, as in `=IF({0;1},7)`, `{=ISLOGICAL(@IF({0;1},7))}` or
  `{=ISLOGICAL(LET(x,1,IF({0;1},7)))}`, it is FALSE (#1422).
- Where `IF` or `CHOOSE` is evaluated for one element, a branch that is a reference of many areas makes the
  element `#N/A`, whichever branch the condition picks, in one cell and over several:
  `{=IF({0;0},(A1:A2,B1:B2),5)}` is `#N/A`, and `{=ISNA(IF({1;1},A3:A4,(A1:A2,B1:B2)))}` is TRUE. `IFS` and
  `SWITCH` pick the other branch, and a normal formula gives 5 (#1419, #1456).
- A `LAMBDA` called in place, `LAMBDA(x,x)(A1:A3)`, is evaluated as a `LAMBDA` called by a name is. Evaluated
  for one cell, the body keeps the position of the cell: `{=LAMBDA(x,x)(A1:A3)+ISNA(A1:A3)*0}` over `K1:K3`
  is 1, 2 and 3, and `{=LAMBDA(x,SUM(ROW()))(1)+ISNA(A1:A3)*0}` is 1, 3 and 6 (#1456). Recordings before
  17 December 2026 evaluated the body as a formula of its own (#1420).
- Excel has a fault where an operator follows a `LAMBDA` called in place in an array formula, and its right
  operand takes 3 bytes in the stored formula: `""`, a whole number from 0 to 65535, or a function with no
  arguments, such as `PI()`. The body is then reduced as the operand is. `{=LAMBDA(y,IF({0;1},7))(1)&""}` is 0,
  and with `&"a"`, `&1.5` or `&A1`, or as `""&LAMBDA(...)(1)`, the `IF` gives FALSE. The answer stays after a full
  recalculation and a reload. XLibur gives FALSE for all of them, and `known-diffs.tsv` holds the cases (#1432).
- `TAKE` and `DROP` lifted over an array where they are given a reference give the range of each element,
  as `OFFSET` and `INDIRECT` do: `INDEX(TAKE(A1:B3,N(IF(1,{1;2}))),2,1)` is A1:B2, whose `ROWS` is 2 and
  whose `TYPE` is 64 in an array formula (#1409). Where the formula reduces that array, the range is
  `#VALUE!` unless a function takes it as a reference: `{=TAKE(A1:B3,N(IF(1,{1;2})))}`,
  `{=ABS(TAKE(...))}` and `{=ISERROR(TAKE(...))}` read `#VALUE!`, and `{=N(TAKE(...))}` is 1.

Some rules hold in normal and array formulas alike (#1412):

- A function that reads the cells of a reference (`SUM`, `MAX`, `COUNT`) reads a range in an array of
  references as the formula reduces a range: a normal formula intersects it with the cell of the formula, and
  an array formula takes its top-left cell, or over several cells the cell at the position of the cell of the
  formula. `=SUM(TAKE(A1:B3,N(IF(1,{1;2}))))` and `=SUM(OFFSET(A1,0,0,N(IF(1,{1;2})),2))` are `#VALUE!`, as
  A1:B1 does not meet column K; `{=SUM(TAKE(A1:B3,N(IF(1,{1;2}))))}` is 2; over `K1:L3` it is 2 and 20, 3 and
  30, and `#N/A`. A reference of one cell is read as it is.
  In the body of a `LAMBDA` a normal formula does not intersect the ranges of such an array, though it does a
  range written there, and reads their top-left cells: with `t` for the same `TAKE`, `=LAMBDA(x,SUM(x))(t)` is 2. An array formula over several cells still reads the cell at the
  position there, but not in a `LAMBDA` that `BYROW`, `MAP`, `REDUCE` or another such function calls:
  `{=SUM(MAP({1},LAMBDA(q,SUM(t))))}` over `K1:K3` is 2 in each cell. `BYROW` and `BYCOL` give their `LAMBDA`
  an array that holds the references, so `=SUM(BYROW(t,LAMBDA(x,SUM(x))))` adds A1 twice, where `MAP` gives
  each range: `=SUM(MAP(t,LAMBDA(x,SUM(x))))` is 44. A function passed by its name has no body, so
  `=SUM(BYROW(t,SUM))` is `#VALUE!` (#1480).
- Where one value is read, a normal formula takes the first reference of such an array: Excel writes `@` before
  a name, a `LET`, a `LAMBDA` call, `IF`, `CHOOSE`, `INDEX`, `OFFSET` or `INDIRECT` there. In a `LAMBDA` that
  `BYROW`, `MAP`, `REDUCE` or another such function calls, that range is read whole: with `t` for the same
  `TAKE`, `=SUM(BYROW(t,LAMBDA(x,SUM(x+0))))` and `=SUM(BYROW(t,LAMBDA(x,SUM(IFERROR(x,99)))))` are 44,
  `TYPE(x)` is 64 for each row, and `x+0`, `ABS(x)` or `ISERROR(x)` alone is many values, so `#CALC!`. In a
  `LAMBDA` no such function calls, its top-left cell is read: `=SUM(LAMBDA(x,x+0)(t))` is 1. Outside any
  `LAMBDA` the formula intersects it, and `=SUM(LET(x,t,SUM(IFERROR(x,99))))` is 99. `TAKE`, `SORT`, `IFS` and
  `SWITCH` get no such `@`: `=SUM(BYROW(t,LAMBDA(x,SUM(TAKE(x,1)+0))))` is `#VALUE!` (#1507).
  `IFERROR` and `IFNA` get an `@` of their own too where the text of the other argument does not show it is one cell:
  `=SUM(BYROW(t,LAMBDA(x,SUM(IFERROR(x,A1:A3)))))` is 2. A `LAMBDA` that a defined name holds has no `@` in it: for a
  name `AddFn` of `=LAMBDA(x,SUM(x+0))`, `=SUM(BYROW(t,AddFn))` is `#VALUE!`.
- An `@` written before such an array gives the first reference: `=SUM(@t)` and `{=SUM(@t)}` are 11 (#1507).
- `N` and `T` read the top-left cell of each reference of such an array, wherever the formula is (#1507).
- `AGGREGATE` is lifted over an array given after its first range or data set, and not over one given there. With
  A1:A3 as 1, 2 and 3 and `r` for `INDIRECT({"A1";"A2"})`, `=SUM(AGGREGATE(14,6,A1:A3,r))` reads each k from its cell
  and is 5, `=SUM(AGGREGATE(9,6,A1:A3,r))` adds two sums, and `=SUM(AGGREGATE(14,6,r,1))` is `#VALUE!`. Function 13
  is `#VALUE!` over more than one reference. A k whose cell holds an error is `#VALUE!`, where an error given
  directly is itself. A data set given as an error is the result, even with option 6 and an error in k. A missing one
  is `#VALUE!`, and text or a logical is `#NUM!` (#1432).
- A unary plus and `IFERROR` or `IFNA` give values, never a reference: `=AGGREGATE(9,6,+A1:A3)` and
  `=AGGREGATE(9,6,IFERROR(1/0,A1:A3))` are `#VALUE!`, and `=COUNTA(+C1)` is 1 for an empty C1 (#1432).
- A normal formula whose helper calls a `LAMBDA` with only `ROW` or `COLUMN` as its body, where the text does not
  show that the argument is one cell, gives an error for the whole result: `#VALUE!` for `BYROW`, `BYCOL` and
  `MAP`, and `#CALC!` for `REDUCE`, `SCAN` and `MAKEARRAY`. Excel shows it as `LAMBDA(x,@ROW(x))`, though
  that formula typed with the `@` gives the numbers, as does a `LAMBDA(x,ROW(x))` in a defined name.
  `=SUM(BYROW(A1:B2,LAMBDA(x,ROW(x))))` is `#VALUE!`. `ROW(A2)`, `(ROW(x))`, `-ROW(x)` and `IF(1,ROW(x))` give a
  number. Excel reads this error as one that `COUNT`, `ISERROR` and `TYPE` give too, and only `IFERROR` catches it:
  `=ISERROR(MAP(A1:A2,LAMBDA(x,ROW(x))))` is `#VALUE!`, where XLibur gives TRUE (#1507).
- A normal formula reduces the array of references a `Constant` call gives before an argument that reads
  one value: `=IFERROR(SORT(INDIRECT({"B2";"A1"})),5)` and `=SUM(IFERROR(SORT(INDIRECT({"B2";"A1"})),5))`
  are 1, as Excel writes `@` before `IFERROR`. Where the argument takes an array, the call is lifted and reads
  each reference as a value: `=SUMPRODUCT(IFERROR(SORT(INDIRECT({"B2";"A1"})),5))` is 10.
- A normal formula reduces the condition of `IF` and `CHOOSE` to its top-left element where an argument reads
  one value, and intersects the branch: Excel writes `=ISNA(@IF(@{1;1},A3:A4))`, which is FALSE in `K1`, and
  `=N(IF({1;1},A3:A4))` with no `@` (#1417). A `LET` value or result, an argument of a `LAMBDA` call and its
  body keep the array of `IF`, as Excel writes the `@` before the `LET`: `=ISNA(LET(x,1,IF({1;1},A3)))`
  reads A3, and is TRUE. An operator or an argument for one value inside them still reduces it.
- Excel writes no `@` before a `LET` whose result, through its names and a `LET` in it, is an `IF` or `CHOOSE`
  over an array condition with a branch that is not one cell by its text (below). The array stays whole:
  `=SUM(LET(x,1,IF({1;1},A4:A5)))` adds two values, and `=LET(x,1,IF({1;1},A4:A5))` and
  `=ISNA(LET(x,1,IF({1;1},A4:A5)))` are `#VALUE!`. An operator, or a function that reads the array through a
  parameter for one value, keeps it whole in an outer `LET` too. Any other function, a `LAMBDA` or a defined
  name around the `IF` does not: `=LET(x,1,IF(TRUE,IF({1;1},A4:A5)))` is the value of A4 (#1432).
- Unary `+` intersects a range as any operator does: `=SUM(+A4:A5)` is `=SUM(+@A4:A5)` (#1432).
- A parameter that takes a range as it is and reduces a constant (`N`, `T`, `ISEVEN`, `ISODD`) gets no `@`
  before a call that can give a reference, such as `LET`, a `LAMBDA` call, `IF` or `TAKE`. The function is
  lifted over the array, which a normal formula shows as `#VALUE!`: `=N(LET(x,1,{3;4}))` is `#VALUE!`, where
  `=N(SORT({4;3}))` is 3 and `=SUM(N(LET(x,1,{3;4})))` is 7. `TYPE`, an operator and the condition of `IF`
  get the `@` before a `LET` or a `LAMBDA` call: `=TYPE(LET(x,1,{3;4}))` is 1 (#1423).
- The array `IF`, `CHOOSE`, `IFS`, `SWITCH` or `IFERROR` gives holds 0 for a missing branch or an empty cell, as
  an array holds no blank: `=COUNT(IF({1;0},,7))` is 2. A normal formula lifts `IF` and `CHOOSE`, and a
  missing branch or an empty cell is 0, only where each branch that can give a reference is one cell by its
  text: `=ISBLANK(IF({1},A5))` and `=ISBLANK(IF({1},INDEX(A5:A6,1)))` are FALSE. Otherwise Excel writes the `@`
  before the condition, as in `=ISNUMBER(@IF(@{1;1},,A3:A4))`, and the branch stays blank:
  `=ISNUMBER(IF({1;0},,INDIRECT("A3")))` is FALSE (#1419), and `=ISBLANK(IF({1},A5:A5))` is TRUE (#1424).
  One cell by its text is a cell written alone (`A5`, not `A5:A5`), a value after `@`, a name defined as a
  cell written alone or a constant (`5`, `-5`, `"a"`, `{1,2}`, `#REF!`), a name a `LET` binds to
  such a text, a parameter of a `LAMBDA` whose value is no reference, `INDEX` whose row and column, where given, are numbers other than 0 (`INDEX(A5:B6,1)` too, though it gives
  a row of two cells, and not `INDEX(A5:B6,,1)`), `OFFSET` of one cell with no
  height or width but 1, `OFFSET` of any reference with both 1, `IFERROR`, `IFNA`, `XLOOKUP` whose return array is one column for a lookup array of one column, or
  one row for one row, and `IF`, `CHOOSE` or `LET` whose results are each one cell or no reference. `INDEX`
  with one index is not where its source is `TAKE`, `DROP`, `IFS`, `SWITCH` or a `LAMBDA` call, or an `IF`,
  `CHOOSE` or `LET` that can give one of them. `INDIRECT`, `TAKE`, `DROP`, `SWITCH`, `IFS`, a `LAMBDA` call, a name defined as a formula such
  as `1+1`, and a name that is not defined never are:
  `=ISBLANK(IF({1},INDEX(A5:A6,B2)))` and `=ISBLANK(IF({1},TAKE(A5:A6,1)))` are TRUE (#1429).
- `IFERROR` and `IFNA` evaluated for one element of an array of references give the cell the element refers
  to, and do not catch an error in it: where A3 is `#N/A`, `{=IFERROR(INDIRECT({"A3";"A1"}),5)}` and
  `=IFERROR(TAKE(A3:A4,N(IF(1,{1;2}))),5)` are `#N/A`, and `{=IFERROR(INDIRECT("A3"),5)}` is 5. An element
  that is an error itself is caught, as in `{=IFERROR(INDIRECT({"X";"A3"}),5)}`. `INDIRECT` and `OFFSET` over
  an array of one give an array too, so `{=IFERROR(INDIRECT({"A3"}),5)}` is `#N/A`. A cell is no array:
  `{=IFERROR(INDIRECT(B1),5)}`, where B1 is the text `A3`, is 5 (#1432).
- In an array formula a range that `IFERROR` or `IFNA` gives is an array of its values:
  `{=ISREF(IFERROR(1/0,A5:A6))}` is FALSE (#1432).
- `ROW` and `COLUMN` give an array of one element for one row or column, where the formula reduces no array:
  `{=TYPE(ROW(A2))}` is 64, and `=TYPE(ROW(A2))` is 1. `INDIRECT` over it gives an array of references, so
  `=SUMPRODUCT(INDIRECT("A"&ROW(A2)))` is 0 and `{=SUM(INDIRECT("A"&ROW(A2))*1)}` is `#VALUE!` (#1432).
- A normal formula reduces a range, and the array of a call, in `INDIRECT` and `OFFSET` where it reduces a
  constant: `=ROWS(OFFSET(A1,0,0,ROW(A2:A3)))` is `=ROWS(OFFSET(A1,0,0,@ROW(A2:A3)))`, 2. It also reduces
  them where only a constant keeps its array, as in `=SUM(N(OFFSET(A1,ROW(A1:A2),0)))` (#1432).
- An array formula over several cells lifts `INDEX`, `XLOOKUP`, `SEQUENCE`, `MAKEARRAY` and the like over an
  array of one, and shows the first value of the result in each cell: over K1:K3, `{=INDEX(A1:B3,0,{1})}` is
  A1 in all of them, and `{=INDEX(A1:B3,0,1)}` is A1:A3. `SORT` gives its whole result for both (#1432).
- A normal formula evaluates `IFERROR` and `IFNA` over an array that no call gives for its top-left element,
  as Excel writes `=ISBLANK(@IFERROR({#N/A},A5))`. A reference the alternative gives stays a reference, and
  any other blank is 0, as an element of the array: `=ISBLANK(IFERROR({#N/A},A5))` is TRUE,
  `=N(IFERROR({#N/A},A5:A6))` is `#VALUE!`, and `=ISBLANK(IFERROR({#N/A},IFERROR(A5,0)))` is FALSE (#1429).
- An array formula reads the reference a `Constant` call gives as `#VALUE!`, unless a function takes it as a
  reference: `{=ABS(SORT(INDIRECT({"B2";"A1"})))}` is `#VALUE!`, `{=ISERROR(SORT(INDIRECT({"B2";"A1"})))}`
  is TRUE, and `{=N(SORT(INDIRECT({"B2";"A1"})))}` is 1. Over `K1:K3`,
  `{=ISNA(SORT(INDIRECT({"B2";"A1"})))}` is FALSE, FALSE and TRUE (#1456).
- `SORT`, `SORTBY` and `UNIQUE` lifted over an array read their arrays once, for the first element whose other
  arguments are not errors. For a later element the arrays are missing, so `UNIQUE`, and `SORTBY` with one key,
  give a blank value. `SORT`, and `SORTBY` with more keys, give `#VALUE!`. An error in the arguments of a later
  element comes first. Over `K1:K3`, `{=UNIQUE(A1:A3,{"x";FALSE;FALSE})}` is `#VALUE!`, A1 and 0, and
  `{=SORT(A1:A3,1,1,{FALSE;FALSE})}` is A1, `#VALUE!` and `#N/A`. A normal and a dynamic array formula do the
  same (#1222).
- `INDEX` and `XLOOKUP` lifted over an array give a range or a slice for each element, which the formula
  reduces as it reduces a range. In `K1`, `=SUM(INDEX(A1:B3,N(IF(1,{1;2})),0))` is `#VALUE!`, as no row of
  A1:B1 meets it. Over `K1:L1` the array formula adds A1 and A2 in `K1`, and B1 and B2 in `L1`. A dynamic array
  formula takes the top-left cell of each (#1222).
- An array formula over several cells that is evaluated for each cell reduces no array that a lifted call gives.
  Where one value is read, the array is `#VALUE!` in every cell: over `K1:K3`,
  `{=INDEX(A1:A3,N(IF(1,{1;2;3})))+ISNA(A1:A3)*0}` and `{=N(LEFT("abc",N(IF(1,{1;2;3}))))+ISNA(A1:A3)*0}`. It
  is `#VALUE!` in an IS function and `ERROR.TYPE` too, however deep in their argument the array is:
  `{=ISERROR(INDEX(A1:A3,N(IF(1,{1;2;3})))+0)}`. `IFERROR`, and `IF` or `CHOOSE` with one condition, take the
  element at the position of the cell instead (#1222).
- The array of a lifted `INDEX`, `INDIRECT`, `OFFSET`, `TAKE`, `DROP` or `XLOOKUP`, in an argument that takes a
  reference, has the formula evaluated for each cell: `{=N(INDEX(A1:A3,N(IF(1,{1;2;3}))))}` over `K1:K3` is
  `#VALUE!`, and the same formula without `N` is A1, A2 and A3 (#1222).
- An array formula reads the array of references `OFFSET` or `INDIRECT` gives as `#VALUE!` where one value is
  read, in one cell too: `{=OFFSET(A1,N(IF(1,{0;1})),0)+0}` (#1222).

`ROW()` and `COLUMN()` with no argument give the rows and columns of the range of the formula. In an
evaluation for one cell they give the rows from the first row of the range to the row of the cell, and the
columns likewise.

`known-diffs.tsv` holds the cases this rule does not fit.

## CELL format codes

`Record-CellFormatCodes.ps1` records what `CELL("format")`, `CELL("color")` and `CELL("parentheses")` give
for each number format in `src/XLibur.Tests/Resource/Other/CellFormatCodes.tsv`, which the corpus cannot set up
(#1372). To add a format, add a row with the format alone and run the script. `CellFunctionTests` checks
XLibur against the file.

## MOD near the smallest normal double

`Record-ModNearSmallestNormal.ps1` records `MOD` to the bit for each row of
`src/XLibur.Tests/Resource/Other/ModNearSmallestNormal.tsv` (#1369). The corpus cannot hold these cases: it
compares numbers within a tolerance, and its absolute tolerance of 1e-300 is larger than the numbers. A row
holds four doubles as 16 hexadecimal digits each. The number is `(a-b)` and the divisor is `(c-d)`, so a row
can give `MOD` a subnormal number. To add a case, add a row with the four doubles and an empty result, and
run the script. `MathTrigTests` checks XLibur against the file.

## Comparison rules

Numbers match within relative 1e-12 (absolute 1e-300 near zero). Text is ordinal. An error must be the same
code. Empty, zero and the empty string are different types. Dates are compared as serial numbers. A `grid`
matches when it has the same rows and columns and each cell matches by these rules.

One exception: a formula Excel refuses at entry (`rejected`) matches XLibur refusing it or evaluating it to any
error value, because such a formula cannot exist in a workbook Excel wrote. XLibur evaluating it to a number,
text or boolean is still a difference.

A known-differences row fails the run when the case now agrees with Excel (the row is stale), when XLibur's
answer changed, or when Excel's stored answer no longer matches the row.

## Limits found while recording

- Excel refuses a formula holding a literal above about 9.99E307 (`1E308`), so cases use `9E307`.
- Keep locale-dependent text out of cases (`VALUE("1/2/2020")`). The corpus is en-US.
- Volatile and environment functions (`TODAY`, `NOW`, `RAND`, `INFO`) are not for this corpus. `CELL("filename")` is
  recorded only for the recorder's unsaved workbook, where it is empty.
- An empty cell that an earlier case used and cleared reads differently from a cell no case used: `=SUM(MAP({1,3},
  LAMBDA(x,IF(x=1,A1,x))))` gives `#N/A` on a never-used `A1` and 3 after a case wrote and cleared it (#1421). The
  recorder therefore gives each case a new worksheet in place of the last, named `Sheet1` and in position 1, and
  never clears cells. A full re-record (Excel 16.0.20625, 582 s for 25.7k cases, no slower than clearing) gives
  the committed answers for every case. Excel can change an answer without a new build: see
  [Answers that changed](#answers-that-changed).

## Answers that changed

On 19 December 2026 a full re-record of the corpus with Excel 16.0.20625.20232 changed 58 rows (#1435). Each
new answer is the same in two recordings with multithreaded calculation on and one with it off. The corpus
holds the new answers.

- 46 array formulas evaluated for each cell or picking one element of `IF` or `CHOOSE`: 42 rows of
  `formula-array.tsv` from #1412, #1417, #1419 and #1420, and `IF#45` to `IF#47` and `CHOOSE#10` in
  `strict-numeric.tsv`. Recordings with the same build on 16 and 17 December gave the old answers, and the
  rules above were written from them. Office was last updated on 16 December, before those recordings, so
  the binary did not change. The cause is not known. XLibur gives the new answers for all of
  them, by the rules above. A re-record of `text.tsv` on 23 December changed 11 of its rows to agree: 8 with
  a branch of many areas, and 3 where a function of values reads `SORT` (#1456).
- 4 rows of `text.tsv` where a `LET` in a normal formula gives the array of `IF` or `CHOOSE` over a branch of
  many cells, such as `=LET(x,1,IF({1;1},A4:A5))`. They now give `#VALUE!`, as XLibur does (#1432).
- `=ISNUMBER(LAMBDA(x,ROW(x))(A1:A3))` in `text.tsv` ends the Excel process of the recorder since
  23 December, so it keeps its earlier answer. To re-record `text.tsv`, take that row out first.
- `EDATE#79` now gives `#VALUE!`, as XLibur does, so its row in `known-diffs.tsv` is gone.
- 11 `ACCRINT` rows of `accrint-amor.tsv`, which Excel 16.0.20527 recorded on 14 December. Excel 16.0.20625
  gives a number where 16.0.20527 gave `#NUM!`, and XLibur gives the same number (#1457).
- 26 `ACCRINT`, `COUPNUM` and `TBILLPRICE` rows of `workbook-1904.tsv`, which Excel 16.0.20527 recorded on
  16 December. In a 1904 workbook the functions of securities (`ACCRINT`, `AMORLINC`, `COUP...`, `DISC`,
  `PRICE`, `TBILL...`, `YIELD` and the like) and `YEARFRAC` add the 1462 days between the date systems to a
  serial, and then read it as a serial of the workbook. So 28 February 2007 counts as 1 March 2011, and a
  serial from 2955542 on is past 9999, which is `#NUM!`. The exceptions are
  basis 2 and 3 of `YEARFRAC` and of the functions that use it, such as `DISC`, which only subtract the
  serials, and `AMORLINC` and `AMORDEGRC`, which charge a whole year, unless basis 1 needs the year of a late
  purchase. `EDATE`, `EOMONTH`, `DAYS360`, `DATEDIF`, `WEEKNUM`
  and `NETWORKDAYS` read the serial as it is. For a serial past 9999, Excel's `COUPPCD`, `COUPNCD`,
  `COUPDAYBS`, `COUPDAYS`, `COUPDAYSNC`, `ACCRINT` and `ACCRINTM` can give a number with no meaning, such as
  6.5E+295. XLibur gives `#NUM!` (#1457).

## Multithreaded calculation

The recorder records with multithreaded calculation on, as Excel has it by default, so the corpus holds what
users see. `-SingleThreaded` records every file with it off, to compare the two settings.

The setting changes ten of the 25.7k cases. Excel 16.0.20625, December 2026: one re-record of the whole
corpus with it off, and three with it on (two in file order, one in reverse file order) for the first three below.

- `{=IFERROR(LEN(A2:A3),5)+SUM(ROW())}` over `K1:K3` (`FORMULAARRAY#1297`, #1417). With it on, it is 7, 11 and
  `#N/A`. With it off, `CalculateFull` gives 8 in K2, but the value Excel computes when the formula is entered is
  still 11. The three runs with it on agree, and the formula alone in a new workbook gives 11 every time.
- `=WEEKNUM(43831,255)` and `=WEEKNUM(43831,1000000)` (`WEEKNUM#32`, `WEEKNUM#33`). Each is `#NUM!` alone. With
  it on, each gives 1 right after `=WEEKNUM(43831,2.5)`, in any cell or workbook of the instance, and only on
  some runs: 16 of 20 in #1302, 3 of 3 here. No clear of the cells, new workbook or full rebuild stops it. So
  `date.tsv` is recorded with it off (#1278).
- Seven array formulas over `K1:K3` whose range holds `A3` as `#N/A` and is read by `IF`, `LAMBDA` or `LET` (#1419,
  #1420), the last seven rows of `formula-array.tsv`. With it off, a cell of such a formula gets the value of the
  first cell or `#VALUE!`: `{=LAMBDA(x,x)(A1:A3)}` is 1, x and 1. With it on, it is 1, x and `#N/A`, as XLibur
  gives, and the corpus holds that. Two runs of the seven with it on agree. Each row's note names the cell the
  setting changes. On 19 December 2026 the setting changes only `{=N(IF({1;0},A3:A4,(A1:A2,B1:B2)))}` and
  `{=N(LET(x,1,IF({1;1},A3:A4)))}` of the seven. The other five give the same answer with it off as with it on
  (#1435).

Every other case in the corpus gives the same answer with the setting on or off, and the runs with it on agree.
