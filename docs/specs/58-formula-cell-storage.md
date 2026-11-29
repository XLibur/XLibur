# 58. Formula cell storage: shared runs, lazy A1 text, and the formula row array

Status: draft (H1 spike, 2026-11-29). Not started.

## Goal

A loaded formula cell keeps 311 B, and after the first read of an uncached workbook it keeps 575 B.
A number cell in the same column keeps 0 B more than no cell at all. This spec cuts what a formula
cell costs to hold and to evaluate, without changing what a save writes.

## Accounting (measured, `profile formulaacct`, H0 read fixture, 50,000 formulas `SUM(Dn:Hn)` in column O)

The components add up to 311.8 B per formula, and the measured retained difference is 311.0 B.

| Component | Per formula | 50k formulas | Share |
|---|---:|---:|---:|
| `XLCellFormula?[]` row array, 16 slots for column O | 152 B | 7.25 MB | 49% |
| `XLCellFormula` object | 80 B | 3.81 MB | 26% |
| A1 text, one string per cell | 62 B | 2.97 MB | 20% |
| `RowData` buckets of the formula slice | 17 B | 0.83 MB | 5% |
| Kept tree after the first evaluation (`ReferenceNode` 96, `Reference` 64, `FunctionNode` 40, `ValueNode[]` 32, `Formula` 32) | 264 B | 13.2 MB | |

Load allocates 329 B per formula, so only 18 B per formula is garbage. The load parses nothing:
every `_ast` is null after `new XLWorkbook`. So "keep only the raw text and parse on first use" is
already the behaviour, and the cost is storage, not parsing.

## Changes, cheapest first

### 1. Shared runs of normal formulas (measured in a prototype)

A file written by XLibur, ClosedXML or most generators has a normal `<f>` per cell, not
`t="shared"`. A column filled down has the same R1C1 text in every cell. The loader can find such a
run cheaply and give every cell of it one `SharedFormulaGroup`. Evaluation and the dependency tree
already read a cell through its group's tree (#513, #686), so 50,000 trees become one.

The group also keeps its `A1Template` (#542), so `XLCellFormula.A1` can be written on demand from the
group and the cell's anchor, and the loader does not allocate a string for a cell that matches.

Prototype: branch `scratch/h1-detect` (throwaway). Per column it keeps the previous formula. When
the next row's formula arrives, it converts the previous text to R1C1 once, builds the template, and
checks that the template writes the new text at the new cell (`A1Template.Matches`, no allocation).
After that, each cell of the run costs one template write into a stack buffer and a span compare.

| Rung, Uncached | Base alloc | Prototype alloc | Base retained | Prototype retained |
|---|---:|---:|---:|---:|
| LoadOnly | 68.72 MB | 65.75 MB | 51.41 MB | 48.48 MB |
| OpenAndReadAll | 136.52 MB | 124.01 MB | 64.04 MB | 48.48 MB |

Checksums are unchanged (1 and 8,737,707). The full TUnit suite (18,794 tests, net10.0) passes with the
prototype switched on for every load (`XLIBUR_H1_DETECT=1`).

Time, median [range] of 7 interleaved runs under the bench lock, machine 14-22% busy (a second run at
33-96% busy agreed): Uncached OpenAndReadAll 1,372 [1,280-2,469] ms to 1,201 [1,115-1,847] ms, about
-170 ms. LoadOnly 795 to 818 ms and Cached OpenAndReadAll 1,028 to 1,055 ms, both inside the noise.
The formula column itself costs about 83 ms of LoadOnly over a number column (839 against 755 ms,
9 runs), not half the load.

Rules the real change must keep:

- **A save writes what the file had.** A detected group is marked as such, and `SharedFormulaPlan`
  ignores it, so a sheet of normal formulas is not written back as `t="shared"` (ADR 0003, #692).
- **A match is exact.** A cell joins a run only when the template writes its A1 text character for
  character, and never when the written text has `#REF!` (an off-sheet move).
- **The worst case is bounded.** The prototype's naive detector costs one A1 to R1C1 conversion and one
  template per run start. On runs of two (pattern changes every second row) that measured
  +39.5 MB allocation and +7.4 MB retained on a 50k-row column. The real change needs both:
  - a skeleton check before any conversion: the two texts are equal once every digit run is skipped;
  - a minimum run length before a group is made (for example 8), with back-off after a failure.
- **Lazy A1 stays correct.** Every write of `A1` already goes through `InvalidateExtent`, which drops
  `_shared`. The getter writes the text from the group before anything drops it.
- **Excel's own `t="shared"` followers** get the same lazy A1 (the loader now calls
  `SharedFormula.ToA1` for every follower cell). Inferred saving: 62 B per follower cell.

Overlap: this removes most of H8's uncached recalculation cost (per-cell parse). Coordinate with H8.

### 2. A formula row holds one formula (inferred; H2 owns the slice layout)

`Slice<T>.RowData.CreateForSet` sizes a narrow row by the highest column index, so one formula in
column O costs a 16-slot array (152 B). A row that holds one element can store it in `_storage`
directly for a reference `T`, or a narrow row can be a popcount-compacted array (one slot, 32 B).
Inferred saving: 120 to 152 B per formula row, 6.0 to 7.25 MB on the fixture. The same shape costs
`XLStyleValue[]` 152 B per row for the three date columns. This is H2's file (`Slice.Lut.cs`); hand
the numbers to H2 rather than change the slice here.

### 3. A smaller `XLCellFormula` (inferred from the field layout)

80 B today: four references, `_visitedByWalk` (long), `_maxShiftableRow`, `_maxShiftableColumn`,
`_sharedAnchor` (two ints) and five one-byte fields. The two shift bounds are a cache for the shifter
and could move to `FormulaExtra` or be computed on demand. With them and `_sharedAnchor` packed, the
object is 56 to 64 B. Inferred saving: 16 to 24 B per formula (0.8 to 1.2 MB). Lowest value; do last.

## Combined (inferred)

Changes 1 to 3 take a loaded formula cell from 311 B to about 100 B (80 or 56 object, 0 text, 0 to 32
slot, 17 bucket), and after the first evaluation from 575 B to the same, since the tree is shared.
LoadOnly retained goes from 51.4 MB to about 41 MB on the fixture.

## Measure with

- `dotnet run -c Release --framework net10.0 --project src/XLibur.Benchmarks -- profile formulaacct`
- `... -- profile readall 7` (H0 rungs) and `profile loadalloc`.
- A worst-case fixture with runs of two, and Excel-saved `t="shared"` files (`profile sharedread`).
- Round trip: `RoundTripCensusTests`, `KeepExcelMarkupTests`, the kept-part tests, and
  `SharedFormulaWriteBenchmarks` to confirm a save writes the same `<f>` elements.
