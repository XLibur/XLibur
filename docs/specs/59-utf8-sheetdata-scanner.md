# Spec 59 (draft): a UTF-8 byte scanner for `<sheetData>`

**Area:** Performance (load time)
**Status:** Draft from the H4 spike. Not started. The number may need renumbering against other drafts.
**Depends on:** #1044 (H0 baseline rungs). Builds on #1048 (H7, one inflate for large parts) if that lands first.
**Evidence:** `tools/h4scan` on this branch; the throwaway integration is branch `scratch/h4-proto`.

## Summary

Spec 02 deferred a UTF-8 tokenizer. The spike says build it. Only the tokenizer changes: the scanner hands each
cell's attributes and value characters to the same `WorksheetSheetDataReader` setters the `XmlReader` path
calls, so the model, the styles and the kept parts stay as they are.

Measured on the XLBench fixture (50,000 x 15, 33 MB `sheet1.xml`), i7-7820X, net10.0, 7 interleaved runs per
side, machine-wide bench lock held:

| What | XmlReader | Scanner |
|---|---:|---:|
| Tokenize the in-memory part, XLibur's attribute and value reads, no model | 377 ms [371-389] | 86 ms [82-94] |
| Inflate and tokenize from the zip stream | 429 ms [414-448] | 113 ms [107-154] |
| `new XLWorkbook(stream)` (LoadOnly), uncached | 753 ms [732-850] | 416 ms [395-531] |
| LoadOnly, cached | 786 ms [737-1,229] | 428 ms [400-870] |
| LoadOnly allocation | 68.66 MB | 68.58 MB |

The LoadOnly rows both buffer the whole part, so the scanner is the only difference. The base as shipped (streamed,
two inflates) measured 800 ms [780-841] in the same run. A bare `XmlReader.Read()` walk of the same bytes, doing
nothing, is 228 ms [220-243]. The scanner, with the per-cell parse work, is well under that floor.

The scanner does not reduce allocation. The load's 68.7 MB is the model (H1, H2, H3), not the tokenizer, which
already read values through `ReadValueChunk`.

## Design

### Data shape

One `ref struct CellTok` per cell: row, column (0 when `r` is absent), style index, type code, the `<v>` text
as `ReadOnlySpan<char>` over a reused 64-char buffer, the formula text and its `t`, `si` and `ref`, `cm`,
`vm` and `ph`. One `RowAttrs` struct per row. A struct sink receives them and calls the existing setters
(`SetCellValue`, `LoadSharedFormula`, `LoadArrayFormulaXml`, `ApplyRowCustomProps`,
`EnsureStyleForBlankCell`). `scratch/h4-proto` has that sink, about 140 lines, in
`WorksheetSheetDataReader.H4.cs`.

### Two parsers in one scanner

- **Canonical cell.** The shape Excel and XLibur write: `<c r=".." s=".." t="..">`, single spaces and double
  quotes, `<f>`text`</f>`, then `<v>`text`</v>`, no whitespace, plain ASCII. It matches literal bytes and
  widens the value into the char buffer in the same pass. This took the tokenizer from about 135 ms to 85 ms (unlocked runs, so a rough figure).
- **General cell.** Any order of attributes, either quote, whitespace around `=`, entities and character
  references, CR/LF normalisation, strict UTF-8, whitespace-only text. When the canonical parser declines a
  cell, the general one reads it. Neither emits a cell until the whole cell has been read.

### Streaming

A row is emitted only after its end tag is in the buffer. A caller can feed the inflating stream in chunks
(1 MB in the spike) and carry the partial row forward. That gives 113 ms with the inflate included, and no
33 MB buffer. The buffered prototype rents 64 MB from `ArrayPool`, which is what `MaxBufferedLength` exists to
prevent. Ship the streaming form, reading through #1048's single-inflate stream.

### Fallback

The scanner refuses, and never guesses at, every construct below. A refusal is exact, because a refused part
takes today's path.

- comments, CDATA and processing instructions inside `sheetData`;
- `xmlns` declarations or `xml:space` inside `sheetData`;
- a prefix other than the one `sheetData` was written with (Strict and `x:` parts are accepted);
- any child of `row` other than `c`, or of `c` other than `f`, `v`, `is` in that order (`extLst`,
  `mc:AlternateContent`, a `v` before an `f`);
- attribute values that need normalisation or decoding (`&`, tab, CR, LF);
- duplicate known attributes; an unknown `t`; a reference past XFD1048576;
- text that fails strict UTF-8, holds a control character, U+FFFE or U+FFFF, or an unknown entity;
- `<is>` is captured as a span and handed to the existing `InlineString` path. The prototype refuses it;
  production should hand it over.

Granularity. The prototype validates the whole part with a null sink, then applies it. That costs +66 ms and
+3 MB (482 ms against 416 ms LoadOnly), because the validation pass still makes formula strings. Two cheaper
options:

1. **From the failing row on (recommended).** Rows are emitted only when complete, so on a refusal the rows
   before it are already in the model, and the rows from it onwards go to an `XmlReader` created over the
   remaining bytes with `ConformanceLevel.Fragment` and an `XmlParserContext` that holds the namespaces in
   scope. No rollback. Not prototyped.
2. Optimistic whole part, reloading the workbook without the scanner on a refusal. Simple and exact. It costs
   a second load on refused files only.

### Leniency that must be closed before shipping

The XmlReader throws on malformed input that the scanner accepted in the spike (measured, `h4scan synth`):

- `]]>` in text;
- an undeclared prefix on an attribute the scanner ignores;
- a malformed name or invalid UTF-8 in a region the scanner skips.

Fixes: `Utf8.IsValid` over the part (3.2 ms on 33 MB, measured), a `]]>` check in the text loops, and a set of
the declared prefixes checked for every prefixed attribute.

## Work plan

| # | Task | Size |
|---|---|---|
| 1 | Differential harness as a test: load every resource through both tokenizers and assert equal cells, styles, formulas and kept parts. `h4scan diff` and `h4scan synth` are its seed. | M |
| 2 | Scanner in `Excel/IO`, behind an internal switch, with the general parser and the full fallback list | M |
| 3 | Sink to the existing setters; inline strings handed to the existing path | S |
| 4 | Streaming over #1048's stream; fallback from the failing row on | M |
| 5 | Close the leniency list; switch it on; remove the `XmlReader` row loop only if task 4 does not need it | S |

## Evidence of equivalence so far

- `h4scan diff src`: 883 worksheet parts, 780 accepted with tokens identical to the `XmlReader` path, 103
  refused, 0 mismatches. The refusals came from row attributes the first cut did not model (78) and from the
  spike's locator, which is cruder than `SheetDataLocator` (23 with a BOM or a comment before the cells).
- `h4scan synth`: 51 hand-written constructs. All accepted cases are identical, except `<is>`, which differs
  only in how the span is serialised. The two lenient cases are listed above.
- The full `XLibur.Tests` suite on `scratch/h4-proto` with the scanner on (`XLIBUR_H4_SCAN=validated`):
  the suite caught one real defect, a canonical parser that accepted `A1048577`. With that fixed, 18,786 tests
  pass, 0 fail; 7,133 sheet loads took the scanner and 140 fell back to the `XmlReader` path.
- The fixture's cell-by-cell content hash (address, type, value or formula, number format, bold) is identical
  across base, buffered and scanner loads, and the checksum is 8,737,707.
