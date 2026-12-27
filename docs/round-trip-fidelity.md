# Round-trip fidelity

What survives a load → save round trip for content XLibur has no object model for.

Every claim here is backed by a test in `src/XLibur.Tests/Excel/RoundTripFidelityTests.cs`. If someone
later changes the save path to rebuild packages from scratch, those tests fail rather than quietly
dropping a user's chartsheets.

## The mechanism

XLibur does not build a new package on save. It reopens the package it loaded and rewrites only the
parts it models:

```csharp
// XLWorkbook_Save.cs
var package = File.Exists(filePath)
    ? SpreadsheetDocument.Open(filePath, true)
    : SpreadsheetDocument.Create(filePath, spreadsheetDocumentType);
```

`SaveAs` to a new path or stream copies the original package there first and then does the same
thing. So the default for any part XLibur does not understand is **survival**, not loss — the
opposite of what you would expect from a library that reads into a model and writes back out.

Two consequences:

- Preservation is free and automatic. There is nothing to opt into.
- Preservation requires an original package. A workbook created with `new XLWorkbook()` has nothing
  to carry forward, which is the hard boundary of everything below.

## Findings

| Content | Parts survive | Sheet references survive | Modelled | Notes |
|---|---|---|---|---|
| Chartsheets | ✅ | ✅ | ❌ | Kept as `XLWorkbook.UnsupportedSheet` |
| Dialog / macro sheets | ✅ | ✅ | ❌ | Same path as chartsheets |
| Form controls | ✅ | ✅ | ❌ | `<controls>` incl. `mc:AlternateContent` and anchors |
| ActiveX | ✅ | ✅ | ❌ | Both `activeX1.xml` and `activeX1.bin` |
| Timelines | ✅ | ✅ | ✅ | Modelled as of spec 35; a timeline nobody edits is still passed through untouched |
| Custom XML | ✅ | n/a | ❌ | `customXml/item*.xml` and props |
| Slicers | ✅ | ✅ | ✅ | Modelled as of PRD 5; a slicer nobody edits is still passed through untouched |
| Threaded comments | ✅ | ✅ | ✅ | Modelled as of spec 09 |
| Drawings in `mc:AlternateContent` (3D models) | ✅ | ✅ | ❌ | Wrapper, both branches and the model part kept; the fallback picture is an `IXLPicture` (#787) |
| Picture styling (rotation, border, shadow, crop, recolour, effects) | ✅ | ✅ | ✅ | **Lost on every save before spec 17 (#843)**; patched in place now, see below |
| Shapes and text boxes (`xdr:sp`) | ✅ | ✅ | ✅ | Modelled as of spec 15 (`ws.Shapes`); a shape nobody edits is passed through untouched, see below |
| Connectors, grouped shapes, custom geometry | ✅ | ✅ | ❌ | Kept as the file has them; a connector keeps the ids it names |

### Chartsheets are preserved, not dropped

Spec 09 recorded that chartsheets "land in `XLWorkbook.UnsupportedSheet` and are **dropped on
save**". That is not what happens. `WorkbookPartWriter.GenerateContent` reorders the sheets it does
model *around* the unsupported ones rather than rewriting the `<sheets>` list from scratch:

```csharp
var totalSheets = sheetElements.Count() + xlWorkbook.UnsupportedSheets.Count;
```

so the `<sheet name="Chart" sheetId="3" r:id="rId3"/>` entry stays, the `xl/chartsheets/sheet1.xml`
part is never touched, and the file reopens intact in Excel and in XLibur.

The real limitation is narrower and worth stating plainly: chartsheets are **preserved but not
manipulable**. They are not `IXLWorksheet`, so `wb.Worksheets` does not include them and there is no
API to read or change one. Preservation only breaks if the sheet order is changed such that the
reorder logic mismatches, which is a separate concern from dropping content.

**Do / can't-do conclusion for chartsheet pass-through: already done, no work required.** Adding a
real chartsheet model would be a feature, not a fidelity fix.

### Form controls and ActiveX keep their anchors

Worth calling out because the worksheet part *is* regenerated from the model on every save, so this
one is not free in the way an untouched part is. `WorksheetPartWriter` carries the `<controls>`
element through verbatim, including the `mc:AlternateContent` wrapper and the `<anchor>` offsets
inside `controlPr`. Surviving `activeX1.bin` would be worthless if the sheet stopped referencing it.

### Slicers survive, and there are four separate reasons they could not have

This one was an open question until an Excel-authored fixture existed to settle it
(`Resource/TryToLoad/SlicersOnPivotAndTable.xlsx`: a table with a slicer on one sheet, a pivot table
with a second slicer on another). It is worth listing what had to hold, because "the parts are
untouched" only covers the first of four:

- **The parts.** `xl/slicers/slicer*.xml` and `xl/slicerCaches/slicerCache*.xml` are never opened, so
  they come through byte for byte — including the pivot slicer's caption, its `SlicerStyleDark3`
  style and its single selected item, none of which XLibur models.
- **The worksheet references.** The worksheet part *is* rebuilt on every save, and a slicer is
  referenced from `<extLst>`. Excel uses a different extension URI for a table slicer
  (`{3A4CF648-…}`) than for a pivot slicer (`{A8765BA9-…}`); both survive, because
  `ConditionalFormattingWriter` and friends only add and remove their own URIs instead of rewriting
  the list.
- **The workbook references.** Slicer caches are registered in `xl/workbook.xml`'s `<extLst>` in two
  places — `x14:slicerCaches` for the pivot slicer, `x15:slicerCaches` for the table slicer. Both
  survive, as do the `slicerCache` relationships they point at.
- **The defined names.** Excel emits a `#N/A` defined name per slicer cache (`Slicer_Region`,
  `Slicer_Region1`). These were the most exposed piece of the arrangement, since XLibur models
  defined names and rewrites the whole block. They come through intact.

The saved package also produces zero `OpenXmlValidator` errors, the same count as Excel's original.

#### Slicers are modelled now, and the pass-through still holds

PRD 5 gave slicers a model — `IXLWorksheet.Slicers`, `IXLPivotTable.Slicers`, creation, editing and
a cascade on pivot-table deletion — which turns the first of the four mechanisms above from a
property of the code into something the code has to keep on purpose.

It is kept the same way spec 10 keeps chart XML. **A slicer is never regenerated.** The reader takes
the parts apart through an `OpenXmlPartReader`, which streams a part and hands back a *detached*
tree, so `part.RootElement` is never materialised and the SDK has nothing to write back. Reaching a
slicer through `SlicersPart.Slicers` instead would attach a DOM the SDK re-serialises on save — the
same trap `WorksheetPartWriter` records for `worksheetPart.Worksheet` — and every attribute listed
above would be replaced by the SDK's own rendering of it.

Only two things open a slicer part, and both are gated on the caller having actually assigned
something: `SlicerPatcher` for a property, and `SlicerAnchorXml.Move` for a position. Reading every
property of every slicer changes nothing.

`SlicerReadModelTests.Reading_a_slicer_leaves_its_part_byte_for_byte_identical` and
`SlicerWriteTests.Editing_one_slicer_leaves_the_other_slicers_part_untouched` are the byte-level
gates on that, and `SlicerPositionTests.Moving_a_slicer_does_not_touch_its_slicer_part` proves the
two halves are gated separately.

One thing that does change is unrelated to slicers: `<pivotCache cacheId>` is renumbered on save
(`3` → `0`). The slicer cache binds to the pivot cache through `pivotCacheId` in
`pivotCacheDefinition1.xml`, not through this attribute, so the link is not affected.

### Picture styling was lost on every save, and is kept now

Before spec 17 (#843) the table above would have said ❌ for picture styling, and the mechanism
section explains why it was the exception: preservation covers what XLibur does not rewrite, and
XLibur rewrote every picture. Each save rebuilt each picture's anchor with a bare `spPr`
(`a:xfrm` plus `a:prstGeom`) and a bare `blipFill` (`a:blip` plus `a:stretch`), so a rotation, a
flip, a border, a shadow, a crop, a recolour, a transparency or a brightness adjustment Excel had
written was gone after the first save, silently. Unmodelled anchor content went with it.

Now a loaded picture is written back into the anchor it was loaded from, and only what changed is
written: its name, its image link, its position or size, and the styling properties assigned
through `IXLPicture`. A sheet whose pictures nobody added, edited, deleted or grouped is not touched
at all, so its drawing part passes through byte-identical, and an image part is fed only when the
image's bytes changed. Changing `Placement` moves the picture into the new form of anchor with
everything it holds. Drawing ids are no longer renumbered on save.

The styling is modelled as well: border, fill, rotation and flips, transparency, the recolour
presets, brightness and contrast, crop and one outer shadow. Glow, soft edges, 3-D, artistic
effects, inner and perspective shadows and other recolours are read as nothing (a custom recolour
reads `XLPictureRecolor.Custom`) and kept as the file has them. `PictureFidelityTests` and
`PictureStylingRoundTripTests` cover it, on a fixture Excel styled over COM.

### Shapes are modelled, and patched in place

Before spec 15 a shape (`xdr:sp`) survived a save only because nothing touched it: the loader
skipped any anchor without an image, and `RemoveEmptyDrawingPart` kept the drawing part alive while it
had children. Shapes are in the model now (`IXLWorksheet.Shapes`), and the same rule holds as for
pictures:

- **A sheet whose shapes nobody added, edited or deleted is not touched.** Its drawing part comes
  through byte-identical.
- **A loaded shape is patched, never regenerated.** The save finds its `xdr:sp` again by drawing id,
  in the package it reopens, and writes only what was assigned, each into the narrowest element that
  holds it: a run's text into its `a:t`, a paragraph's alignment into its `a:pPr`, a line width into
  the existing `a:ln`. A gradient, a shadow, a rotation, 3-D, arrowheads, a hyperlink, adjust handles
  and the anchor's `editAs` stay as the file has them. A fill colour replaces a gradient rather than
  sitting beside it.
- **What is not modelled stays opaque.** A shape inside a group, a shape with a custom geometry, a
  connector and a graphic frame are not loaded and are kept as they are. Drawing ids are never
  renumbered, so a connector keeps naming the shapes it joins.
- **A colour that comes only from the shape's theme style (`xdr:style`) reads as `null`.** Setting
  `FillColor` or `LineColor` writes an explicit colour into `spPr`, which wins over the style.

`ShapeFidelityTests` pins all of this with change sets on a fixture Excel made over COM
(`Other/Shapes/ExcelShapes.xlsx`); `ShapeCreationTests` pins that a new shape is written as Excel
writes one.

### Duplicate drawing ids are repaired

A drawing whose pictures, or whose shapes, share a drawing id failed to load (#859). The load now
gives each later duplicate a fresh id, above every id in the drawing, and the first save writes it
in, as Excel does when it repairs such a file. Nothing else in the drawing changes. A connector that
named the duplicate by id names the first one afterwards. `DuplicateDrawingIdTests` covers it.

### A 3D model keeps its wrapper through a rewritten drawing

Excel writes a 3D model as one anchor holding an `mc:AlternateContent`: the `am3d:model3d` in an
`mc:Choice Requires="am3d"`, and an `xdr:pic` of its render in the `mc:Fallback`. Both branches have
the same drawing id and name, and the render's image part is also the model's `am3d:raster`. The
drawing part is not passed through, because XLibur models pictures and the fallback is one, so the
wrapper survives on purpose rather than by default:

- The save edits the anchor in place. A move or resize writes only the markers, position and extent;
  a rename names both branches; a new image part for the picture takes the raster with it.
- Deleting the picture deletes the anchor and every relationship it alone used: the model part, the
  render, and the drawing part once it is empty. A copy that shares them keeps them.
- A picture is the anchor's own only as its child or a branch of its wrapper. Excel 16.0 puts a
  grouped model's wrapper inside the group (`xdr:grpSp` > `mc:AlternateContent`), and XLibur leaves
  a model it loads that way as the file has it. It leaves a group inside a wrapper alone in the same
  way.
- When XLibur groups a model itself (`Pictures.Group`), it builds the same shape Excel does: the
  whole `mc:AlternateContent` goes into the new `xdr:grpSp`, and both forms, the model's frame and
  its fallback picture, get the model's box in the group. A later move or resize of the grouped
  model writes both forms, and deleting it deletes the wrapper and, once nothing else uses it, the
  model part (#794).

`RoundTripFidelityTests.A_3d_model_inside_alternate_content_survives_a_round_trip` pins the
pass-through for both shapes, on Excel-made fixtures; `PictureAlternateContentTests` covers the edits.

### Comment VML is pruned surgically

`DeleteExistingCommentsShapes` removes only shapes whose `type` matches the comment shapetype:

```csharp
.Where(e => e.Name.LocalName == "shape" &&
            e.Attribute("type")?.Value == "#" + XLConstants.Comment.ShapeTypeId)
```

Form-control shapes in the same `vmlDrawing1.vml` are left alone, and `RemoveEmptyVmlPart` only
deletes the part when nothing at all is left in it.

## Gaps

- **Nothing is preserved for workbooks built from scratch**, by construction.
- **Preservation is not manipulation.** Everything in the table above still marked ❌ is opaque: it
  round-trips, but there is no API to inspect or edit it, and no guarantee it stays consistent if you
  delete the worksheet or pivot table it depends on. Slicers and timelines are the exception, and
  deleting a pivot table now takes both with it rather than leaving them dangling.
- **The hazard is closed, except where a cache is shared.** Deleting a pivot table takes with it the
  slicers and timelines whose cache served *only* that pivot table — the parts, the workbook
  registrations, the `#N/A` defined names and the drawing anchors all go. See
  `XLPivotDependentCascade`. Where a cache still serves another pivot table, the control survives,
  but the deleted table's name stays in that cache's saved part: a loaded cache part is passed
  through byte-for-byte and never regenerated, so it keeps naming a pivot table that is gone.

## Binary workbooks (.xlsb)

XLibur reads an `.xlsb` by converting it to an `.xlsx` in memory, and loads that. The converted package is
the original package of the mechanism above, so what the conversion leaves out is gone from the workbook
and from every file saved from it.

`BinaryWorkbookReadingTests` holds the conversion to the `.xlsx` that Excel saves from the same workbook.

| Content | Read | Notes |
|---|---|---|
| Values, formulas, styles, rich text, tables, filters, defined names | ✅ | |
| Conditional formats, data validations, sparklines | ✅ | Also those Excel keeps as extensions |
| Comments, hyperlinks, protection, page setup, external links | ✅ | |
| Drawings, pictures, charts, themes, VBA projects | ✅ | An `.xlsb` holds these parts as an `.xlsx` does, so they are copied. A workbook with a VBA project saves as `.xlsm` |
| Pivot tables and pivot caches | ❌ | The cells keep their values |
| Slicers, timelines, queries, connections | ❌ | |
| OLE objects and ActiveX controls | ❌ | |
| Custom views, scenarios, data consolidation, cell watches | ❌ | |
| Filters and sorts by the icon sets of Excel 2010 | ❌ | Other filters and sorts are read |
| Commands of macro sheets (Excel 4.0 macros) | ❌ | The formula has `#NAME?` in place of the command |
| Workbook options such as "refresh all" and "update links" | ❌ | |
| The users a protected range names | ❌ | The range and its password are kept |
| The items of a DDE or OLE link | ❌ | The link itself is kept |
| Metadata of cube functions | ❌ | |

Two consequences of the conversion:

- XLibur holds the whole converted package in memory, also for `XLStreamingReader`.
- `LoadOptions.MaxUncompressedSize` limits the parts of the `.xlsb`, and then those of the `.xlsx` it becomes.

XLibur does not write `.xlsb`. `Save` on a workbook loaded from one throws `NotSupportedException`, because it
would put an `.xlsx` under the name of the `.xlsb`. `SaveAs` with an `.xlsx` or `.xlsm` name works, and `Save`
works after it.

## Asking a question can change the answer

A drawing part whose only content is a slicer frame used to come back from a save as the SDK's
serialisation rather than the producer's — self-closing tags gaining a space, `encoding="UTF-8"`
lower-cased, namespace declarations hoisted to the root. Nothing was lost: every element and
attribute survived, which is why no test caught it. They all assert with `Contains`, and `Contains`
cannot see a part that was rewritten rather than passed through.

The cause was one line in `PictureWriter.RemoveEmptyDrawingPart`, which asked whether the drawing
had any children so it could delete a part that would otherwise be saved empty. It asked through
`DrawingsPart.WorksheetDrawing`, and **reading that property attaches the SDK's typed tree to the
part**, after which the SDK writes the tree back over the original bytes on save whether or not
anything changed. The comment already on that line named the hazard and the guard order did not
avoid it: every preceding condition is true precisely for a sheet whose drawing holds only a slicer
or a timeline.

`DrawingPartProbe.HasAnyChild` answers the same question by streaming the part through an
`OpenXmlPartReader`, which leaves the root unmaterialised — the technique `SlicerReader` uses. It
falls back to the attached tree when one already exists, because by then the bytes on disk are stale
and there is no fidelity left to protect: `PictureWriter` may have just deleted the drawing's last
picture out of that tree, and answering from the stream would leave an emptied part in the package.

Both directions are pinned by tests, because each is invisible to the other's.

## Line breaks in text load back as line feeds

A save writes each line break in a cell's text as a literal line break, and an XML reader reads a
literal CR, LF or CRLF as one LF. So a CR, an LF or a CRLF in the text of a cell, plain or rich,
loads back as one LF, on every platform. This is deliberate: Excel stores a line break in a cell as
LF, and `AddNewLine` adds `Environment.NewLine`, which a save would otherwise write as CRLF on
Windows and LF elsewhere. Text with a CR that is not part of a line break is the one case that
changes; read from a file that escapes it (`&#13;` or `_x000D_`), a CR loads as itself.

Before #1091 the runs of rich text did not follow this rule. Each LF in a run became
`Environment.NewLine`, so on Windows a run came back one character longer per line break than plain
text with the same characters. `CellLoadFidelityTests` pins both forms.

## Threaded comments

As of spec 09 threaded comments are modelled rather than preserved, so they are the exception to
this document. See `src/XLibur/Excel/Comments/Threaded/`. The one piece still handled by preservation is
`<mentions>`, whose raw XML is round-tripped on unmodified comments and dropped when the comment's
text changes, because a mention's `startIndex`/`length` index into the text it was written against.
