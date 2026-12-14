# xlclean extract: keep one range of a sheet

Status: designed and built 2026-12-14 for `.xlsx`, `.xlsm`, `.xlsb`, and the
CLI; released in 4.4.0. [PLAN.md](../PLAN.md) owns current state; this document
owns the design. [As built](#as-built) records where the implementation is
stricter than or differs from it. It extends
[extract.md](extract.md), whose rules apply unchanged unless stated here.

## Goal

Let `extract` keep one rectangle of a kept sheet instead of the whole sheet.
The cells outside the rectangle are deleted, and a kept formula that may read
a deleted cell becomes its last saved value.

The picture is Excel's own: cut everything outside the range to another
workbook, then break the links. The tool differs from doing that by hand in
three places:

- **Partial overlaps freeze.** Excel leaves `SUM(A:A)` pointing at the same
  sheet when only some of its cells are cut, so the number changes without a
  sign. The tool freezes such a formula.
- **Links outside the cells are not left broken.** Charts, conditional
  formats, and validations that read the outside fail the file; a defined
  name that reads it is deleted.
- **Nothing moves.** The kept cells stay at their addresses and no reference
  is rewritten. The outside is emptied in place.

The safety contract is the one `extract` already has: the source is never
modified, an output is never overwritten, a result that cannot be proven
fails the file with no output, and formulas are not calculated.

## Decisions

Made by the owner on 2026-12-14.

| Topic | Decision |
| --- | --- |
| Addresses | Kept cells keep their addresses. Nothing shifts to `A1`. |
| Shape | One rectangle per sheet. Several rectangles per sheet are not planned. |
| Objects outside the range | A table, pivot table, chart, picture, shape, comment, or control that is not fully inside the range fails the file. Removing them per kind can follow. |
| Whole columns and rows | A reference such as `A:A` to a limited sheet freezes unless the range itself covers that whole extent. |
| Formats | `.xlsx`, `.xlsm`, and `.xlsb` in the same release. |
| Scope | Core and CLI. The GUI follows with the rest of `extract`. |

## Terms

A **limited sheet** is a kept sheet with a range. Its **kept range** is the
rectangle; a kept sheet without a range keeps every cell, as before. A
reference is **inside** when every cell it covers on a limited sheet is in
that sheet's kept range. A reference to a kept sheet that is not limited is
always inside.

## What gets frozen

The eight rules of [extract.md](extract.md#what-gets-frozen) stay. A cell
formula on a kept sheet is also frozen when:

1. a cell, area, column, or row reference it holds is not inside, on its own
   sheet or another kept sheet, including each sheet of a 3-D span;
2. while any kept sheet is limited, it calls a function whose result or reads
   can reach cells outside its arguments, or uses the range operator (`:`)
   with an operand that is not a literal cell, column, or row. The tool does
   not compute what either reads. The functions are `OFFSET`; `SUMIF` and
   `AVERAGEIF`, which resize their last argument to the size of the first
   from its first cell (`SUMIF($B$2:$B$12,">0",$C$10)` reads `C10:C20`);
   `LOOKUP`, whose vector form may do the same; `CELL`, which without a
   reference reads the active cell; and the XLM functions `ABSREF`,
   `ACTIVE.CELL`, and `SELECTION`. `ExcelFunctionNames.ReachingPastArguments`
   holds the list with each Ftab number, for both formats and both verifiers;
3. it uses a defined name that rule 1 or 2 taints.

`INDEX` returns a reference inside its argument, and the union and
intersection operators stay inside their operands, so none of them needs a
rule. The functions of rule 2 are the ones known to reach further.

Multi-cell definitions follow [extract.md](extract.md):

- **Shared formulas** are judged as a group. Each relative coordinate of the
  defining formula is shifted by the smallest and largest offset of the
  group's range, and the hull of the two must be inside. A shift past the
  sheet edge taints the group. A group whose own range is not fully inside
  the kept range freezes its kept cells and loses its definition. While any
  sheet is limited, a group with a kept cell outside its master's range
  freezes whole on every kept sheet, since the hull does not cover that cell.
  Excel never writes one; without a range it changes nothing.
- **Array and dynamic-array formulas** freeze when their range is not fully
  inside the kept range, which then triggers the spill rule. **Data-table
  formulas** freeze when their range or an input cell is not inside.
- **Defined names.** A name is tainted, and so deleted, when its definition
  breaks rule 1 or 2, when it holds a relative reference to a limited sheet
  (the cell it reads depends on where it is used), or when it holds a bare
  `!` reference while any kept sheet is limited. Built-in names follow the
  same rule: a print area or print titles that reach outside are deleted.
- **Structured references** need no rule: a table on a limited sheet is
  fully inside its kept range, or the file fails.

## What is deleted, kept, or fails on a limited sheet

Cells outside the kept range are deleted with their styles, and so are the
rows that lie wholly outside (their height, visibility, and style go with
them). Column definitions, the sheet's views, print setup, protection, and
page breaks stay as they are. The sheet's dimension becomes the extent of the
cells that remain.

| Content | Fully inside | Wholly outside | Crossing the boundary |
| --- | --- | --- | --- |
| Merged cell | Kept | Dropped | Fails |
| Hyperlink | Kept | Dropped, with its relationship | Fails |
| Conditional format, data validation | Kept if its formulas are inside | Dropped | Fails |
| Cell watch | Kept | Dropped | n/a |
| Table, pivot table, auto filter, sort state | Kept | Fails | Fails |
| Drawing anchor, comment, threaded comment, control, OLE object | Kept | Fails | Fails |
| Sparkline group | Kept if its data range is inside | Fails | Fails |
| Scenario | Kept if every input cell is inside | Fails | Fails |

Custom sheet views on a limited sheet fail the file. Ignored-error ranges and
protected ranges hold positions only and stay unchanged.

A location that cannot be frozen fails the file with
`unsupported-workbook-content` when a reference in it is not inside: a
conditional-format or validation formula, a sparkline range, a chart or
chartEx formula, a shape text link, a linked picture, a form-control link,
and a pivot table whose cache source is a range that is not inside. A cache
source given by name is judged by that name, read in the scope of the sheet
beside it. An unused pivot cache of this workbook is dropped, as today.

The formulas of a conditional format or a validation are relative to an
anchor cell of its range list. Which cell Excel uses for a list of several
areas is not confirmed, so the tool shifts each relative coordinate over the
whole list from both candidates (the top-left cell of the first area, and the
top-left cell of the list's bounding box) and requires every result to be
inside.

**Fail closed.** On a limited sheet every child element of the worksheet
(`.xlsx`) and every record type (`.xlsb`) must be one the tool has classified
as carrying no cell position or as handled above. Anything else fails the
file, the way unknown `.xlsb` records already do. A sheet that is not limited
is not affected.

## Formats

### `.xlsx` and `.xlsm`

- **Scanner.** It already recognizes cell, column, and row references; it now
  reports each one as a rectangle with a relative flag per coordinate, its
  sheet prefix or none, and two new flags: calls a function of rule 2, and
  uses a computed range. Reference text it cannot turn into a rectangle makes
  the formula unreadable.
- **Taint model.** It takes the kept range of each sheet and applies the
  rules above. It stays pure and is tested without files.
- **Worksheets.** Pass 1 also judges shared groups by their hull and records
  the cells to delete. Pass 2 drops the outside rows and cells, the dropped
  entries of the table above, and row `spans` hints that no longer hold.
  `.xlsb` must keep a row's BrtColSpan, so a kept row that lost cells gets
  the spans of the cells left, as [MS-XLSB] requires; a row that lost none
  keeps its header byte for byte.
- **Leftover scan.** The same scanner and model run over the kept sheets'
  other parts with the sheet as context, and anchors and comment positions
  are checked against the kept range.

### `.xlsb`

- **Token walker.** It decodes `RgceLoc` and `RgceArea` ([MS-XLSB] 2.5.97)
  with their relative flags, the relative forms `PtgRefN` and `PtgAreaN`
  used in shared formulas, names, conditional formats, and validations, and
  whole-column and whole-row areas. A function of rule 2 is its `Ftab`
  number in a PtgFunc or PtgFuncVar; a `PtgRange` token is a computed range,
  since a literal range is a `PtgArea`.
- **Records.** The record tables gain a third class, position-bearing, with
  the layout of each record the table above handles (cells and rows, merged
  cells, hyperlinks, conditional formats, validations, the dimension, auto
  filter, sort state, and the rest). A record type on a limited sheet that is
  in none of the three classes fails the file.
- **Cells.** Deleted cells and rows drop their records; a sheet whose stream
  changed loses its binary index, as today.

Layouts are confirmed against workbooks saved by desktop Excel, and the
fixtures are checked in.

## Verification before publish

The checks of [extract.md](extract.md#verification-before-publish) stay. For
a limited sheet they change as follows.

- **Cells.** Every source cell inside the kept range is in the output,
  identical or frozen to the same saved value. The output holds no cell and
  no row outside the kept range. The count of source cells missing from the
  output equals the reported `removedCells`. An `.xlsx` sheet keeps exactly
  one `sheetData`, even when no cell is left.
- **References.** Re-read from the output alone: every reference in a cell
  formula, a defined name, and a non-cell location is inside, shared groups
  by their hull, every cell of a shared group is inside its master's range
  while any sheet is limited, and no formula calls a function of rule 2 or
  computes a range.
- **Content.** Every merged cell, hyperlink, conditional format, validation,
  table, pivot table, anchor, and comment of the output is fully inside, and
  every one the source had fully inside is still there.
- **Retention.** The allowed-removal set gains the relationships of dropped
  hyperlinks, and nothing else.

The reference check shares the scanner with the transform, as before. The
cell comparison and the Excel round trip are the independent checks, except
that the `.xlsb` verifier shares the cell-placement and area-parsing code
(`XlsbKeptRange`, `XlsbExtractRecords`) with the transform.

## CLI

```text
xlclean extract --output <dir> [--sheet <name>]... [--range <sheet>!<area>]...
                [--keep-vba] <workbook>...
```

- `--range <sheet>!<area>`: repeatable, no short form. It keeps the sheet and
  limits it to the area. The value splits at its last `!`, so the sheet name
  is written as it is, with no quoting, even when it holds `!` or spaces.
- The area is `A1`, `A1:B2`, `A:C`, or `1:10`, without `$`, in either corner
  order. Anything else is a usage error.
- At least one `--sheet` or `--range` is required. Naming a sheet in both, or
  in two `--range` options, is a usage error.
- `changes` gains `keptRanges`, an array of `{ "sheet", "range" }` for the
  limited sheets in workbook order with the range as `A1:B2`, and
  `removedCells`, the number of cells deleted from kept sheets. Both are
  present on every `extract` result; without a range they are `[]` and `0`.
- No new failure kind. Content that crosses the boundary is
  `unsupported-workbook-content`.

In Core, `SheetExtractionRequest` keeps `SheetNames` as every kept sheet and
gains the ranges as a map from sheet name to area; a range for a name that is
not kept is an argument error.

## Order

1. Rectangles in `FormulaReferences`, the range rules in `ExtractTaintModel`,
   and the area parser, with unit tests.
2. OpenXML scanner coordinates and shared-formula hulls.
3. OpenXML transform and leftover scan.
4. OpenXML verifier.
5. CLI option, JSON `changes`, help, process contract tests.
6. `.xlsb`: token coordinates, position-bearing records, transform, verifier,
   Excel-saved fixtures.
7. Excel desktop round trip of both formats.
8. README, PLAN, and the `skills/xlclean` skill.

## As built

The implementation follows the design with these differences, each read from
the code. All of them freeze or fail more, never less.

- **Data tables** also need the row above and the column left of their
  result cells inside, besides the result range and both input cells: a data
  table whose substituted formulas or values were deleted would recalculate
  from blanks (`DataTableInside` in `OpenXmlKeptRange` and `XlsbKeptRange`).
  `.xlsb` reads the second input only when `fTable2` marks a two-input
  table, since [MS-XLSB] says readers must ignore it otherwise.
- **Drawings**: a `oneCellAnchor` or `absoluteAnchor` fails the file, because
  its extent is in EMUs that depend on column widths and row heights. Only a
  `twoCellAnchor` is placed. A legacy drawing shape without `x:ClientData`
  fails, except a header or footer picture in the part `legacyDrawingHF`
  names (`.xlsx` only; shape ids `LH` to `RF` with an optional `FIRST` or
  `EVEN`, as Excel 16 writes them). In `.xlsb` such a picture still fails.
- **Defined names**: an unqualified reference in a name taints it while any
  sheet is limited, like a bare `!` one, since it reads the sheet the name is
  used on. In `.xlsb` that is a PtgRef or PtgArea without a sheet.
- **Table formula definitions** (calculated-column and totals formulas) are
  judged with an unknown shift: a relative coordinate into a limited sheet
  taints the definition even when the range covers the whole sheet.
- **Computed ranges**: any `:` that does not join two literal corners is a
  computed range, including `Sheet1!A1:Sheet1!B2` and `A1:B2:C3`.
- **Fail closed in `.xlsx`**: worksheet relationships are allowed by type
  (hyperlink, printer settings, image, custom property, control properties,
  control, OLE object, package, and the placed tables, pivot tables,
  comments, threaded comments, drawings, and legacy drawings).
  `mc:AlternateContent` passes only when every branch holds `controls` or
  `oleObjects`, whose anchors must then be inside. A control or OLE object
  without an anchor in any of its forms needs its own legacy drawing shape
  (`_x0000_s` and its `shapeId`) inside; another shape does not place it.
  `smartTags`,
  `webPublishItems`, `dataConsolidate`, and any other unclassified child or
  `extLst` entry fail the file. A row or cell without an `r` attribute fails
  rather than be placed by order, and so does any child of `sheetData` that
  is not a row or any child of a row that is not a cell; the verifier
  rejects them too.
- **Cell watches and scenarios in `.xlsb`** fail as unknown records on every
  sheet, limited or not, so their table rows apply to `.xlsx` only.
- **Fail closed in `.xlsb`**: an auto filter, sort state, conditional format,
  or sparkline group may hold only its own family of records, FRT and
  `BrtACBegin` groups, and uids. Any other record inside one, such as a
  hyperlink, fails the file, since the group is placed by its own records.
- **`.xlsb` coordinates**: a coordinate the walker cannot place is reported
  as an unknown value no kept range contains, so it taints. Where Excel's
  form is not confirmed, a token is judged in both readings, as an offset
  from the formula's cell and as written, and both rectangles must be inside:
  PtgRef3d and PtgArea3d in a shared formula (Excel was seen writing offsets
  only in conditional formats and validations), and a plain PtgRef or PtgArea
  with a relative coordinate in a shared, conditional-format, or validation
  formula.
- **Pivot tables**: the location is widened to cover the page area above the
  body. `.xlsb` takes its rows and columns from `crwPage` and `ccolPage`, as
  [MS-XLSB] places it; `.xlsx` counts page fields, so it allows three columns
  per field, which only fails more. In the classic layout (`gridDropZones`,
  or `fNewDropZones` clear in `.xlsb`) a pivot table without page fields
  still needs the page row two rows above its body.
- **Hyperlinks to deleted cells** of a kept sheet get their own warning
  (`SheetExtractionEngine.HyperlinkOutsideRangeWarningPhrase`, "point to
  cells outside the kept ranges"); the removed-sheet warning counts only
  locations a model of the same request without kept ranges also taints.
- **Shared cells outside the master's range**: `.xlsx` freezes the group and
  checks it as described above. `.xlsb` already froze a PtgExp cell its
  range does not cover, with or without ranges, and its verifier rejects one.
  Freezing that cell alone is enough there: the frozen cell no longer reads
  the group, and the members left are inside the master's range, whose hull
  the reference rules judge.
- **Frozen counts differ between formats** for the same workbook: Excel shares
  a formula over three to five cells in `.xlsx` but writes it cell by cell in
  `.xlsb`, and an `.xlsb` array's other cells are formula records. Kept and
  removed cells, names, and failures agree.

## Limits

- A formula that asks whether another cell holds a formula (`FORMULATEXT`,
  `ISFORMULA`) changes its result when that cell is frozen. This is true of
  `extract` without ranges too and is not handled.
- A hyperlink to a deleted cell of a kept sheet stays and leads to an empty
  cell; a warning gives their count.
- `INDIRECT` or a sheet-set function in a conditional format, a validation,
  or a kept defined name stays with the existing warning, as it does for
  removed sheets. Its target cannot be resolved, so with a range it may read
  a deleted cell.
- Rich-data parts (`xl/richData`, in-cell images) keep the values of deleted
  cells that had rich values, as they do for removed sheets.
- Over-freezing is expected with ranges: whole-column lookups into a limited
  sheet, `OFFSET`-based dynamic names, any `SUMIF` or `LOOKUP` on a kept
  sheet, and formulas filled down past the range all become values or are
  deleted.

## Unverified

- Which cell anchors the relative references of a conditional format or a
  validation with several areas. The rule above is safe under either answer.
- `.xlsb` layouts read from [MS-XLSB] alone, which no Excel-saved fixture
  holds: the page-field counts of BrtBeginSXLocation and the classic-layout
  page row (also not seen in `.xlsx`), BrtDValList in its BrtACBegin group
  before BrtDVal, a bare
  BrtUid, lists of several rectangles, PtgAreaN, and PtgRef3d and PtgArea3d
  in shared formulas. The rest of the position-bearing layouts are confirmed
  by the `ExtractRange` and `ExtractRangeContent` fixtures, and a row-input
  data table's flags and the offsets of Excel 2010 conditional-format and
  validation tokens by probe workbooks that were not committed
  ([fixture notes](../tests/XlClean.Core.Tests/Fixtures/README.md)).
