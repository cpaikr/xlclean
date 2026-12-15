# xlclean extract: keep some sheets, freeze what they read from the rest

Status: built for `.xlsx`, `.xlsm`, and `.xlsb` in Core and CLI and checked
by Excel round trips; released in 4.3.0 (2026-12-14). The GUI is implemented
but unreleased.
[PLAN.md](../PLAN.md) owns current state; this document owns the design.

## Goal

Produce a workbook to share that holds only the sheets the user names. The
output is the original workbook with every other sheet removed, so the kept
sheets keep their styles, theme, widths, print setup, and formulas among
themselves. A formula that reads anything that is no longer there becomes its
last saved value. This is the "keep formulas" way of sharing a partial copy
that the KICPA `excel` skill does through desktop Excel (copy the sheets, then
break links), done without Excel and from the original file instead of a new
one.

The safety contract of the other commands applies unchanged: the source is
never modified, an output is never overwritten, the transform runs on a
per-file temporary copy that is verified and published atomically, and a file
whose result cannot be proven fails with no output. Formulas are not
calculated.

## Decisions

Made by the owner on 2026-12-14.

| Topic | Decision |
| --- | --- |
| Output | One file per input, holding the kept sheets. The removed sheets are not written anywhere. |
| Selection | `--sheet <name>`, repeatable, whole-name match. A name the workbook lacks fails that file. |
| `INDIRECT` | A kept formula that calls `INDIRECT` is frozen, with a warning. |
| Non-cell references to removed sheets | Conditional formats, data validation, charts, pivot tables, and sparklines on a kept sheet that read a removed sheet fail the file with `unsupported-workbook-content`. |
| External links | Broken as well: formulas that read another workbook are frozen and the link parts removed. |
| Formats | `.xlsx`, `.xlsm`, and `.xlsb` in the same release. |
| Scope | Core and CLI. The GUI is implemented but unreleased. Output suffix `_시트추출`. |
| VBA project | Removed by default in `.xlsm` and `.xlsb`, with everything only it reaches (signatures). `--keep-vba` (extract only, no short form) keeps it byte for byte. Extension and workbook content type stay. Code names, XLM sheets, and custom UI are left alone; macro callers on kept sheets are counted in a warning, not stripped. |
| Functions of a removed project | When the project is removed, a kept cell formula that calls a function Excel does not define (a VBA or add-in function) is frozen and counted in a warning, so no number changes when Excel recalculates. Nothing changes under `--keep-vba` or without a project. |

Defaults chosen within that scope:

- **Over-freezing is acceptable, a broken reference is not.** Any formula
  the scanner cannot fully read is frozen. Freezing keeps the saved value, so
  it can lose a formula but never a number.
- **Names match as Excel compares them**: whole name, ordinal ignoring case.
  Kept sheets stay in workbook order, not flag order. A repeated `--sheet`
  value is a usage error.
- **Only worksheets can be kept.** Naming a chart sheet, macro sheet, or
  dialog sheet fails the file (`unsupported-workbook-content`). Not naming
  one removes it like any other sheet.
- **At least one kept sheet must be visible**, or the file fails with
  `invalid-input`; Excel cannot open a workbook with no visible sheet. A
  missing sheet name is `invalid-input` too, and the message lists the names
  not found.
- **Tainted defined names are deleted.** A name is tainted when its
  definition reads a removed sheet, another workbook, or a tainted name, or
  when it is local to a removed sheet. Formulas that use one are frozen
  first.
- **A 3-D range (`First:Last!A1`) is tainted when any sheet in its span is
  removed**, because removing a middle sheet changes the result.
- **Nothing of the removed sheets stays in the parts this tool owns.** The
  shared-string table is compacted to the strings the kept sheets use, pivot
  caches no kept pivot table uses are deleted when their source is a range,
  table, or name of this workbook, external-link parts (with
  their cached values) are deleted, the calculation chain is deleted, and the
  sheet-title list in `docProps/app.xml`, the package thumbnail, and
  workbook web-publish entries are dropped. Not cleaned: custom XML parts,
  rich-data parts, document properties, printer settings, and unused styles
  (`xlclean styles` handles those). The README states this limit. An unused
  cache of external data, an OLAP cube, a consolidation, or a scenario stays
  with its cached records: cube functions such as `CUBEVALUE` use an OLAP
  cache through its connection with no pivot table, and this tool does not
  judge the other source kinds. A consolidation cache
  of a removed sheet therefore keeps that sheet's cached values; the README
  states this limit too.
- **A workbook with a Power Pivot data model fails**
  (`unsupported-workbook-content`); the model holds its own copy of table
  data that this tool cannot trim.
- **Hyperlinks** to a removed sheet are left in place with a warning; they
  are navigation, not data. A hyperlink with a target (another file or a web
  page) has its `location` inside that target, so it is not read as a place
  in this workbook.
- **Slicer and timeline caches** fail the file in this release
  (`unsupported-workbook-content`); they reference pivot caches and tables
  through structures this release does not rewrite.
- **The VBA project goes unless `--keep-vba`.** This tool does not rewrite
  `vbaProject.bin`, so a kept project carries modules for removed sheets and
  code the owner may not mean to share. Removal deletes the workbook's
  `vbaProject` relationship; the generic unreachable-part cleanup then
  deletes the project and its signature parts, with no signature
  relationship types named in code. Shapes, pictures, form controls, and
  ActiveX controls on kept sheets that call macros stay but no longer work,
  and a warning counts them: a non-blank `macro` attribute on a DrawingML
  `xdr`/`cdr` element (outside `mc:Fallback`), a non-blank VML `x:FmlaMacro`,
  and each `control` relationship of a kept sheet. Excel 16 pairs a form
  control's VML shape with a DrawingML shape whose `macro` is empty, so a
  form button counts once (confirmed in `ExtractMacroCallers`). The
  worksheet's `controlPr macro` repeats the VML and is not counted. A custom
  ribbon with a callback attribute (`on*`, `get*`, `loadImage`) gets its own
  warning; an unreadable ribbon part counts as having one. Cell formulas that
  call the project's functions freeze (rule 7 below).
- **Calculation state** follows `values`: when anything was frozen or a
  sheet removed, the calculation chain is deleted and full calculation on
  load is requested. Manual calculation mode warns that saved values may be
  stale.

## What gets frozen

A cell formula on a kept sheet is replaced by its saved value (the whole
cell, as Excel's Break Link does) when it:

1. reads a removed sheet, including a sheet-scoped name on it or a table on
   it (structured reference);
2. reads another workbook;
3. uses a tainted defined name;
4. spans a removed sheet in a 3-D range;
5. calls `INDIRECT` or a function whose result depends on the set of
   sheets (`SHEET`, `SHEETS`, and the XLM functions `GET.WORKBOOK`,
   `GET.CELL`, `EVALUATE`, `TEXTREF`, `GET.DOCUMENT`, `NAMES`, `GET.DEF`),
   directly or through a defined name (counted in a warning; the name itself
   stays);
6. cannot be fully read by the scanner;
7. calls a function Excel does not define (a VBA or add-in function),
   directly or through a defined name, when the VBA project is removed
   (counted in a warning; the name itself stays); or
8. uses the spill operator (`A1#`, stored as `_xlfn.ANCHORARRAY`), directly
   or through a defined name, while an array or dynamic-array formula on a
   kept sheet is frozen.

Multi-cell definitions follow their defining formula. A tainted shared
formula freezes every cell that shares it and the definition goes. A tainted
array or dynamic-array formula loses its definition; the spilled cells are
already values. A data-table formula reads only its own sheet, but when any
formula in the workbook is frozen every data-table formula on a kept sheet is
frozen too: the recalculation on load would otherwise rebuild the table from
a frozen constant. A
tainted table calculated-column or totals-row formula definition is removed
the way `values` removes it, and the totals-row function setting stays.

Rule 8 is blanket, like the data-table rule: a frozen anchor keeps its
spilled values but no longer spills, so a spill reference to it would read
`#REF!` on recalculation, and which anchor a spill reference names is not
tracked. Every frozen array formula counts as a frozen anchor (an
over-approximation for legacy CSE arrays). Pass 1 decides it: when an array
formula freezes, the kept sheets are read again with the rule on. The rule
only adds frozen formulas, so a second read settles it. A tainted name that
uses the operator is deleted like any other. A defined name may start a
reference with a bare `!` (`!$A$1`), meaning the sheet the name is used on;
the scanner accepts that form in definitions only, as a reference with no
sheet.

`INDIRECT` or a sheet-set function inside a conditional format or data
validation cannot be frozen and cannot be resolved; it stays, with a warning
that gives the count.

Rule 7 applies only when the VBA project is removed; the model takes that as
a flag, so `--keep-vba` and workbooks without a project behave as before. A
call to a function Excel does not define is told apart per format:

- **SpreadsheetML** stores every call as text: an identifier followed by `(`.
  It is user-defined unless it carries a future-function prefix (`_xlfn.`,
  which covers `_xlfn._xlws.`, or `_xlws.`) or names a built-in function.
  Calls qualified by a sheet (`Sheet1!F(`) or by this workbook (`[0]!F(`)
  are judged the same way.
  The built-in list (`ExcelFunctionNames`) is the 475 names of the
  [MS-XLSB] 2.5.98.10 Ftab table, every row but 0x00FF, plus `CONVERT`,
  which Excel 16 stores as function 0x01D4 although the table omits it.
  Names compare ordinal ignoring case. `_xludf.` marks a user-defined
  function whose name a later Excel took, so it counts; a call through a
  `_xlpm.` LAMBDA parameter counts too. A built-in missing from the list
  only freezes more, and only when the project is removed.
- **`.xlsb`** stores a built-in function by its Ftab number and every other
  call as a PtgName or PtgNameX to the function's name, then the arguments,
  then PtgFuncVar with tab 0x00FF and one more parameter than the arguments
  (Excel 16: `=MyFunc(1)` is `23 05000000 1E0100 42 02 FF00`, with name 5
  `MyFunc`; Excel adds a `BrtName` for each such function). Which name token
  a call uses is not tracked: the first operand of each call can be found
  only by replaying the operand stack, which needs the parameter count of
  every fixed-arity built-in (PtgFunc), and the Ftab page gives those only
  as grammars. Instead, a formula calls a user-defined function when it has
  more 0x00FF calls than name tokens that resolve, by index, to a
  workbook-level future-function name: `_xlfn.` or `_xlws.` prefix and the
  `BrtName` fFutureFunction bit (bit 17). The premise is that such a name
  appears only as the function of a call. Excel 16 holds to it even for the
  spill operator: `=SUM(B3#)` is `_xlfn.ANCHORARRAY(B3)`, a PtgName, a
  PtgRef, and PtgFuncVar 2 0x00FF. LET and LAMBDA parameters are `_xlpm.`
  names, which Excel also flags fFutureFunction (`BrtName` flags 0x20019,
  against 0x2000B for future functions), so the prefix is what leaves them
  out. `=LET(x,1,MyFunc(x))` and `=SUM(B3#)+MyFunc(1)` in
  `ExtractUserFunctions` both have two calls and one future-function name,
  and freeze. A LAMBDA called in place (`LAMBDA(x,x+1)(2)`) has a call with
  no name of its own and freezes, which only freezes more.

A defined name whose definition calls such a function is kept, and every
formula that uses it freezes, as with `INDIRECT`. These freezes feed the
data-table and spill rules like any other. In conditional formats and data
validations they cannot be frozen; they stay and are counted in a second
warning, since Excel shows an error for them after recalculation.

A formula to freeze that has no saved value fails the file with
`missing-cached-value`, by the same rule `values` uses (shared code).

## What fails the file

On a kept sheet, any of these that is tainted by rules 1 to 4, 6, or 8:
conditional-format formulas (including the x14 extension form), data
validation formulas, sparkline ranges, chart and chartEx formulas in the
sheet's drawings, pivot-chart sources, shape text links, linked pictures
(`a14:cameraTool` ranges and VML `FmlaPict`), form-control links (control
properties and legacy VML), and a pivot table whose cache source is a removed
sheet, another workbook, or a tainted name. A cache source given by name (a
defined name or a table, with or without the sheet of a local name beside
it) is judged by what that name resolves to, with or without `--range`; a
name that resolves to nothing fails too. Also: slicer or timeline caches
anywhere in the workbook; a Power Pivot data model; pivot tables the
workbook owns outside its sheets (a workbook pivot-table relationship or
x15 `pivotTableReference`, [MS-XLSX] CT_PivotTableReference), checked before
the package changes; a designated sheet that
is not a worksheet; in `.xlsb`, pivot caches with calculated fields or
calculated items; and, in `.xlsb`, any record in a kept sheet, the workbook
part, or a kept table part whose type is in neither the formula-bearing table
nor the known formula-free set (see below).

## Formats

### `.xlsx` and `.xlsm`

- **Reference scanner.** A small tokenizer over formula text, not a parser.
  It skips string literals and error literals (`#REF!`), then reports
  sheet prefixes before `!` (plain, quoted with `''` escapes, 3-D ranges,
  and `[n]` or `[Book.xlsx]` external prefixes), identifiers that are not
  cell references (candidates for defined names and table names), and calls
  to `INDIRECT` and the other sheet-set functions. `[0]` is this workbook:
  desktop Excel writes a chart series that uses a workbook-level name as
  `[0]!Name` and one that uses a sheet-level name as `Sheet!Name` (Excel 16,
  2026-12-14), so `[0]!Name` resolves to the workbook-level name only.
  Anything it cannot classify makes the formula "unreadable", which freezes
  it. The scanner has no workbook knowledge; a separate taint function
  applies the model (removed sheets, sheet order, tainted names, tables on
  removed sheets, local names on the current sheet).
- **Pivot-chart sources** (`c:pivotSource/c:name`) are read as
  `[book]sheet!pivot`, not scanned: split at the last `!`, drop the bracket,
  unquote the sheet. A pivot chart shows a pivot table of its own workbook,
  so a named book is this one under the name it was saved with; a non-zero
  index is an external link.
- **Worksheets** are rewritten by streaming, as `values` does. Pass 1 reads
  the sheet to collect tainted shared-formula groups and the shared-string
  indices in use; pass 2 writes the sheet with tainted formulas removed and
  shared-string indices remapped.
- **Leftover scan.** One scanner walks every XML part reachable from a kept
  worksheet over an explicit list of formula-bearing elements and attributes
  (`formula`, `formula1`, `formula2`, `xm:f`, `c:f`, `cx:f`, `textlink`,
  `fmlaLink`, `fmlaRange`, VML `FmlaLink`/`FmlaRange`, and so on) and applies
  the same taint function.
- **Workbook part.** Remove the sheet entries and delete their parts with
  everything only they reach; delete tainted names and renumber
  `localSheetId`; delete `externalReferences` and its parts; drop unused
  pivot caches whose source is this workbook (see Decisions) and
  `webPublishObjects` (`webPublishing` holds only page
  settings and stays); point `activeTab` and `firstSheet` at a kept visible
  sheet; delete the calculation chain and set the calculation properties.

### `.xlsb`

Formulas are token streams (`rgce`, [MS-XLSB] 2.5.97), so no text scanner is
needed, but indices must stay consistent.

- **Token walker.** Walks an `rgce` knowing every token's length and reports
  the sheet references (`ixti` of `PtgRef3d`, `PtgArea3d`, their error forms,
  `PtgNameX`, `PtgList`), name references (`PtgName`), and `INDIRECT` calls
  (`PtgFunc`/`PtgFuncVar`). An unknown token makes the formula unreadable.
- **Sheet references keep their `ixti`.** The `BrtExternSheet` array keeps
  its length and order. An entry for kept sheets gets the new sheet indices;
  an entry that touches a removed sheet or another workbook becomes the
  not-found reference `(self, -1, -1)` ([MS-XLSB] 2.5.173; `-2` means the
  workbook level, not a missing sheet), which is the state Excel itself
  leaves after a sheet is deleted. Nothing refers to those entries once the
  formulas are frozen, and the verifier proves it.
- **Name references are renumbered.** Deleting `BrtName` records shifts the
  one-based index every `PtgName` and `PtgNameX` uses, so every formula in
  the output is rewritten with the new indices. Excel refers to a sheet-local
  name of the same workbook through `PtgNameX` and a workbook-level `Xti`,
  so `PtgNameX` to this workbook is renumbered like `PtgName`. A missed
  formula would point
  at a different name without any error, which is why unknown records fail
  the file: each record type in a kept sheet, the workbook part, and kept
  table parts must be in the formula-bearing table (layout known, `rgce`
  walked) or in the formula-free set built from the [MS-XLSB] record list
  and confirmed against Excel-saved files. Future records are read through
  their common `FRTHeader` ([MS-XLSB] 2.5.61). A formula-free type that the
  specification gives an `FRTHeader` (`BrtCellIgnoreEC14` with a range list;
  `BrtCFRuleExt`, `BrtCalcFeature`, `BrtWorkbookCompatibilityVersion`, and
  `BrtWorkBookPr15` with `FRTBlank`) fails the file when its header flags
  declare references or formulas the code does not walk. Excel writes
  `BrtWorkBookPr15` as one byte, shorter than a header, so a record under four
  bytes has no flags to read.
- **Cells.** A shared or array range belongs to the formula cell its record
  directly follows ([MS-XLSB] 2.5.98.40 `PtgExp`): that anchor need not be
  the first cell of the range for `BrtShrFmla`, and must be for
  `BrtArrFmla`. Excel writes the anchor itself as a `PtgExp` to its own cell.
  A range record that follows no formula cell, or one outside its range, is
  `invalid-workbook`. Pass 1 judges each range by its anchor and the
  shared-string indices in use; a range freezes when its own formula does
  or when its anchor cell freezes or shares another cell's formula. A
  `PtgExp` cell is frozen when its anchor has no range or the range does not
  cover it, so no output range follows a value cell and no kept member lacks
  its range. Pass 2 converts tainted formula records with the existing
  value-record conversion, drops tainted ranges, renumbers names, and remaps
  `BrtCellIsst`. A frozen cell loses its `BrtCellMeta` (the dynamic-array
  flag), also when Excel wrote a `BrtValueMeta` between them, and keeps the
  `BrtValueMeta`. A kept sheet whose stream would come out byte-identical is
  not rewritten and keeps its binary index; any other kept sheet loses it.
- **Workbook part.** Remove `BrtBundleSh` records and the sheet parts,
  rewrite `BrtName` (delete, and remap the local sheet index), rewrite
  `BrtExternSheet`, remove external supporting-book records and parts,
  fix `BrtBookView`, drop the ids of unused pivot caches whose source
  (`BrtBeginPCDSource.iSrcType` 0 with a range or name of this workbook) is
  this workbook, and the web-publish item
  group (`BrtBeginWebPubItems` to `BrtEndWebPubItems`, only empty
  `BrtBeginWebPubItem` pairs allowed inside), set `BrtCalcProp`. A `BrtName`
  with `cce = 0` (a macro name) refers to nothing: it is kept and never
  counted as removed; a cell formula with `cce = 0` stays unreadable.
  `BrtUserBookView` (custom views) fails as unsupported: it names its sheet
  by `iTabID` and each sheet keeps its part of the view in records this tool
  does not rewrite. Web-publish items inside a sheet part fail as unknown
  records.
- Drawings, charts, and `docProps` are XML in `.xlsb` too and reuse the
  OpenXML leftover scan.

Record layouts are confirmed against workbooks saved by desktop Excel before
release, as for the earlier `.xlsb` work, and the fixtures are checked in.

Confirmed against Excel (Excel 16, 2026-12-14, fixtures `ExtractMain`,
`ExtractLocations`, `ExtractExternal`, `ExtractFormulas`): every formula
Excel wrote walks to exactly its `cce` with the [MS-XLSB] 2.5.98.16 token
lengths. Excel writes
`-1`, not `-2`, as the not-found sheet in an `Xti` (`-2` means the workbook
level), and leaves `(self, -1, -1)` entries after deleting a sheet; the
transform writes the same. Excel refers to a sheet-local name of the same
workbook through `PtgNameX` and a workbook-level `Xti`, not `PtgName`, so
`PtgNameX` is renumbered too. Shared-formula members carry a lone `PtgExp`
with the anchor row and the anchor column in `rgcb`, and so does the anchor.
`ExtractFormulas` adds `CHOOSE`, `IF`, `IFERROR`, `SUM` attributes, array
constants, `INDEX(...):ref`, union, intersection, a sheet-local name used
from another sheet, and the `Ftab` ids Excel writes for `GET.DOCUMENT`
(`0x00BC`), `NAMES` (`0x007A`), and `GET.DEF` (`0x0091`). A data validation
without a second formula stores `cce = 0`. Outputs of eight extractions
(including removed external links, removed middle sheets, renumbered local
and workbook names, and kept conditional formats, validations, and
sparklines) opened in Excel without repair, showed the source's saved values
before and after a full recalculation, kept every kept formula's text, and
reopened after Excel re-saved them. The Excel 2010 icon set and color scale
records (`BrtBeginIconSet14`, `BrtBeginColorScale14`, `BrtColor14`,
`BrtCFIcon`) and `BrtListTrFmla` (totals-row formulas) are in the tables
from the specification only; Excel wrote none of them for the fixtures.

Confirmed against Excel later the same day: `BrtBeginPCDField.fLoadFmla`
(calculated field) is bit 8, the low bit of the second byte; Excel writes
`00 01` there for a calculated field and `04 00` (`fSrcField`) for a source
field. Excel writes the spill operator as `PtgName` to a hidden
future-function name `_xlfn.ANCHORARRAY` (its definition `#NAME?`), the
reference, and `PtgFuncVar(2, 0x00FF)`; `ExtractSpill` holds that form.
Excel never wrote `BrtDValList`: a literal list validation is a `PtgStr` in
`BrtDVal`, a list over 255 characters cannot be saved as `.xlsb`, and in
`.xlsx` it becomes `_xlfn._LONGTEXT`. By [MS-XLSB] 2.4.358 the record holds
string constants only, so it is in the formula-free set. A `BrtHLink` to a
place in this workbook has an empty `relId`.

## Verification before publish

The pipeline's reopen check stays. The operation adds, for both formats:

- **Cells.** Stream each kept sheet of the source beside the output. Every
  cell is identical, or was a formula and is now a value cell with the same
  saved value and style (shared strings compared by text, not index).
  Everything else in the sheet is identical apart from removed formula
  definitions.
- **References.** Re-read the output on its own: every formula-bearing
  location resolves to a sheet the output has, no location reads another
  workbook, every 3-D span covers only kept sheets in the source order,
  every name reference resolves to a name with the same text as in the
  source, and no identifier names a table that was removed. No kept cell
  formula calls `INDIRECT` or, when the project was removed, a function
  Excel does not define. In `.xlsb` no walked token uses a not-found
  `BrtExternSheet` entry.
- **Workbook.** The output's sheets are exactly the kept ones, in order, no
  part of a removed sheet remains in the package, and every cache id a kept
  pivot table uses is listed for the cache it uses and for the cache part the
  source listed under that id.
- **Retention, from the source side.** Every source relationship survives
  unless it is in the allowed-removal set: the thumbnail; the workbook's
  relationships to removed sheets, external links, the calculation chain,
  volatile dependencies, and unused caches whose source is this workbook;
  the workbook's VBA project relationship unless `--keep-vba`; and, in
  `.xlsb`, a changed sheet's binary index. Every part survives unless only
  those relationships reached it, so the document properties, and under
  `--keep-vba` the project and its signatures, must survive byte for byte.
  By default no VBA project relationship may remain; a project part left
  behind already fails as unreferenced. The engine also requires the
  verifier's finding to match the reported `removedVbaProject`. Every source
  defined name survives unless it is local to a removed sheet or tainted
  under the source model for this extraction (names compared by name and
  scope sheet).
- **Recalculation hazards.** When a cell lost its formula or a table a
  formula definition, no data table remains; when an array formula lost its
  definition, no kept formula, name, or location uses the spill operator.
  Both are decided from the comparison, not from the transform's report.
- **`.xlsb` structure.** Cell metadata may go only with the frozen formula
  it precedes, past any value metadata between them, which stays. A kept
  formula cell keeps its record type, and a sheet whose stream changed keeps
  no binary index. The output's shared and array ranges are re-read without the
  transform's plan: each range record follows a kept formula cell inside its
  range, and each `PtgExp` cell names such a cell whose range covers it; a
  cell that owns a range names itself. Dropped table formula definitions
  match the reported count, and no web-publish item group remains. The kept
  sheets' XML parts (drawings, VML) are scanned from the output as in
  `.xlsx`.

The reference check shares the scanner with the transform, so a scanner
defect can pass it. The cell comparison and the Excel round trip are the
independent checks.

## CLI

```text
xlclean extract --output <dir> --sheet <name> [--sheet <name>]...
                [--keep-vba] <workbook>...
```

- `-s`, `--sheet <name>`: required, repeatable. Repeating the flag is the
  convention `--exclude` already uses, and a sheet name may contain commas,
  semicolons, and spaces, so a delimited list would need an escaping rule.
- `--keep-vba`: a flag. It takes no value, may appear once, and is a usage
  error on `values` and `styles`.
- Every workbook of the batch must hold every named sheet.
- Output name `Book_시트추출.xlsx`, numbered on collision.
- `changes`: `keptSheets` and `removedSheets` (name arrays in workbook
  order), `frozenFormulas`, `removedDefinedNames`, `removedExternalLinks`,
  `removedTableFormulaDefinitions` (the name `values` uses), a number in
  both formats, and `removedVbaProject`, true when the source had a project
  and the output does not.
- Warnings: manual calculation mode; formulas frozen for `INDIRECT` or a
  sheet-set function (count); such formulas kept outside the cells, in
  conditional formats and validations (count); hyperlinks to removed sheets
  (count); formulas frozen because they call functions from the removed
  VBA project (count), and such formulas kept outside the cells (count);
  the VBA project was removed; shapes or controls on kept sheets
  that no longer run their macros (count); a custom ribbon whose macro
  buttons no longer work; with `--keep-vba` and a removed sheet, the kept
  project was not checked. The phrases are constants on
  `SheetExtractionEngine`.
- No new failure kind. A relationship target the package cannot resolve is
  `invalid-workbook` in both formats.

## Code shape

- `src/XlClean.Core/Extract/`: the request, result, and engine types follow
  `StyleCleanupEngine`; one `IWorkbookOperation` dispatches on format.
- Shared between formats: the sheet-selection and taint model (pure, tested
  without files). Per format: reference scanner or token walker, transform,
  verifier.
- The "formula cell to value cell" conversion and the missing-value rule are
  shared with `values`, extracted from `FormulaRemovalEngine` and
  `XlsbFormulaRemover` rather than copied.
- `Core` and `Cli` stay free of Windows APIs.

## Order

1. Selection and taint model, OpenXML reference scanner, with unit tests.
2. `extract` for `.xlsx`/`.xlsm`: transform, leftover scan, verifier.
3. CLI command, JSON `changes`, help, process contract tests.
4. `.xlsb`: token walker and record tables, transform, verifier, Excel-saved
   fixtures.
5. Excel desktop round trip of both formats; settle the VBA question below.
6. README, PLAN, and the `skills/xlclean` skill.

All six steps are done. The VBA project is removed by default (owner
decision); the question below remains for `--keep-vba` only.

## Open questions

- **A project kept with `--keep-vba`.** It still has a document module per
  removed sheet. Whether Excel opens such a workbook without a repair prompt
  is untested: the test machine does not trust programmatic access to VBA
  projects and blocks ActiveX insertion, and form controls and dialog sheets
  do not make Excel write a project, so no tested workbook had a real one.

## Unverified

Settled by the OpenXML round trip: Excel opens without a repair prompt a
workbook whose active sheet was removed, so that `activeTab` moves to a kept
sheet and no kept sheet has `tabSelected`.

Settled by the VBA removal round trip (2026-12-14): Excel-saved `.xlsm`
and `.xlsb` workbooks with a form button and shape macros and a synthetic
`vbaProject.bin` and signature, extracted by default, opened with no repair
log or "[Repaired]" caption, `HasVBProject` False, the macro assignments
still on the shapes, the source values before and after `CalculateFull`, and
re-saved cleanly. Excel rejects the synthetic project itself, so keep-mode
outputs were not opened. The same held for `ExtractUserFunctions` in both
formats: the six cells that call `MyFunc` or `OtherFunc` (including the LET
and spill cases) and the cell that reads `Gone` held their saved values, and
`XLOOKUP`, `SUM`, `CONVERT`, `LET`, `SEQUENCE`, and the `Keep2` reference
stayed formulas with the source values after `CalculateFull`.

Settled by the `.xlsb` round trip: the `Xti` not-found value is `-1`, and
Excel loads and re-saves a workbook with unused not-found entries without a
repair prompt. Token lengths and the record layouts the fixtures contain are
confirmed (see the `.xlsb` section).

- `.xlsb` layouts no fixture contains: totals-row formulas
  (`BrtListTrFmla`), `BrtSupSame` and `BrtSupAddin` supporting links,
  several external workbooks in one file, and the Excel 2010 icon set and
  color scale records.
- ActiveX controls: counted from a kept sheet's `control` relationships in
  both formats; no Excel-saved file with one was available, so the `.xlsb`
  relationship type is assumed to match `.xlsx`.
- An `.xlsb` whose project was removed keeps its code names
  (`BrtWbProp`, `BrtWsProp`); the round trip's synthetic `.xlsb` source had
  none.
- `.xlsb` macro (XLM) and dialog sheets: they are not worksheets, so naming
  one fails as unsupported content, and removing one is untested.
