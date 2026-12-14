# Excel-saved test fixtures

These workbooks were saved by desktop Excel 16 so tests run against the exact
records Excel writes, not records the tests construct.

- `ExcelStyles.xlsb` (2026-11-26): five unused custom styles (`Junk 1` to
  `Junk 5`), a used custom style, the built-in `Good` style, direct fonts,
  fills, and a custom number format on numbers, text, booleans, errors,
  formulas, and a blank cell, a formatted row (3), a formatted column (J), and
  a table.
- `ExcelTableStyles.xlsb` (2026-11-26): a table whose header row and second
  column have cell styles (`Head style`, `Body style`), which the table records
  name.
- `ExtractMain.xlsb` (2026-12-14), for sheet extraction: sheets `Data`,
  `Summary`, `Calc`, `Middle` (hidden), and `Last`. `Summary` reads the others
  through 3-D references and spans, workbook and sheet-local defined names
  (including `Data!LocalOnData`, which Excel writes as a PtgNameX), structured
  references to `DataTable` (on `Data`) and `CalcTable` (on `Calc`),
  `INDIRECT`, `SHEETS`, and `XLOOKUP`; it has CSE and dynamic-array ranges,
  shared-formula blocks (`I2:I12` call `INDIRECT`, `M2:M12` do not), hyperlinks
  to `Data` and `Calc`, and a conditional format and a list validation that
  read `Calc`. `Calc` has a what-if data table, a chart, a calculated table
  column that reads `Data`, and a pivot table whose cache reads `Calc`; `Data`
  has a second pivot table on its own cache.
- `ExtractLocations.xlsb` (2026-12-14): conditional formats, data validations,
  color scales, data bars, icon sets, and sparklines that read the same sheet,
  another kept sheet, or `Gone`, in both the BIFF12 records and their
  Excel 2010 (FRT) forms, and a conditional format that calls `INDIRECT`.
- `ExtractExternal.xlsb` (2026-12-14): `Keep` reads `[Source.xlsx]Sheet1`,
  `Gone`, itself, and a defined name; `ExtName` reads the other workbook.
- `ExtractFormulas.xlsb` (2026-12-14): sheets `Gone1`, `K`, `Mid`, `K2`,
  `Gone2`, and `S`. `K` pins token lengths with formulas that read `K2` through
  `CHOOSE`, `IF`, `IFERROR`, `SUM`, array constants, `INDEX(...):ref`, a union,
  an intersection, and `K2`'s sheet-local name `Loc`; it also uses names that
  call `GET.DOCUMENT`, `NAMES`, and `GET.DEF`, a 3-D span over `Mid`, a CSE
  range, a dynamic array, and `Gone1`'s own `Loc`. `S` has two shared-formula
  blocks, `B1:B10` (`=AGone+E1`, reads `Gone1`) and `C1:C10` (`=ZKeep+E1*10`,
  reads `K2`). It was built as `.xlsm` with the shared blocks written into the
  sheet XML, then recalculated and saved as `.xlsb` by Excel.
- `ExtractSpill.xlsb` (2026-12-14): sheets `Gone` and `Keep`. `Keep!A1:A3`
  is a dynamic array of `=Gone!A1:A3`, `E1:E3` one of `=SEQUENCE(3)`; `C1`
  (`=SUM(A1#)`), `F1` (`=SUM(E1#)`), `G1` (`=ROWS(Keep!E1#)`), and the
  workbook name `SpillName` (`=Keep!$E$1#`, used by `H1`) hold the spill
  operator as Excel writes it: `PtgName` to the hidden `_xlfn.ANCHORARRAY`.
- `ExtractMacroCallers.xlsm` and `ExtractMacroCallers.xlsb` (2026-12-14):
  sheets `Keep`, `Gone`, and `Keep2`, saved from one Excel-built workbook.
  `Keep` has a form button and a rectangle with assigned macros, a rectangle
  and a check box without, and formulas that read `Gone` and `Keep2`; `Gone`
  has a rectangle with a macro. The macros do not exist and Excel wrote no VBA
  project; tests add a synthetic one. Excel writes the button's macro in VML
  `x:FmlaMacro` and leaves the paired DrawingML shape's `macro` empty, in both
  formats.
- `ExtractUserFunctions.xlsm` and `ExtractUserFunctions.xlsb` (2026-12-14):
  sheets `Keep`, `Gone`, and `Keep2`, saved from one Excel-built workbook.
  `Keep!A1:A10` hold `=MyFunc(1)`, `=1+MyFunc(2,3)`, `=UdfName` (a workbook
  name defined as `=MyFunc(5)`), `XLOOKUP`, `SUM`, `CONVERT`, and `LET`
  calls, `=Gone!A1+1`, `=Keep2!A1*2`, and `=IFERROR(OtherFunc(1),7)`;
  `A11` is `=LET(x,1,MyFunc(x))` and `A12` `=SUM(B3#)+MyFunc(1)`, where `B3`
  spills `=SEQUENCE(2)`. `B1` has three conditional formats, two of which
  call `MyFunc`, one through `UdfName`. No function `MyFunc` or `OtherFunc`
  exists, so their cells cache `#NAME?`, and Excel wrote no VBA project;
  tests add a synthetic one.
- `ExtractRange.xlsx` and `ExtractRange.xlsb` (2026-12-14), for
  `extract --range`: saved from one Excel-built workbook, first as `.xlsx`,
  then reopened and saved as `.xlsb`. `Data` holds values in `A1:G14` and
  formulas that read inside and outside `B2:F12` directly, through whole
  columns and rows, `OFFSET`, `INDEX(...):ref`, defined names (fixed,
  relative, whole-column, `OFFSET`, and the print area), 3-D spans, a removed
  sheet, CSE arrays (`B10:C11`, `E10:G10`), dynamic arrays (`D11`, `F11`), and
  a spill reference (`B12`). Excel shares `B7:D7`, `B8:F8`, and `E9:G9` in
  `.xlsx` but writes them cell by cell in `.xlsb`. `Other` reads `Data`. `What`
  has a one-input data table (`B3:C6`, column input `B2`) and a two-input one
  (`E3:G5`). `Shared` holds runs of ten or more cells, which Excel writes as
  BrtShrFmla: `B1:B14`, `C2:C11`, `D2:D11`, `E2:E11`, `F5:F16`, and `G3:G12`.
- `ExtractRangeContent.xlsx` and `ExtractRangeContent.xlsb` (2026-12-14),
  saved the same way: one sheet per kind of positioned content, each with
  values in `A1:F8` and its item at `C3:D4` (and a second at `A7:B8` where the
  kind is filtered): `Merge`, `Link` (two web links and a link to `Other`),
  `Cf` (an expression rule and a data bar, so BIFF12 and Excel 2010 records),
  `Dv` (a whole-number and a list validation, and an Excel 2010 list at `E2`
  that reads `Other`), `Table`, `Filter` (an auto filter with a sort), `Note`,
  `Chart` (a two-cell anchor over `C3:E5`), `Spark`, `Watch` (a cell watch),
  `Scenario`, and `Pivot` (at `C3:D6`, its cache reading `Other!J1:K3`).
- `Profiles.xlsx` and `Profiles.xlsb` (2026-12-14), for `run` and `profiles`:
  saved from one Excel-built workbook with sheets `Summary`, `Data`,
  `TF Check`, and a very hidden `_xlclean`. The rules are rows 3 to 12, with
  row 7 blank: profiles `Client`, `internal`, `plain`, `macros`, and `스타일`.
  `B1` and `D8` are numbers, `A10` is rich text, column E holds notes, and `F3`
  a formula, which the reader must ignore. `Summary!B1` sums `Data!A1:A5` (the
  `Client` profile keeps `A1:B3`), `B3` reads `_xlclean`, and `B2` and `B4` do
  neither. Three custom styles are unused and one is used.

The kept-range code for `.xlsb` (`XlsbKeptRange`) reads these record layouts
as the two range fixtures show Excel 16 writing them: BrtRowHdr column spans
(count at offset 13), BrtWsDim, BrtRwDescent in a BrtACBegin group before its
row, BrtCellMeta and BrtValueMeta before their cell, BrtShrFmla and BrtArrFmla
after their anchor, BrtTable after the cell left of its first result cell
(flags 0x10 for a column-input table, 0x03 for a two-input one), merged cells,
BrtHLink, both forms of conditional formats and validations with one rectangle
each and their list counts (BrtBeginDVals at 14, BrtBeginDVals14 at 18), the
uid group Excel writes before each hyperlink and validation, auto filter and
sort-state ranges, sparkline cells, BrtBeginList, BrtBeginSXLocation,
BrtBeginComment, a pivot cache's source range, PtgRefN offsets in shared
formulas (a 20-bit row offset, -1 written as 0x000FFFFF, and a 14-bit column
offset), and a defined name's PtgRef3d written relative to A1. Probe
workbooks, not committed, showed a row-input data table's flags (0x11) and
the 3-D tokens of Excel 2010 conditional formats and validations as offsets
from the top-left cell of their first rectangle. Read from [MS-XLSB] alone:
the page-field rows and columns of BrtBeginSXLocation (zero in the fixture),
BrtDValList, a bare BrtUid, lists of several rectangles, PtgAreaN, and
PtgRef3d and PtgArea3d in shared formulas, whose relative coordinates are
judged both as offsets and as written.

Before committing, `docProps/core.xml` was replaced (author fields and dates)
and the save-folder record group (`BrtAbsPath15` in `workbook.bin`, or
`x15ac:absPath` in `workbook.xml`) was removed. In the extraction fixtures the
pivot caches' "refreshed by" user name, and in the range fixtures every
author and scenario user name, was overwritten with a placeholder of
the same length, and the absolute path of
`Source.xlsx` in the external link's relationships was replaced. Every other
part's content is what Excel saved; the edited zip entries carry new
timestamps.
