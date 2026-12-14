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

Before committing, `docProps/core.xml` was replaced (author fields and dates)
and the save-folder record group (`BrtAbsPath15` in `workbook.bin`, or
`x15ac:absPath` in `workbook.xml`) was removed. In the extraction fixtures the
pivot caches' "refreshed by" user name was overwritten with a placeholder of
the same length, and the absolute path of
`Source.xlsx` in the external link's relationships was replaced. Every other
part's content is what Excel saved; the edited zip entries carry new
timestamps.
