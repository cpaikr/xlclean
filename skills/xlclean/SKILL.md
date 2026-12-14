---
name: xlclean
disable-model-invocation: true
description: "Clean .xlsx, .xlsm, and .xlsb workbooks into new files with the xlclean CLI, leaving the originals untouched: replace formulas with their last saved values; remove unused cell styles and formats and merge identical formats (Excel's 'Too many different cell formats', thousands of copied styles); keep only named sheets, or one cell range of a sheet, for sharing, freezing the formulas that read what was removed; or run a named profile of these steps from rules the workbook holds in its _xlclean sheet. Excludes recalculating formulas, editing or reading cell contents, and .xls or CSV files. Explicit invocation only."
---

# xlclean

Turn a request to "paste values", "remove formulas", "값으로 변환", "clean up
styles", "too many different cell formats", "share only these sheets"
(공유용 시트 추출), or "run the client profile" (프로필 실행) into one CLI
run and a verified report of what was written. The tool copies each workbook,
changes the copy, checks it against the source, and publishes it under a new
name. Requires a shell that can run the executable; it needs no network and no
Excel installation.

## Start with the available executable

Reuse a successful check from this execution context. Otherwise run
`xlclean --version` once; recheck after an executable or environment change,
or a failure to start.

- If the command is missing, cannot start, or setup or an upgrade is
  requested, read [installation](references/installation.md). A failed run is
  not an installation failure.
- An installed `excel-formula-remover` is the 3.x release of this tool. Treat
  `xlclean` as missing and follow [installation](references/installation.md);
  do not adapt to the 3.x command line.
- Otherwise run `xlclean --help` and `xlclean <command> --help` for exact
  options and the result schema. Help is the syntax authority for the
  installed version.

## Choose the command

| Request | Command |
| --- | --- |
| Values instead of formulas, paste-as-values, freeze results | `values` |
| Unused or duplicate styles, too many cell formats, slow or bloated formatting | `styles` |
| Both | `values`, then `styles` on the `values` output |
| A copy with only some sheets, formulas among them kept | `extract` |
| Only some sheets, all as values | `extract`, then `values` on the `extract` output |
| Only one block of a sheet (a report area, a print range) | `extract --range <sheet>!<area>` |
| A named profile, or "by the rules in the file" (`_xlclean` sheet) | `run --profile <name>` |
| Which profiles a workbook has, or whether its rules are valid | `profiles` |

## Constraints that change the answer

- **`values` and `extract` never calculate.** They can only keep the value
  stored in the file. A workbook written by a library such as openpyxl, or
  never opened in Excel after its formulas changed, has no stored values and
  fails with `missing-cached-value` (under `extract`, only when a formula it
  must freeze lacks one). Do not work around this by inventing values. A
  recalculation by another engine, such as LibreOffice, can differ from
  Excel: offer it only as a named alternative, never as the default.
- **Stored values can be stale.** A warning about manual calculation means
  the saved values may not match the formulas. Pass that warning on; the
  conversion still succeeded, but only a recalculate-and-save in Excel makes
  the values current.
- **`styles` changes no cell's appearance.** It keeps built-in styles, styles
  a table names, styles cells use (even when two look alike under different
  names), and every number format, font, fill, border, and conditional
  format. Do not promise it removes those, or that it fixes slowness with
  other causes (excess used range, volatile formulas).
- **`extract` freezes rather than guesses.** A kept formula that reads a
  removed sheet, another workbook, a removed name, or calls `INDIRECT` or a
  similar sheet-dependent function becomes its saved value; formulas among
  kept sheets stay. Sheet names match whole, case ignored; every workbook of
  the run must have every named sheet; write a name starting with `-` as
  `--sheet=<name>`. Once an array formula freezes, every spill reference
  (`A1#`) freezes too. It removes the VBA project unless `--keep-vba` is
  passed; pass it only when the request says the copy must keep its macros,
  and say that the kept code was not checked. Shapes, controls, and a custom
  ribbon that call macros stay but do nothing without the project. Cell
  formulas that call functions Excel does not define (VBA or add-in
  functions) freeze to their saved values when the project is removed. It
  does not remove custom XML, rich data, document properties, printer
  settings, unused styles, or pivot caches of external data, OLAP cubes,
  consolidations, or scenarios, so do not promise a copy free of every trace
  of the removed sheets.
- **`--range` deletes the rest of the sheet and freezes more.** Use it when
  the request names cells or a block, not a whole sheet; one rectangle per
  sheet, written `Sheet!A1:F200`, `Sheet!A:C`, or `Sheet!1:10` without `$`.
  Kept cells stay at their addresses (nothing moves to `A1`). Any formula
  that may read a deleted cell becomes its saved value, including whole-column
  references the range does not fully cover and, on every kept sheet while a
  range is set, every call to `OFFSET`, `SUMIF`, `AVERAGEIF`, `LOOKUP`,
  `CELL`, `ABSREF`, `ACTIVE.CELL`, or `SELECTION`, whose reads are not all
  written in their arguments. Names that read outside, call those functions,
  hold relative references to a limited sheet, or hold references without a
  sheet (`A1`, `!A1`) are deleted. Merged cells, hyperlinks, conditional
  formats, and validations wholly outside the range are dropped; one that
  crosses the edge fails the file. Tables, pivot tables, charts, pictures,
  comments, and controls that lie outside or cross the range are not
  removed: the file fails instead. Do not widen the range on your own;
  widening changes what is shared.
- **`run` follows the workbook's own rules.** Each workbook holds them in a
  sheet named `_xlclean` (possibly hidden), so one run can treat every workbook
  differently. Use it only when the request names a profile or the rules in
  the file; do not choose a profile for the user, and do not add options of
  your own, since `run` takes none. When the profile name is not given, run
  `profiles`, show what each profile does, and ask. Every profile removes the
  `_xlclean` sheet and, unless a `keep-vba` row keeps it, the VBA project, even
  a profile that only lists `values`; the limits of `extract` therefore apply
  to every profile. The tool never writes the sheet. To help someone write
  one, give them the rows from `xlclean run --help` to type in Excel, then
  check the file with `profiles`. Releases up to 4.4.0 have neither command.
  Check `run --help` for `--keep-metadata`. When available, profile runs
  remove document metadata by default. Use the flag only when asked to
  preserve it. Check `changes.removedMetadata` for the categories removed.
- **The other commands ignore the rules.** `values`, `styles`, and `extract` do
  not read `_xlclean`, and warn when their output still contains it. Pass that
  warning on, since the sheet tells a reader what was removed for whom.
- **Nothing is overwritten.** Sources stay unchanged and outputs never replace
  an existing file, so the output name is not predictable. Read each `output`
  path from the result.
- **`values` scope is the user's choice.** `--start-row` keeps formulas above
  that row (for example a formula header block); `--exclude` keeps whole
  sheets whose name contains the text, case-insensitively. Use them only when
  the request asks to keep something; the default converts every formula.
  `styles` has no scope options.
- **Supported formats** are `.xlsx`, `.xlsm`, and `.xlsb`. For `.xls`, CSV, or
  an encrypted workbook, say it is unsupported instead of converting through
  another tool unasked.

## Run and interpret

Pass every workbook of the request in one invocation with an explicit
`--output` directory (`profiles` takes none); quote paths. Capture the exit
status and stdout. Stdout is one JSON document; stderr stays empty.

| Exit | Meaning | Next step |
| --- | --- | --- |
| 0 | Every workbook succeeded | Report outputs, changes, and warnings |
| 1 | At least one workbook failed, or a top-level `error` | Keep the `converted` files; read [recovery](references/recovery.md) for each `failure.kind` |
| 2 | Invalid command line | Fix the invocation from `error.message` and `--help` |
| 130 | Canceled | `files` holds only workbooks finished before cancellation; the rest were not attempted |

Read each file's `changes` before reporting success:

- `values`: `removedFormulas: 0` means nothing was converted. Check whether
  the workbook had formulas in scope, or whether `--start-row` or `--exclude`
  removed them all from scope.
- `styles`: equal `before` and `after` counts with `mergedCellFormats: 0`
  mean no visible reduction; report that rather than a cleanup.
- `extract`: `keptSheets` and `removedSheets` are names in workbook order;
  `frozenFormulas` counts formulas now holding saved values, and
  `removedDefinedNames` and `removedExternalLinks` what went with the
  removed sheets; `removedVbaProject` is true when the source's VBA project
  was removed. Warnings count formulas frozen for `INDIRECT` or for calling
  functions of the removed project, such formulas left in conditional
  formats or validations, hyperlinks to removed sheets that now lead nowhere,
  hyperlinks to cells a `--range` deleted (a separate warning: "point to
  cells outside the kept ranges"), and shapes or controls whose macros went
  with the project; they
  also flag a removed project, a custom ribbon whose macro buttons no longer
  work, and a project kept with `--keep-vba` that was not checked.
  With `--range`, `keptRanges` lists each limited sheet and its range as
  stored (`A:C` reads `A1:C1048576`) and `removedCells` counts the cells
  deleted; both are `[]` and `0` without a range. A higher `frozenFormulas`
  than a whole-sheet run is expected: those formulas may read deleted cells.
  With a range, an `INDIRECT` warning about conditional formats or
  validations also means those formulas may read a deleted cell: tell the
  user to check them, since the tool cannot.
- `run`: `profile`, then `extract`, `values`, and `styles`, each as above, or
  `null` for a step the profile does not run. The counts of `values` and
  `styles` cover what `extract` left, so formulas it froze are only in
  `frozenFormulas`.
- `profiles` writes no file: a readable workbook has `status` `valid`, `output`
  and `changes` are `null`, and `profiles` lists each profile's steps and
  options. Empty `sheets` and `ranges` mean every sheet except `_xlclean`.

## Finish the task

Report, per workbook: the `output` path, what changed (formulas removed, or
cell styles and formats before and after with merges), any warnings verbatim,
and for failures the `failure.kind` with the recovery the user must perform.
For `values`, state sheets left untouched by `--exclude` and rows left
untouched by `--start-row` when they were used, and do not let a zero exit
status stand for current values when a staleness warning was returned. For
`styles`, pass on a macro warning: a macro that applies a removed style by
name will no longer find it. For `extract`, name the kept and removed sheets
and the frozen-formula count, and say that frozen values are only as current
as the last save. With `--range`, name each kept range and the deleted-cell
count, and say the cells kept their addresses. For `run`, name the profile and
the steps it ran, and report each step the same way.
