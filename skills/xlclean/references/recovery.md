# Recover from a failed workbook

Each failed entry in `files[]` has `failure.kind` and `failure.message`. A
failed workbook publishes nothing: there is no partial output to clean up, and
other workbooks in the same run are unaffected. Fix the cause, then rerun only
the failed workbooks.

## `missing-cached-value` (values, extract)

A formula in scope has no stored result; for `extract`, a formula it must
freeze has none. Typical causes: the file was
generated or edited by a library (openpyxl, a reporting tool) that writes
formulas without results, or it has never been calculated and saved by Excel.

The fix is outside this tool: the workbook must be opened in Excel,
recalculated, and saved, then converted again. Ask the user to do that, or do
it only if they have already authorized driving Excel. Do not:

- compute the values yourself and write them into the workbook;
- fall back to a different converter and present its values as Excel's.

A headless recalculation by another spreadsheet engine can differ from Excel.
Offer it only as an explicit alternative and name the engine in the report.

If the formulas without results sit only in rows or sheets the user wants
kept as formulas anyway, `--start-row` or `--exclude` can move them out of
scope. That changes what is converted, so confirm it matches the request.
For `extract`, keeping the sheet the formula reads also keeps the formula
when that sheet was the only reason to freeze it, but changes what is
shared. A formula frozen for `INDIRECT`, a sheet-set function, an unreadable
form, or a spill reference to a frozen array still freezes.

## `formula-range-crosses-boundary` (values)

`--start-row` cuts through a multi-cell formula definition that cannot be
split safely: an array formula, a data table, or an Excel table formula range.
Choose a start row that falls before or after that range, or drop
`--start-row` to convert the whole sheet. Use the message to locate the
range. Do not retry the same boundary.

## `invalid-workbook`

The file is not a readable workbook of its extension: corrupted, encrypted or
password-protected, or a different format under a renamed extension.
Confirm the file opens in Excel.
An encrypted workbook must be saved without a password first. Under `styles`,
a file that opens in Excel can also fail this way when its style table does
not resolve, for example a cell that refers to a cell format the file does not
define; report the message rather than editing the file.

## `invalid-input`

The path or extension is not acceptable: the file does not exist, is not
`.xlsx`, `.xlsm`, or `.xlsb`, or was listed twice in one run. Correct the
path. For `.xls` or CSV, report that the format is unsupported.

Under `extract` it also means a named sheet is missing (the message lists
every name not found) or every kept sheet is hidden. Compare the names with
the workbook's sheet list and ask the user which sheets they meant; do not
substitute a near match. Every workbook of one run must have every named
sheet, so run workbooks with different sheet names separately.

Under `run` and `profiles` it also covers the rules in the workbook's
`_xlclean` sheet:

- "has no '_xlclean' sheet": the workbook carries no rules. Do not copy rules
  from another workbook; ask whether to use a plain command instead.
- "has no profile": the message lists the profiles the sheet has. Ask which
  one was meant; do not substitute a near match.
- "Row n" or "Cell X" "of the '_xlclean' sheet": a rule the tool does not
  recognize, such as a misspelled step, a value an option does not take, or a
  formula or line break in columns A to D. One bad row fails every profile of
  the file, so that a rule is never skipped silently. Report the message and
  the correction it implies. The owner corrects the sheet in Excel; edit it
  only when asked.
- "has no sheet named": a sheet was renamed or removed after the rule was
  written. `profiles` names the profile ("Profile 'x' cannot run").

After a correction, run `profiles` on the file before `run`.

## `unsupported-workbook-content` (styles, extract)

The workbook contains something whose style references this tool does not
rewrite, so it cannot prove a cleaned copy looks the same: an Excel 4.0 macro
sheet, shared-workbook revision history, a Strict Open XML file, or, in
`.xlsb`, a cell record type it does not know or a row style index it cannot
keep valid. The message names which. Report
it as a limit of the tool, not a defect in the file. Do not remove the part,
convert the file to another format, or switch to another cleaner without the
user's decision. Saving a Strict file as a regular Excel workbook, or saving
an `.xlsb` as `.xlsx`, are alternatives the user can choose.

Under `extract` the message names a conditional format, data validation,
chart, sparkline, linked picture, form control, or pivot table on a kept
sheet that reads a removed sheet or another workbook, or a slicer, timeline,
Power Pivot data model, or a named sheet that is not a worksheet. These
cannot be frozen. The user can keep the sheet it reads as well, delete or
repoint the item in Excel and rerun, or use `values` when a copy with no
formulas is acceptable (it keeps every sheet). Offer these; do not edit the
workbook yourself.

With `--range`, the message also names an item and its cells on a limited
sheet:

- "crosses the edge of its kept range" or "is not fully inside its kept
  range": a merged cell, hyperlink, conditional format, or validation across
  the edge, or a table, pivot table, chart, picture, comment, control, filter,
  sparkline, or scenario outside or across it. Offer a range that covers the
  item, or deleting or moving the item in Excel before a rerun.
- "reads ... a cell outside a kept range": a conditional format, validation,
  chart, sparkline, linked picture, control, or pivot cache source reads
  deleted cells. Offer a wider range, or repointing or deleting the item.
- "does not keep within a range", "cannot place within its kept range", "not
  placed on its cells", "among its rows and cells", or a drawing anchored
  without cells
  (`oneCellAnchor`, `absoluteAnchor`): content the tool cannot position on the
  grid. Offer running without `--range` for
  that sheet, or removing the content in Excel.

A wider range or a removed item changes what is shared, so let the user
choose; do not pick a range yourself.

Under `run` every profile extracts, so all of the above applies even to a
profile that only lists `values` or `styles`. "only worksheets can be kept"
means the profile names no sheet and the workbook has a chart or macro sheet:
the owner can add `sheet` rows for the worksheets to keep. For the rest,
`values` or `styles` run as plain commands may still work, but they keep the
`_xlclean` sheet and the VBA project, so offer that rather than doing it.

## `file-access`

The workbook could not be read or the output could not be written. Most
often the workbook is open in Excel, the output directory is not writable, or
the file is still syncing from cloud storage. Have the user close the
workbook or choose another output directory, then retry once.

## `unexpected`

An error the tool does not classify. Keep the message, retry once, and if it
repeats report the workbook and message as a tool defect instead of
substituting another conversion.

For `styles`, a message starting "The cleaned workbook failed verification",
and for `extract` one starting "The extracted workbook failed verification",
means the independent check found a difference between the source and the
output, so nothing was published. That is a tool defect: report the
workbook and the message, and do not retry or work around it.

## `extract` and macros

These are warnings, not failures; the output was published. "The VBA project
was removed" means the copy carries no macro code: shapes, controls, or a
custom ribbon the warnings count no longer work. Cell formulas that called its
functions now hold their saved values, and such formulas in conditional
formats or validations show errors after recalculation. If the user needs the
macros or live functions in the copy, run the same extraction again with
`--keep-vba` into the output directory and report the new `output` path. `run`
has no such option: the owner adds an `extract`, `keep-vba`, `yes` row to the
profile in Excel and runs it again. With `--keep-vba` or that row, "The VBA
project was kept unchanged" means the code was not checked: macros that name
removed sheets fail, and the project may hold code the user did not mean to
share, so say so rather than calling the copy clean.

## Invocation errors

A top-level `error` means no workbook was attempted. `kind: usage` (exit 2)
is a command-line mistake; correct it from the message and `--help`.
`kind: unexpected` (exit 1) is a failure outside any single workbook, such as
an output directory that cannot be created; check it, then retry once.
