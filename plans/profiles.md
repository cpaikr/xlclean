# xlclean profiles: cleaning rules kept inside the workbook

Status: designed and built 2026-12-14 for `.xlsx`, `.xlsm`, `.xlsb`, and the
CLI, released in 4.5.0. The GUI and metadata cleanup shipped in 4.6.0.
[PLAN.md](../PLAN.md) owns current state. This document owns the design.
[As built](#as-built) records what the
design left open and where the implementation differs from it.

## Goal

Let a workbook carry its own cleaning rules in a `_xlclean` sheet, as one or
more named **profiles**, so that one command cleans a folder of workbooks that
each need different treatment:

```powershell
xlclean run --profile client --output .\out (Get-ChildItem *.xlsx)
```

Without it, that takes a script per project that repeats each workbook's sheet
names, ranges, and options. The rules then live apart from the file they
describe and drift when the file changes. A workbook often needs several
outputs for different readers (a client copy, an internal copy), which is why
a workbook holds several profiles.

The safety contract is unchanged: the source is never modified, an output is
never overwritten, a result that cannot be proven fails the file with no
output, and formulas are not calculated.

## Decisions

Made by the owner on 2026-12-14.

| Topic | Decision |
| --- | --- |
| Location | The rules live in the workbook, in a sheet named `_xlclean`. |
| Profiles | A workbook can hold several named profiles. |
| Renamed sheets | A profile names sheets literally. A profile that names a missing sheet fails the file. |
| Defined names | A profile does not point at defined names to follow renames or inserted rows. |
| Project-level rules | No shared rules file across workbooks until duplicated sheets become a real cost. |
| Shape of a profile | A pipeline with a fixed order: `extract`, then `values`, then `styles`. `extract` always runs; a profile turns `values` and `styles` on and sets each step's options. It cannot reorder or repeat them. |
| Output | One file per workbook and profile, `Book_<profile>.xlsx`, with the existing collision numbering. No intermediate file is published. |
| The `_xlclean` sheet in outputs | Every profile run removes it, including a profile with no `extract` step. |
| VBA project | Every profile run removes it, with or without sheets named under `extract`. `extract`, `keep-vba` keeps it. |
| Workbooks `extract` refuses | They fail the profile run. No narrower path removes the sheet and the project for them. |
| Authoring | A documented example and `xlclean profiles`. No command publishes a template sheet. |
| Output location | The CLI decides it. The sheet holds no path and no file name. |
| Parsing | Strict. Anything the tool does not recognize fails the file as `invalid-input`. |
| Existing commands | `values`, `styles`, and `extract` ignore the sheet and behave as today, with a warning when their output still contains `_xlclean`. |

## The sheet

The sheet is a worksheet named `_xlclean`, matched without regard to case. It
may be visible, hidden, or very hidden.

| Cell | Content |
| --- | --- |
| `A1` | `xlclean` |
| `B1` | Schema version, `1` |
| Row 2 | Headers `profile`, `step`, `option`, `value` in `A:D` |
| Row 3 on | One setting per row. Blank rows are skipped. |

Columns from `E` on are ignored, so they can hold notes.

```text
xlclean   1
profile   step      option      value
client    extract   sheet       Summary
client    extract   range       Data!A1:F200
client    values
client    styles
internal  values    start-row   2
internal  values    exclude     TF
```

- `profile`, `step`, and `option` are trimmed and compared without regard to
  case. `value` is used as written, because a sheet name can hold spaces.
- A row with a blank `option` turns the step on with its defaults. A row with
  an option turns the step on as well.
- A profile name becomes part of the output file name, so it is limited to
  letters (any script), digits, `-`, and `_`.

| Step | Option | Value | Repeats |
| --- | --- | --- | --- |
| `extract` | `sheet` | Sheet name, as `--sheet` | Yes |
| `extract` | `range` | `Sheet!A1:F200`, as `--range` | Yes, once per sheet |
| `extract` | `keep-vba` | `yes` | No |
| `values` | `start-row` | `1` to `1048576` | No |
| `values` | `exclude` | Sheet name fragment, as `--exclude` | Yes |
| `styles` | (none) | | |

Each option means what its CLI option means, with the same validation. A rule
the CLI treats as a usage error (a sheet in both `sheet` and `range`, a second
`start-row`) is `invalid-input` for that file here, since the mistake belongs
to one workbook and the rest of the batch should continue.

### What fails the file

All `invalid-input`:

- no `_xlclean` sheet, or it is not a worksheet;
- `A1` or `B1` is wrong, the version is unknown, or the headers differ;
- the requested profile has no rows;
- an unknown step or option, a value an option does not accept, or a value
  where none is expected;
- a formula in `A:D` of a used row. The tool reads literals only, so the rules
  cannot depend on a stale saved value.

## Running a profile

The steps run in order on the per-file temporary copy, each with its own
verifier, and the result is published once.

1. **`extract`, always.** Every profile runs it, because it is what removes
   `_xlclean` and the VBA project. With `sheet` or `range` rows it keeps those
   sheets; naming `_xlclean` there is `invalid-input`. With none, or with no
   `extract` row at all, it keeps every sheet except `_xlclean`. A kept
   formula that reads `_xlclean` freezes, and a chart, conditional format, or
   validation that reads it fails the file, as for any removed sheet.
   The VBA project is removed under `extract`'s existing rules: kept cell
   formulas that call its functions freeze, and the same warnings are
   reported. An `extract`, `keep-vba` row keeps the project unchanged, and is
   valid without any `sheet` or `range` row.
2. **`values`**, when the profile has it, over the sheets that remain.
3. **`styles`**, when the profile has it.

A profile with no row is `invalid-input`. A profile whose only row is a blank
`extract` row is valid: it publishes the workbook without `_xlclean` and
without VBA.

## CLI

```text
xlclean run --profile <name> --output <directory> <workbook>...
xlclean profiles <workbook>...
```

- `run` applies one profile to each workbook. A workbook without the sheet or
  the profile fails; the batch continues.
- `profiles` reads and validates the sheet and lists each workbook's profiles
  with their steps and options. It writes no file. The sheet is authored by
  hand, since the tool never modifies a source, and this command is the way to
  check it before a run.
- Result JSON: `command` is `run` or `profiles`. For `run`, `changes` is
  `{ "profile", "extract", "values", "styles", "removedMetadata" }`. Each step
  holds its command's changes object, or `null` when the profile does not
  run it. Warnings from every step are merged into `warnings`.

## Order

All five steps are implemented.

1. Sheet reader and validator for `.xlsx`/`.xlsm` and `.xlsb`, and
   `xlclean profiles`.
2. Chain the engines on one temporary copy with a single publish.
3. `xlclean run`, with the `_xlclean` removal for profiles without `extract`.
4. README, the skill, and its eval cases.
5. A GUI picker lists profiles and previews rules per workbook. The GUI also
   supports direct sheet and range extraction.

## As built

The code is in `src/XlClean.Core/Profiles/`: `RuleSheetReader` reads the cells
of either format, `RuleSheetParser` turns rows into profiles, and
`ProfileEngine` runs or lists them.

### Pipeline

`WorkbookBatchPipeline` could not chain operations: it ran one, and its
verifier compared the result with the input. A batch now processes each file
through a `StagedWorkbook`, whose `Apply` transforms the one staged copy and
verifies it at once. The first operation is compared with the input; a later
one with a copy of the staged file taken before it ran, which is deleted when
its verifier finishes. `values`, `styles`, and `extract` use the same path with
one operation. `profiles` uses `Inspect`, which shares the path checks and the
isolation of failures but writes nothing.

### The sheet

- The whole sheet is checked on every run, rows of other profiles included, so
  a mistake does not wait for the day its profile runs. A sheet name that does
  not exist in the workbook is the exception: `run` finds it only for the
  profile it runs, as `extract` does.
- `C1` and `D1` must be blank. `A1`, `B1`, and the headers are compared
  trimmed and without regard to case. A cell that holds only spaces is blank.
- `keep-vba` takes exactly `yes`; `value` is never trimmed or case-folded.
- A row with a blank option may repeat. `start-row` and `keep-vba` may not,
  even with the same value.
- A number is read as its shortest text (`2024`, `1.5`) and a Boolean as `TRUE`
  or `FALSE`. An error value and an ISO 8601 date cell are `invalid-input`.
  Excel stores a date as a number, so a sheet name that looks like a date must
  be typed as text. Otherwise the rule holds a number such as `46082`: a
  `sheet` row then fails, because no such sheet exists, but an `exclude`
  pattern matches nothing without a message, as on the command line.
- A line break or another control character in `A:D` is `invalid-input`. Excel
  shows `client` with a carriage return as `client`, but it would be another
  profile, and the rule would go missing from the one it was typed for.
- "Letters (any script)" means characters Unicode classes as letters. Combining
  marks, which Thai and Devanagari use for vowels, are refused: a name with
  them can be written in two ways, which would be two profiles.
- In `.xlsx`, anything but rows and cells among the cells fails as
  `unsupported-workbook-content`, and in either format a cell written twice as
  `invalid-workbook`. Excel writes neither.
- In `.xlsb` the result cells of a what-if data table are plain values, so a
  data table over `A:D` counts as a formula. A record type the tool does not
  know among the cells fails as `unsupported-workbook-content`.
- A sheet with valid headers and no settings is valid and has no profiles:
  `profiles` lists none, and `run` fails because the requested one is missing.

### `run`

- Metadata cleanup runs last on the staged copy. `changes.removedMetadata`
  lists removed categories and is empty when nothing was removed or
  `--keep-metadata` skipped cleanup. The flag applies to the whole batch.
- The output name and `changes.profile` use the name as typed after
  `--profile`. `profiles` lists the name as its first row writes it.
- A `--profile` name no profile could have is a usage error (exit 2).
- A profile without `sheet` or `range` rows keeps every sheet, so it fails as
  `unsupported-workbook-content` on a workbook with a chart, dialog, or Excel
  4.0 macro sheet, which `extract` cannot keep. `sheet` rows that name the
  worksheets to keep avoid that. A workbook with no other sheet than
  `_xlclean` is `invalid-input`.
- A warning that two steps word identically (manual calculation) is reported
  once. The "VBA project was removed" warning now names the `keep-vba` option
  without the dashes, so that it fits a command line and a rule row.
- The design's example passed `.\*.xlsx`. PowerShell on Windows hands that to a
  program unexpanded and the CLI does not expand it, so the example in
  [Goal](#goal) now uses `Get-ChildItem`.

### `profiles`

- A valid file has `status` `valid`, with `output` and `changes` `null`. A
  `profiles` array, only in this command's result, holds
  `{ "name", "extract", "values", "styles" }` for each profile: `extract` is
  `{ "sheets", "ranges", "keepVba" }`, `values` is
  `{ "startRow", "exclude" }` or `null`, and `styles` is `{}` or `null`.
- It also makes `extract`'s choice of sheets for every profile, so a missing
  sheet, a kept sheet that is not a worksheet, or a profile that keeps only
  hidden sheets fails the file. It does not predict what a step finds later,
  such as a slicer or a formula without a saved value.

### Kept rule sheet

The warning of `values`, `styles`, and `extract` comes from the pipeline, which
knows the sheets of every copy it verified. The GUI shows it in Korean.

## Limits

- A workbook that `extract` refuses (slicers, a timeline, a Power Pivot data
  model, a pivot table outside a sheet) fails every profile, including one
  that only turns on `values`, although `xlclean values` alone succeeds on it.
  Use the plain commands for such a workbook.
- The tool does not write the `_xlclean` sheet. The owner types it in Excel
  from the README example and checks it with `xlclean profiles`.

## Unverified

- A real VBA project. The tests use a synthetic one in both formats, as for
  `extract`, and no `keep-vba` output was opened in Excel.
- Real-world workbooks. The Excel round trip used workbooks built for it (see
  [PLAN.md](../PLAN.md#validation)).
