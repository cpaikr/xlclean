# xlclean profiles: cleaning rules kept inside the workbook

Status: designed 2026-12-14; not built, and not started until the
`extract --range` work has settled, because the schema mirrors the `extract`
options. [PLAN.md](../PLAN.md) owns current state; this document owns the
design.

## Goal

Let a workbook carry its own cleaning rules in a `_xlclean` sheet, as one or
more named **profiles**, so that one command cleans a folder of workbooks that
each need different treatment:

```powershell
xlclean run --profile client --output .\out .\*.xlsx
```

Today that takes a script per project that repeats each workbook's sheet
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
  `{ "profile", "extract", "values", "styles" }`, where each step holds the
  object its own command reports today, or `null` when the profile does not
  run it. Warnings from every step are merged into `warnings`.

## Order

1. Sheet reader and validator for `.xlsx`/`.xlsm` and `.xlsb`, and
   `xlclean profiles`.
2. Chain the engines on one temporary copy with a single publish.
3. `xlclean run`, with the `_xlclean` removal for profiles without `extract`.
4. README, the skill, and its eval cases.
5. A profile picker in the GUI. It also gives the GUI `extract` without a
   sheet and range picker.

## Limits

- A workbook that `extract` refuses (slicers, a timeline, a Power Pivot data
  model, a pivot table outside a sheet) fails every profile, including one
  that only turns on `values`, although `xlclean values` alone succeeds on it.
  Use the plain commands for such a workbook.
- The tool does not write the `_xlclean` sheet. The owner types it in Excel
  from the README example and checks it with `xlclean profiles`.

## Unverified

- Whether `WorkbookBatchPipeline` can run several engines on one temporary
  copy as it stands, or needs a change to do so. The code was not read for
  this design.
