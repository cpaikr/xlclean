# xlclean plan

The 2026 rewrite is recorded in [plans/rewrite.md](plans/rewrite.md). The
agent-facing CLI and consumer skill are designed in
[plans/agent-cli.md](plans/agent-cli.md). The `xlclean` rename and
XLStylesTool-style cleanup are designed in
[plans/style-cleanup.md](plans/style-cleanup.md), self-upgrade of the CLI
and GUI in [plans/self-upgrade.md](plans/self-upgrade.md), sheet extraction
in [plans/extract.md](plans/extract.md), and cleaning profiles kept in a
workbook in [plans/profiles.md](plans/profiles.md).

## Goal

Provide a dependable Windows utility and command-line workflow that replace
Excel formulas with the cached values stored in `.xlsx`, `.xlsm`, and `.xlsb`
files, without modifying source workbooks or overwriting earlier outputs.

## Milestones

CI runs on pushes to `main` and on pull requests. To check another
branch before opening a pull request, use
`gh workflow run ci.yml --ref <branch>`. The release workflow calls
the same checks for version tags. Windows verification and publishing
stay together to avoid paying for a second build.

- [x] Preserve the former implementation as tag
  `before-rewrite-2026-07-28`.
- [x] Audit correctness, architecture, dependencies, automation, and UX.
- [x] Extract and test the workbook conversion engine.
- [x] Add a non-interactive command-line workflow.
- [x] Rebuild the WinForms workflow around the tested engine.
- [x] Replace stale build scripts and documentation; run the full release gate.
- [x] Support `.xlsb` by rewriting BIFF12 worksheet and table records with the
  same scope and boundary rules as `.xlsx`.
- [x] Make the CLI an agent-facing process contract: bare invocation equals
  `--help`, `--version`, one JSON document on stdout.
- [x] Publish standalone CLI executables for Windows x64 and Linux x64 with
  checksum-verifying installers and a tag-driven release workflow.
- [x] Ship the `skills/excel-formula-remover` consumer skill.
- [x] Release 3.0.0 and verify the documented installation from an
  independent process.
- [x] Release 3.0.1 so every release archive carries the license terms.
- [x] Release 3.0.2 so every release archive carries third-party notices.
- [x] Evaluate the skill in fresh agent contexts
  ([2026-11-17](evals/skill/evaluation-2026-11-17.md)): four cases passed.
- [ ] Run trigger trials before considering implicit invocation, and repeat
  the installation case against a real release.
- [x] Plan the `xlclean` rename and style cleanup
  ([plans/style-cleanup.md](plans/style-cleanup.md), 2026-11-26).
- [x] Rename the source tree, executables, release assets, and installers to
  `xlclean` with no behavior change. The skill, installation docs, and
  repository keep the 3.x names until 4.0.0.
- [x] Move the CLI to subcommands: `xlclean values`, with `command` and a
  per-file `changes` object in the JSON result. `styles` arrives with the
  cleanup engine.
- [x] Extract the shared per-file safety pipeline (`WorkbookBatchPipeline`) from
  the formula engine; failure kinds and progress are now `Workbook*` types.
- [x] Style reader, planner, and independent verifier for `.xlsx`/`.xlsm`
  (`src/XlClean.Core/Styles/`).
- [x] `xlclean styles` for `.xlsx`/`.xlsm`: rewriter, `StyleCleanupEngine`,
  and the CLI command.
- [x] `xlclean styles` for `.xlsb`: BIFF12 reader, rewriter, and independent
  verifier, with record layouts confirmed against Excel-saved files and
  Excel-saved test fixtures (`tests/XlClean.Core.Tests/Fixtures/`).
- [x] 4.0.0 documentation: README install, usage, and output for `xlclean`,
  the skill moved to `skills/xlclean` and extended to `styles`, and its
  eval cases. The skill has not been re-evaluated in fresh contexts since.
- [x] Release 4.0.0 (2026-11-26): repository renamed to `cpaikr/xlclean`,
  documentation merged, `v4.0.0` tagged and published, documented install
  verified on Windows and Linux.
- [x] Re-evaluate the `xlclean` skill in fresh agent contexts
  ([2026-11-26](evals/skill/evaluation-2026-11-26.md)): six cases passed,
  and the live `values` case exposed the empty-cached-value defect below.
- [x] Fix: an empty cached value (`<v></v>`, as openpyxl writes for formulas
  it never calculated) is a missing value unless the result is text. Before
  the fix, released 3.x and 4.0.0 silently blanked such cells.
- [x] Release 4.0.1 with that fix (2026-11-27).
- [x] Style cleanup in the GUI: an operation selector runs `values` or
  `styles` through the same engines; style mode hides the scope settings and
  the summary shows each file's style and format counts.
- [x] Release 4.1.0 with the GUI change (2026-11-27).
- [x] Self-upgrade ([plans/self-upgrade.md](plans/self-upgrade.md)):
  `xlclean upgrade [--check]`, the GUI startup check and upgrade offer, the
  `XlClean.Update` library, and the `xlclean-release.json` release manifest.
- [x] Release 4.2.0 with self-upgrade (2026-12-03). The published manifest
  matches every archive, `SHA256SUMS.txt`, and executable;
  `xlclean upgrade --check` from the installed release reported it current, and
  the GUI's startup cleanup removed a set-aside executable.
- [x] Verify a real CLI upgrade from 4.2.0 (2026-12-14, to 4.3.0).
- [ ] Verify a real GUI upgrade from 4.2.0.
- [x] Design `xlclean extract`: keep named worksheets, freeze formulas that
  read the removed ones ([plans/extract.md](plans/extract.md), 2026-12-14).
- [x] `xlclean extract` for `.xlsx`/`.xlsm`: reference scanner, taint model,
  streaming transform, leftover scan of drawings, charts, controls, and pivot
  caches, an independent verifier, and the CLI command.
- [x] `xlclean extract` for `.xlsb`: `rgce` token walker, record tables
  confirmed against Excel-saved fixtures, `BrtExternSheet` and defined-name
  renumbering, transform, and verifier.
- [x] `extract` removes the VBA project by default and keeps it unchanged with
  `--keep-vba` (owner decision, 2026-12-14; [plans/extract.md](plans/extract.md)),
  and then freezes kept cell formulas that call functions of the removed
  project.
- [x] Release 4.3.0 with `extract` in Core and the CLI (2026-12-14).
- [x] Add whole-sheet and range extraction with optional VBA retention
  to the GUI.
- [x] Design `extract --range`: keep one rectangle of a kept sheet and freeze
  what reads the rest ([plans/extract-range.md](plans/extract-range.md),
  2026-12-14).
- [x] Build `extract --range` for `.xlsx`/`.xlsm`, the CLI, and `.xlsb`.
- [x] Release 4.4.0 with `extract --range` and the named pivot-source fix
  (2026-12-14).
- [x] Strip document metadata after profile steps by default and report removed
  categories in `changes.removedMetadata`. Use `run --keep-metadata` to skip it.
- [x] Design profiles: cleaning rules in a workbook's own `_xlclean` sheet
  ([plans/profiles.md](plans/profiles.md), 2026-12-14).
- [x] Read and validate the `_xlclean` sheet in both formats, and
  `xlclean profiles`.
- [x] Chain several operations on one staged copy in `WorkbookBatchPipeline`,
  each checked against what the one before it left, with a single publish.
- [x] `xlclean run --profile`, and a warning when the output of `values`,
  `styles`, or `extract` still holds the `_xlclean` sheet.
- [x] Release 4.5.0 with `run` and `profiles` (2026-12-14).
- [x] Preview workbook rules and run a selected profile in the GUI
  with optional metadata retention.
- [x] Release 4.6.0 with GUI extraction, profiles and default metadata cleanup
  for profile outputs (2026-12-15).

## Product constraints

- The tool does not calculate formulas. It uses the last cached results saved
  in the workbook.
- A target formula without a cached result is a file-level failure; no partial
  output is published.
- Existing output files are preserved. Name collisions receive a numbered
  suffix.
- `values` and `styles` preserve `.xlsm`/`.xlsb` VBA content; `values`
  preserves formulas outside the selected scope. `extract` removes the VBA
  project unless `--keep-vba` is passed.
- `.xlsb` is rewritten at the [MS-XLSB] record level without a third-party
  library; only formula-bearing records change. Record layouts were confirmed
  against files saved by Excel. A BIFF12 formula record always stores its
  result, so `.xlsb` cannot fail with a missing cached value.
- Table totals-row functions are kept in both formats while calculated-column
  and custom totals formulas are removed. Excel refuses to open a table whose
  totals cell holds a value but whose column has no totals function; removing
  the function was the earlier `.xlsx` behavior and produced such files.
- `extract` never leaves a reference it cannot prove: a kept formula that may
  read a removed sheet, another workbook, or a removed name becomes its saved
  value, and a non-cell location (conditional format, validation, chart,
  control, pivot table) that reads one fails the file, because it cannot be
  frozen. The one exception is `INDIRECT` or a sheet-set function inside a
  conditional format or validation: its target cannot be resolved either, so
  it stays and is counted in a warning, and with `--range` it may read a
  deleted cell. A spill reference (`A1#`) freezes,
  or fails such a location, whenever any array formula freezes.
- `extract --range` keeps one rectangle of a sheet at its own addresses and
  deletes the rest. A kept formula that may read a deleted cell freezes, a
  defined name that may read one is deleted, and content that lies outside
  the range or crosses its edge without being removable (tables, pivot
  tables, drawings, comments, controls) fails the file
  ([plans/extract-range.md](plans/extract-range.md)).
- `run` takes its rules only from the workbook's `_xlclean` sheet. Every
  profile runs `extract`, which removes that sheet and, without a `keep-vba`
  row, the VBA project; then `values` and `styles` when the profile has them.
  The sheet is read strictly and as a whole: anything unrecognized in any
  profile fails the file, and a formula in `A:D` is never read for its saved
  value. The tool never writes the sheet.
- Windows is required only for the graphical app. The conversion engine and
  command-line workflow remain independently testable.
- The CLI is a versioned process API. Stdout is one newline-terminated JSON
  document for every run that attempts a conversion, stderr stays empty, and
  failure kinds are stable identifiers. JSON is the only encoding; the 2.x
  TOON and NDJSON outputs were removed in 3.0.0.
- CLI executables are self-contained and untrimmed because the OpenXML SDK
  depends on reflection. They run in invariant-globalization mode, so Linux
  hosts need no ICU; the engine uses only ordinal and invariant operations.
- The repository is public at `cpaikr/xlclean` (moved from a private
  `sjunepark` repository on 2026-11-18 as `cpaikr/excel-tovalue`, renamed for
  4.0.0; GitHub redirects the old name), and releases download without a
  login.
- Only `xlclean upgrade` and the GUI's startup check and upgrade use the
  network. An installation upgrades only when its executable's SHA-256 is the
  one its own release manifest lists, and only to a release whose archive
  matches that release's manifest and `SHA256SUMS.txt` and whose executable
  reports the release version. Releases before 4.2.0 publish no manifest and
  are updated by reinstalling.
- Windows-specific code lives in `XlClean.App`, with one exception:
  `XlClean.Update` calls `GetFinalPathNameByHandle` on Windows to refuse an
  upgrade whose writes are redirected to private storage.
- The source is licensed under the Elastic License 2.0
  ([LICENSE.md](LICENSE.md)), the same license as `cpaikr/darty`. From
  3.0.1 on, every release archive holds `LICENSE.md` beside the executable;
  the installers require it and install only the executable. Archives of
  3.0.0 and earlier predate this and stay as published.
- From 3.0.2 on, release archives also hold `THIRD-PARTY-NOTICES.txt`:
  the checked-in Open XML SDK notice followed by the license and notices of
  the runtime packs MSBuild resolved for that build, so the text matches the
  bundled .NET version. A pack missing an expected file fails the publish.
  The GUI archive adds the WinForms and WPF notices vendored in
  `third-party/` from the upstream `v10.0.15` tags, because the Windows
  Desktop runtime pack ships only its license.
- The skill is explicit-invocation only until trigger trials justify more.

## Validation

- Pinned .NET SDK `10.0.110` locked restore and Release build: clean, zero
  warnings.
- Automated tests (2026-11-26, `main` toward 4.0.0): 216 passed across Core,
  CLI, and App projects, including pipeline tests with a non-formula operation.
- Excel desktop round trip of `xlclean styles` (2026-11-26, Excel 16, its own
  hidden instance): Excel built `.xlsx` and `.xlsm` workbooks with 300 junk
  custom styles, a used custom style, a built-in style, direct formatting, a
  date format, and a table. The CLI cleaned each from 303 to 3 stored styles.
  Excel reopened and resaved both outputs, wrote no repair log, and reported
  identical formatting on every checked cell. The same round trip passed for
  `.xlsb`, and for an `.xlsb` whose cell indices were renumbered after a merge
  (binary index removed). Not yet covered: workbooks with duplicate cell
  formats as other tools write them, and real-world samples.
- Excel desktop round trip (2026-11-05): `.xlsb` and `.xlsx` outputs of
  Excel-saved workbooks with every formula result type, array, dynamic-array,
  data-table, and table calculated/totals formulas reopened in Excel with
  identical values and no remaining formulas in scope.
- Direct and transitive dependency vulnerability audit: clean.
- GUI single-file and portable CLI release bundles: `2.1.1` (`.xlsb` support)
  published and checksum verified; the released CLI converted Excel-saved
  `.xlsb` samples.
- Agent-facing CLI `3.0.0` (released 2026-11-18): 108 tests pass, including
  five that run the CLI as an external process. The tag-driven release
  workflow built the artifacts and, before publishing, installed the Windows
  x64 and Linux x64 archives through their installers on their own runners
  and passed the process contract tests against each installed executable.
- Windows consumer install of `3.0.0` (2026-11-18): the README commands
  downloaded the release through `gh`. From a shell started by a packaged
  desktop app, `install.ps1` refused the redirected default directory as
  designed; with `-BinDirectory "$env:USERPROFILE\.local\bin"` it installed,
  and `verify-windows-install.ps1` passed from an independent process: file
  visible, `--version` reports `3.0.0`, and the command name resolves from
  the persisted `PATH`. The default `%LOCALAPPDATA%` destination and the
  Linux `gh` download path were not exercised outside CI.
- Login-free install after the repository became public (2026-11-18): the
  README commands downloaded and installed `3.0.0` under Windows PowerShell
  5.1 and under WSL Ubuntu 24.04, each into a scratch directory, and the
  installed executable reported `3.0.0`.
- License in archives, `3.0.1` (released 2026-11-18): the release workflow
  passed the installer and process contract tests on both runners. The
  downloaded assets matched `SHA256SUMS.txt`, and the Windows CLI, Linux CLI,
  and GUI archives each list the executable and a `LICENSE.md` identical to
  the repository's. The consumer install was not repeated for `3.0.1`.
- Third-party notices in archives, `3.0.2` (released 2026-11-20): the release
  workflow passed the installer and process contract tests on both runners.
  The downloaded assets matched `SHA256SUMS.txt`, and each archive lists the
  executable, `LICENSE.md`, and `THIRD-PARTY-NOTICES.txt`. Each notices file
  holds the Open XML SDK section and the license and notices of the
  `10.0.15` runtime pack for its own platform; the GUI file adds the Windows
  Desktop license and the WinForms and WPF notices. The consumer install
  was not repeated for `3.0.2`.
- `xlclean` 4.0.0 (released 2026-11-26): the release workflow passed version
  resolution, the Windows and Linux certification jobs, and publication. The
  release is the latest and not a pre-release. All three archives matched
  `SHA256SUMS.txt`, and the CLI archive holds `xlclean.exe`, `LICENSE.md`, and
  `THIRD-PARTY-NOTICES.txt`. The README's Windows commands, run from a scratch
  folder with a scratch `-BinDirectory`, installed `xlclean 4.0.0`, which
  cleaned the Excel-saved `.xlsb` fixture. The README's Linux commands
  installed it under WSL Ubuntu 24.04. The old repository URL redirects to the
  new one. Not exercised: the default install folders and `PATH`
  registration, and `verify-windows-install.ps1` from an independent process.
- `xlclean` 4.0.1 (released 2026-11-27): the release workflow passed every
  job, and the release is the latest. All three archives matched
  `SHA256SUMS.txt`. Installed from the release archive into a scratch folder,
  `xlclean values` failed an openpyxl workbook with an uncalculated formula
  with `missing-cached-value` and published nothing. The README's Linux
  commands installed `xlclean 4.0.1` under WSL Ubuntu 24.04. The README's
  Windows download commands were not rerun.
- GUI style mode (2026-11-27, `main` toward 4.1.0): 230 tests pass, including
  the result mapping for both engines, cancellation with completed files, the
  style summary with the engine's own warning phrases, unique access keys, and
  the operation switch on a constructed form. The form rendered correctly in
  both modes, and its own request path cleaned the Excel-saved `.xlsb` fixture
  with the real engine (8 to 3 cell styles), the source unchanged. Not
  exercised: clicking through the native dialogs.
- `xlclean` 4.1.0 (released 2026-11-27): the release workflow passed every
  job, and the release is the latest. All three archives matched
  `SHA256SUMS.txt`; the GUI archive holds `XlClean.exe`, `LICENSE.md`, and
  `THIRD-PARTY-NOTICES.txt`. The released `XlClean.exe` reports
  `4.1.0+226c4d8` and opened the new window ("xlclean - Excel 정리 도구").
  The CLI install was not repeated; the CLI is unchanged since 4.0.1.
- `xlclean extract` (2026-12-14, branch `feat/extract-sheets`, before the
  4.3.0 release):
  586 tests pass (Core 414, CLI 91, App and Update 81). After the second
  `.xlsb` review (shared ranges keyed by the cell their record follows,
  `FRTHeader` flags, empty names, web-publish items, custom views, the
  `.xlsb` table formula count, and the `ExtractFormulas` fixture), the built
  CLI's outputs went through Excel 16 in its own hidden instance: eight
  extractions of the four `.xlsb` fixtures, one of `ExtractFormulas` with its
  shared ranges moved left of their anchors, and an Excel-built workbook as
  `.xlsx` and as `.xlsb` (cross-sheet formulas, a what-if data table whose
  driving formula reads a removed sheet, a chart whose series use
  workbook-level names, a table, shared formulas, and 3-D sums). Every output
  opened with no repair log or "[Repaired]" caption, frozen cells (data-table
  cells included) held the source values, kept formulas kept their text and
  gave the source values before and after `CalculateFull`, and Excel re-saved
  each one. The one difference was `INFO("numfile")`, which counts the
  worksheets of every open workbook and is not on the sheet-set list in either
  format. The first Excel desktop round trip ran before both reviews (Excel
  16, its own hidden instance): OpenXML outputs of a four-sheet workbook
  reopened with no repair prompt and identical values; `.xlsb` outputs of eight
  extractions from three Excel-saved fixtures (removed external links, removed
  middle sheets, renumbered local and workbook names, kept conditional formats,
  validations, and sparklines) reopened with no repair prompt, showed identical
  values before and after `CalculateFull`, kept every kept formula's text, and
  reopened after Excel re-saved them. The round trips ran before the same-day
  review fixes (data tables, `[0]` chart names, linked pictures, web-publish
  entries, thumbnail), which unit tests cover. Excel writes chart series that
  use a workbook-level name as `[0]!Name`. Not covered: a macro workbook with a
  real VBA project, XLM macro and dialog sheets, `BrtSupSame` and `BrtSupAddin`
  links, several external workbooks in one file, totals-row formula removal in
  `.xlsb`, and real-world samples.
- `extract` VBA removal (2026-12-14, branch `feat/extract-drop-vba`, before
  the 4.3.0 release): 693 tests pass (Core 512, CLI 100, App 41, Update 40).
  No real
  VBA project could be made on this machine: form controls and dialog sheets
  do not create one, ActiveX insertion is blocked, and the VBA object model
  is not trusted and was not scripted. The Excel round trip therefore used
  Excel-saved `.xlsm` and `.xlsb` workbooks (form button and shape macros,
  cross-sheet formulas) with a synthetic `vbaProject.bin` and signature
  added. Default-mode outputs of both formats opened in Excel 16 with no
  repair log or "[Repaired]" caption, `HasVBProject` False, shapes keeping
  their `OnAction`, the source values before and after `CalculateFull`, and
  re-saved and reopened cleanly. Keep mode was not opened in Excel, since
  Excel rejects the synthetic project (as it rejects the source with it).
  Not verified against Excel: a real project under `--keep-vba`, ActiveX
  controls, and the code name in an `.xlsb` whose project was removed.
  Freezing formulas that call functions of the removed project (owner
  decision, 2026-12-14) was checked the same way on the Excel-saved
  `ExtractUserFunctions` fixture: both default-mode outputs opened without
  repair, frozen cells kept their saved values (including `MyFunc` inside
  LET and beside a spill reference), and the kept `XLOOKUP`, `SUM`,
  `CONVERT`, `LET`, and `SEQUENCE` formulas gave the source values after
  `CalculateFull`. Excel 16 stores a call to an unknown function in `.xlsb`
  as a name token, the arguments, and PtgFuncVar 0x00FF. The real function
  values of a working project were not seen; the fixture's cached values are
  `#NAME?`.
- `xlclean` 4.3.0 (released 2026-12-14): the release workflow passed version
  resolution, the Windows and Linux certification jobs, and publication, and
  the release is the latest. All three archives matched `SHA256SUMS.txt`. A
  4.2.0 CLI unpacked from its release archive into a scratch folder reported
  the update with `xlclean upgrade --check`, replaced itself with
  `xlclean upgrade`, and then reported `xlclean 4.3.0`; the set-aside
  `.xlclean-old-*` executable and the lock file remained as documented. The
  upgraded executable extracted two sheets from the `ExtractMain.xlsb`
  fixture and reported `command: "extract"` with the `changes` fields. Not
  exercised: the GUI archive and GUI upgrade, the README install commands,
  and the Linux archive outside CI.
- `extract --range` (2026-12-14, branch `feat/extract-range`, before the
  4.4.0 release):
  1043 tests pass (Core 845, CLI 117, App 41, Update 40). Two independent
  reviews then found references that could still read a deleted cell, all
  fixed with tests in both formats: `SUMIF`, `AVERAGEIF`, `LOOKUP`, `CELL`,
  `ABSREF`, `ACTIVE.CELL`, and `SELECTION` now freeze like `OFFSET`; an
  `.xlsx` cell sharing a formula from outside its master's `ref` freezes its
  group; and the `.xlsx` verifier fails non-row content in a limited sheet's
  `sheetData`. Hyperlinks to deleted cells got their own warning, and the
  help no longer says `.xlsb` fails with a range. The PR review then led to
  more fixes with tests: a kept `.xlsb` row that lost cells gets the
  BrtColSpan of the cells left, pivot page areas follow [MS-XLSB], a record
  misplaced inside an `.xlsb` group fails, and the `.xlsx` checks cover
  anchorless controls, named pivot sources, and deleted array anchors
  ([plan](plans/extract-range.md#as-built)). The Excel round trip was run
  again on the final code; the first run is described next. The built CLI ran 25
  `.xlsx` cases over the Excel-saved `ExtractRange.xlsx` and
  `ExtractRangeContent.xlsx` fixtures: eight on `ExtractRange` (`Data`
  limited to `B2:F12`, `A:C`, `3:9`, and `H1:H5` with no cell left; `Shared`
  limited to `A2:H14`; `What` limited to `B2:G6` and to `B3:G6`, which cuts
  the data tables' header row; and one run mixing `--sheet Other --sheet What`
  with ranges on `Data` and `Shared`), fourteen on `ExtractRangeContent` (one
  per kind of positioned content inside `C3:F6`, hyperlinks partly outside
  with `D4:F8`, and one run with five limited sheets), and three expected
  failures (a merged cell and a chart crossing the edge, a pivot cache reading
  outside), which published nothing. Each of the 22 outputs opened in Excel 16
  in its own hidden instance with no repair or "[Repaired]" caption; every
  kept cell's `Value2` equaled the source's before and after `CalculateFull`;
  every kept formula kept its text; no cell outside the range held a value or
  formula; and Excel re-saved each one and reopened the copy with the same
  values. Excel also reported the kept merged cell, hyperlinks (the one
  partly outside dropped), two conditional formats, validations, table, auto
  filter, note, chart, sparkline group, cell watch, scenario, and pivot table
  at their source positions. An Excel-built workbook with header and footer
  pictures (VML shape ids `CH` and `LF`) extracted with a range and reopened
  with no repair, equal values, both `&G` codes, and the header picture
  (read through `CenterHeaderPicture`; the footer picture was not read). Not
  checked in Excel: chart rendering and series values, conditional-format and
  validation behavior beyond their presence, threaded comments, form controls
  and OLE objects on a limited sheet, `oneCellAnchor` drawings (they fail by
  design), and real-world samples. The `.xlsb` outputs were checked the same
  way earlier the same day (15 outputs, no repair, equal values before and
  after `CalculateFull`). After the PR review fixes the round trip ran again
  on both formats with the same checks: the 25 cases plus eight that cut rows
  in the middle of their cells (left, right, both, and rows left with no
  cell), 30 `.xlsx` and 28 `.xlsb` outputs, all without a repair, a changed
  value, or a cell outside the range. The eight expected failures published
  nothing; two of them are `.xlsb` only (cell watch and scenario records).
- Named pivot cache sources (2026-12-14, branch
  `fix/extract-pivot-named-source`): 1058 tests pass (Core 860, CLI 117, App
  41, Update 40); a kept `.xlsx` pivot table whose cache names a sheet and a
  name or table that reads a removed sheet now fails without `--range` too,
  as [the plan](plans/extract.md#what-fails-the-file) says.
- `xlclean` 4.4.0 (released 2026-12-14): the release workflow passed version
  resolution, the Windows and Linux certification jobs, and publication, and
  the release is the latest and not a pre-release. All three archives matched
  `SHA256SUMS.txt`. A 4.3.0 CLI unpacked from its release archive into a
  scratch folder reported the update with `xlclean upgrade --check`, replaced
  itself with `xlclean upgrade`, and then reported `xlclean 4.4.0`. The
  upgraded executable ran `extract --sheet Other --range Data!B2:F12` on the
  `ExtractRange` fixtures in both formats and reported `keptRanges`,
  `removedCells` 43, and 24 (`.xlsx`) and 19 (`.xlsb`) frozen formulas. Not
  exercised: the GUI archive and GUI upgrade, the README install commands,
  the Linux archive outside CI, and the released outputs in Excel (the same
  code was opened in Excel before the release).
- `run` and `profiles` (2026-12-14, branch `claude/feat-profiles-e43b64`, not
  released): 1200 tests pass (Core 975, CLI 143, App 42, Update 40). Excel 16,
  in its own hidden instance, built a workbook with a table, a chart, an array
  formula, defined names, a conditional format, 40 unused styles, and a hidden
  `_xlclean` sheet with five profiles, and saved it as `.xlsx`, `.xlsm`, and
  `.xlsb`. The built CLI ran every profile on each. The 15 outputs opened with
  no repair log or "[Repaired]" caption and without the rule sheet; every kept
  cell's `Value2` equaled the source's before and after `CalculateFull`; kept
  formulas kept their text, and number formats and bold matched; cells outside
  a kept range were empty; and Excel re-saved and reopened each one. The
  sources were unchanged and no other file was left in the output folder. An
  independent review found that a rule cell ending in a carriage return, which
  Excel saves as `_x000D_` in `.xlsx`, was read as a different profile; that is
  fixed, and the round trip was repeated on the fixed build. Not verified: a
  real VBA project (the tests add a synthetic one to both formats, as for
  `extract`), a `keep-vba` output in Excel, real-world workbooks, the Linux
  executable outside CI, and the two new skill eval cases, which have not been
  run.
- `xlclean` 4.5.0 (released 2026-12-14): the release workflow passed version
  resolution, the Windows and Linux certification jobs, and publication, and
  the release is the latest and not a pre-release. All three archives matched
  `SHA256SUMS.txt`. A 4.4.0 CLI unpacked from its release archive into a
  scratch folder reported the update with `xlclean upgrade --check`, replaced
  itself with `xlclean upgrade`, and then reported `xlclean 4.5.0`. The
  upgraded executable listed the five profiles of the `Profiles` fixtures in
  both formats with `xlclean profiles`, and `xlclean run` published
  `Profiles_client` and `Profiles_internal` in `.xlsx` and `.xlsb`, each
  reporting `_xlclean` among `removedSheets`; `client` also reported the kept
  range `Data!A1:B3`, 9 removed cells, and all three steps. Not exercised:
  the GUI archive and GUI upgrade, the README install commands, the Linux
  archive outside CI, and the released outputs in Excel (the same code was
  opened in Excel before the release, apart from the last reader fix, which
  only tests cover).
- [4.6.0](https://github.com/cpaikr/xlclean/releases/tag/v4.6.0) shipped
  from `468030c` after Windows and Linux certification. All three archives
  matched the checksums and manifest. Each executable matched the manifest,
  and both Windows executables reported 4.6.0. A scratch CLI upgrade from
  4.5.0 succeeded on retry after the first download failed to save. The
  upgraded CLI ran the Client profile on both Profiles fixtures and accepted
  `--keep-metadata` on the XLSX fixture. Local verification files are in
  `artifacts/verify-v4.6.0/`. GUI self-upgrade remains unverified.
- Not covered by a test: the notices content. The installers check only the
  CLI archive entry names.
- Not covered by a test: SIGTERM cancellation.

## Open questions

- Style cleanup samples: whether the owner supplies real bloated workbooks
  (see [plans/style-cleanup.md](plans/style-cleanup.md#open-questions)).
- `extract --keep-vba`: a kept project still has a document module for each
  removed sheet. Whether Excel opens such a file without a repair prompt is
  untested, because no real project could be made here
  ([plans/extract.md](plans/extract.md#open-questions)).
