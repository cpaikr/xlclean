# xlclean: self-upgrade

Status: released in 4.2.0 (2026-12-03); a real upgrade between two releases
is not yet verified.
[PLAN.md](../PLAN.md) owns current state; this document owns the design.

## Goal

Let a standalone CLI or GUI installation replace itself with the latest
stable release, safely and without a browser, as `cpaikr/darty` does with
`darty upgrade`. Releases up to 4.1.0 predate this and are updated once by
hand.

## Decisions

Made on 2026-12-03 (owner asked for darty-style upgrades, including the GUI).

| Topic | Decision |
| --- | --- |
| Trigger | The CLI upgrades only on `xlclean upgrade`; `xlclean upgrade --check` reports without changing anything. The CLI makes no other network request. The GUI checks once in the background at startup and offers the upgrade; it never installs without a click. `XLCLEAN_NO_UPDATE_CHECK=1` turns the GUI startup check off. |
| Release discovery | Each release publishes `xlclean-release.json`, a manifest of every archive with its SHA-256 and the SHA-256 of the executable inside it. The latest stable manifest is read from `releases/latest/download/`, so no GitHub API call or rate limit is involved. |
| Installation identity | No receipt file. An installation may be upgraded only when its own executable's SHA-256 is the one its release manifest lists for its product and platform. This rejects development builds and modified copies, and works for the GUI, which has no installer. |
| Verification | The new archive must match both the manifest and `SHA256SUMS.txt`, hold exactly the executable, `LICENSE.md`, and `THIRD-PARTY-NOTICES.txt` as regular files, its executable must match the manifest digest, and the staged executable must report the release version through `--version` before anything is replaced. |
| Replacement | Files are staged beside the installation, then published executable first. On Windows the running executable is renamed aside (`.xlclean-old-<pid>-<name>`), which Windows allows; on Linux it is copied aside and replaced by an atomic rename. Any failure restores what was already replaced, or reports the exact rename that remains. One upgrade per installation at a time (`.xlclean-upgrade.lock`). Leftovers are removed by the next upgrade or GUI start. |
| Files replaced | CLI: the executable only, as the installers install only it. GUI: the executable and the two license files beside it. |
| Redirected writes | On Windows, a staged file whose physical path differs from the installation directory (the packaged-app AppData redirection the installer also refuses) fails the upgrade before anything is replaced. This is the one Windows API call outside the App, in `XlClean.Update`, behind an operating-system check. |
| Code location | A new `XlClean.Update` library, independent of the workbook engine, used by the CLI and the GUI. |

## Release manifest

```json
{
  "schemaVersion": 1,
  "version": "4.2.0",
  "tag": "v4.2.0",
  "assets": [
    {
      "product": "cli",
      "runtime": "win-x64",
      "archive": "xlclean-cli-4.2.0-win-x64.zip",
      "archiveSha256": "<64 hex>",
      "executable": "xlclean.exe",
      "executableSha256": "<64 hex>"
    }
  ]
}
```

`product` is `cli` or `gui`; `runtime` is the .NET runtime identifier.
`scripts/publish.ps1` writes it from the files it just built.

## Order

1. `XlClean.Update`: manifest parsing, version comparison, bounded download,
   archive validation, installation identity, staged replacement and
   rollback, with tests that use an in-memory HTTP handler and temporary
   directories.
2. CLI: `xlclean upgrade [--check]` with its JSON document and help.
3. GUI: `--version` for the staged check, the startup check, the upgrade
   prompt and progress, restart into the new executable.
4. Release: manifest in `publish.ps1`, CI runs the new tests on Linux too.
5. README, skill installation reference, PLAN.

## Validation

The first release with this feature can only be checked as up to date. The
replacement path is exercised against a real release when the release after
it is published: install the earlier one, run `xlclean upgrade`, and verify
with `verify-windows-install.ps1`; open the earlier GUI and accept its
offer.
