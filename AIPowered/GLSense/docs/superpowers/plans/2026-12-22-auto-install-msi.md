# Plan: download and install a new MSI from Excel (OISR-23238)

Spec: `docs/superpowers/specs/2026-12-22-auto-install-msi-design.md`. Start point: `docs/autoinstallmsi.md`.
Branch: `11.1.3` (GLSense). XLEdge is phase 6, after GLSense is verified.

Rules for every task: build after each task (Debug, unsigned is fine); fix log entry in `CLAUDE.md` per phase with a
"Same-issue sweep:" line; no push without the developer's OK; no AI attribution in commits; say "the server" in
user text and Jira.

## Phase 0 - prerequisites (before any code)

- [ ] 0.1 Download endpoint exists: `{LoginUrl}/web/secure/addon-download?addonKey=GLSENSE|XLEDGE`. Still to confirm
      with the server team (spec "Server endpoints"): Bearer-token auth on `/web/secure`, response headers, 404 case,
      and how the installer details (releaseDate, version, size, sha256, selfInstall) are provided.
- [x] 0.2 (22-Dec: identical to GLSense - per-user, word count 10, adxregistrator /privileges=user, same two
      Upgrade rows, same cleanup action. Same fix applies.) Check XLEdge's installer the same way (Property, Upgrade, CustomAction tables, summary word count) and note
      the result in the spec. If it needs admin or differs, decide before phase 6.
- [x] 0.3 (`ExcelSmoke\Tools\FakeInstallerServer.ps1`, modes Normal / WrongSha / NoInfo / ServerOff / Truncate) Local fake server for testing: a folder + small `HttpListener` script under `ExcelSmoke\` that serves
      `addon-download` (and the installer details) from a local MSI (test-only, not in the product).

## Phase 1 - installer: same-version upgrade (option B)

Files: `GLSense\OrbitGLSenseSetups\fix_upgrade_table.ps1` (new), `OrbitGLSense.vdproj` PostBuildEvent, `docs/DEPLOYMENT.md`.

- [x] 1.1 Script (WindowsInstaller COM, `OpenDatabase(path, 1)`): Upgrade row with ActionProperty
      `PREVIOUSVERSIONSINSTALLED` -> Attributes |= 512 (VersionMaxInclusive); delete the row with
      `NEWERPRODUCTFOUND`; `Commit()`. Idempotent; prints the table before/after; fails the build on error.
- [x] 1.2 Run it in the PostBuildEvent after `adxpatch.exe` (the MSI is signed later by `sign_file.cmd`, so
      signing order stays right).
- [x] 1.3 DEPLOYMENT.md: full-release check "Upgrade table fixed" (read the table of the built MSI).
- [ ] 1.4 Verify on the VM (non-admin user). The 'new' MSI needs its own ProductCode and PackageCode (a test copy with
      both changed), otherwise msiexec treats it as the same product: install the current 11.1.3 MSI -> load once (Versions created) ->
      install the fixed 11.1.3 MSI with `msiexec /i` -> one product in Programs and Features, add-in loads, Version
      History kept, no UAC. Then force a failure (read-only file in TARGETDIR) -> old add-in still works (rollback).

## Phase 2 - updater program

Files: new project `GLSense.Updater` (WinForms, .NET 4.8.1, no NuGet), `GLSense.sln`, `GLSense.Addin.Core.csproj`
(ProjectReference so the exe lands in the core's bin and zip), `GLSense.Addin.Core\post_build.cmd` (sign the exe like
the core DLL).

- [x] 2.1 Args (`--msi Product=Path`, repeatable): `--msi` (1..2), `--excel-pids`, `--result`, `--started`, `--log-dir`, `--relaunch`. Writes
      `started.flag` as its first action.
- [x] 2.2 Wait window: "Waiting for Excel to close..." with Wait / Cancel; waits for every `EXCEL.EXE` in the
      current session (WTS session id); 10-minute timeout then asks; Cancel -> result `ExcelStillRunning`/`Cancelled`.
- [x] 2.3 Run `msiexec /i "<msi>" /passive /norestart /l*v "<log>"` per MSI; 1618 retry 3 x 20 s.
- [x] 2.4 Diagnosis (AppLocker 8004 only - Defender 1121 concerns Excel starting the updater, so the core checks it): map exit codes; read `Microsoft-Windows-AppLocker/MSI and Script` 8004 and
      `Microsoft-Windows-Windows Defender/Operational` 1121 since start time (ignore access errors); first
      `Error 1xxx` line from the log. Write `result.json` (`{ outcome, exitCode, msi, log, eventId, ruleId, when }`).
- [x] 2.5 (code done; real check needs a real MSI install -> VM, phase 5) `--relaunch`: start Excel via `ShellExecute("excel.exe")` after success.
- [x] 2.6 Self-check (20 checks, writes %TEMP%\GLSense.Updater.selftest.txt): a test mode `--self-test` that runs the exit-code mapping table and writes PASS/FAIL (no
      separate test project, matching the repo).
- [x] 2.7 (22-Dec, dev PC: missing MSI -> UpdaterError; real Excel open -> waits, Excel closed -> msiexec ran,
      invalid MSI -> 1620 InstallFailed; X while waiting -> Cancelled, no msiexec; screenshots reviewed. A real install
      and relaunch are left to the VM.) Verify: run it by hand with a fake MSI path, a real MSI, and an Excel that is kept open.

## Phase 3 - core: check, pre-checks, download, verify

Files (new, `GLSense.Addin.Core\Utilities\InstallerUpdate\`): `InstallerUpdateClient.cs` (info + download, uses the
existing HttpClient setup with `StrictCertificateValidator`, no proxy, Bearer token), `InstallerPreChecks.cs`,
`InstallerVerifier.cs` (SHA256 + WinVerifyTrust + signer name), `InstallerUpdateState.cs` (state.json, result.json),
`InstalledHost.cs` (host `InstallerRelease` via reflection-only read of GLSense.dll; per-user vs machine via `msi.dll`).

- [x] 3.1 Client: `GetInfoAsync(addonKey)` (installer details) -> null on 404/error (logged);
      `DownloadAsync(addonKey, info, progress, token)` from `web/secure/addon-download` to
      `GLSense_Logs\InstallerUpdate\`; size and SHA256 checked; partial file deleted on any failure.
- [x] 3.2 Pre-checks per spec part 1, each returning an outcome code + message; pure functions over values read
      from registry/env so they can be self-checked with a harness.
- [x] 3.3 Verifier: WinVerifyTrust (WTD_REVOKE_NONE, UI none), signer subject must contain "Orbit Analytics".
- [x] 3.4 (22-Dec: 44/44 checks on the built Debug DLL - pre-check table, live read of this PC, host InstallerRelease,
      verifier on the released signed MSI / unsigned Debug MSI / tampered / wrong sha / wrong size / missing / locked,
      state and result files, client against the fake server in every mode and with the server down.) Verify: reflection harness on the built DLL for pre-check mapping, verifier (signed / unsigned / tampered
      MSI), state round-trip.

## Phase 4 - core: prompt, start updater, quit Excel, show result

Files: `GLSense.Addin.Core\Utilities\PostLoginUpdateCheck.cs`, new `InstallerUpdate\InstallerUpdateFlow.cs`,
`AddinEntry.cs` (show `result.json` after start-up).

- [x] 4.1 `PostLoginUpdateCheck`: if `GetRequiredInstaller()` or the server date says a newer MSI exists and
      `state.json` doesn't suppress it -> `InstallerUpdateFlow.Offer(...)` instead of today's one-line message.
- [x] 4.2 New window `Views\GLInstallerUpdate.xaml(.cs)` (BaseWindow) with the four states of spec "User interface"
      (offer, download/check, can't install, saved). Render each state off-screen from the built DLL and review
      screenshots before wiring the flow.
- [x] 4.3 Download with the busy overlay step line ("Downloading: x of y MB"); then Download -> copy to the
      Downloads folder + "Open folder"; Install -> copy updater to temp, `Process.Start`, wait <= 15 s for
      `started.flag` (diagnose `BlockedByAsr` / `UpdaterBlocked` otherwise, Excel stays open), then Logout and
      `Application.Quit` on Excel's thread.
- [x] 4.4 "Copy details for IT" button on every blocked/failed message (clipboard + GLSense log).
- [x] 4.5 `AddinEntry.Initialize`: if `result.json` exists -> show its message once (after the ribbon is up), log,
      rename to `result-<date>.json`; update `state.json`.
- [x] 4.6 (22-Dec: the Reload window's "Needs installer of ..." rows and the Offline refusal stay as they are - they
      describe a DLL release; the installer itself is now offered by GLInstallerUpdate after login.) Same-issue sweep: every other place that tells the user to install an MSI (Reload window "Needs installer"
      rows, Offline refusal) -> point to the new flow or leave with reason.

## Phase 5 - VM test matrix (non-admin user, fake server from 0.3)

| # | Setup | Expected |
|---|---|---|
| 1 | Clean Windows/Office | Install in place, no UAC, Version History kept, result message on restart |
| 2 | Unsaved workbook, user cancels Save prompt | Excel stays, nothing lost, updater keeps waiting / Cancel |
| 3 | Two Excel windows + a hidden Excel (`CreateObject`) | Updater waits for all, then installs |
| 4 | GLSense + XLEdge both newer | Both installed in order (after phase 6) |
| 5 | `DisableMSI=2` / `DisableUserInstalls=1` | Pre-check message, Download only |
| 6 | Per-machine install (`ALLUSERS=1`) | `ManagedInstall` message |
| 7 | Defender ASR rule D4F940AB enabled (block) | `BlockedByAsr`, Excel not closed |
| 8 | AppLocker MSI deny rule | `InstallBlockedByPolicy` after msiexec 1625 |
| 9 | Tampered / truncated MSI from fake server | `VerificationFailed`, nothing run |
| 10 | Server down / 404 | Logged only, login continues |
| 11 | Forced install failure | `InstallFailed`, old add-in works (rollback) |
| 12 | `DisableInstallerUpdate=1` / `selfInstall:false` | `DisabledByOrganisation` |
| 13 | "Not now", log in again | No prompt for same MSI date; newer date prompts |

Record results in the fix log; clean `D:\VM-Out` after each run; VM off at the end.

## Phase 6 - XLEdge port

Same design in XLEdge BusinessLayers 11.1.3 (its own updater copy or shared exe - decide in 0.2), its installer
Upgrade-table fix, its post-login check, and the "install both" path from both sides. Follows AIPoweredXLEdge.md.

## Phase 7 - release

- The core + updater can go out DLL-only to existing hosts. The MSI the feature installs must be built after phase 1
  (its own Upgrade table decides the upgrade); the installed MSI's table doesn't matter. So: publish the core only
  together with, or after, the first fixed MSI on the server.
- Jira OISR-23238: comment with Dev / Support / QA notes, test matrix results.
