# Download and install a new add-in installer (MSI) from Excel

Date: 22-Dec-2026. Jira: OISR-23238. Scope: GLSense 11.1.3 first, then XLEdge (separate repo, own port).
Status: **design agreed, development not started.** Start point: `docs/autoinstallmsi.md`.

**Both products work the same way.** GLSense and XLEdge must behave identically: same prompt and buttons, same
pre-checks, blockers, outcome codes and messages (only the product name differs), same server endpoints
(`addonKey=GLSENSE|XLEDGE`), same updater behaviour, same installer Upgrade-table fix, same state/result files and the same
"Copy details for IT" text. Wherever this document says GLSense, the XLEdge port does the same with its own names. Any
difference found while porting (for example in XLEdge's installer tables) is decided and written here, not left to
drift.

## Problem

Fixes to the core DLLs reach users with Reload (Online). Changes to the shell (GLSense.dll, loader, contracts, installer)
need a new MSI, and today the user has to find it, uninstall the old add-in and install the new one by hand. Since
OISR-23149 (fix log 158) the add-in already knows after login that a newer installer is needed; it only shows a message.

## Facts this design rests on (checked on the built 11.1.3 MSI, 22-Dec-2026)

| Fact | Where it comes from | Consequence |
|---|---|---|
| Per-user install: `InstallAllUsers = FALSE`, no `ALLUSERS`, `TARGETDIR = [LocalAppDataFolder][Manufacturer]\[ProductName]` | `OrbitGLSense.vdproj`, Property table | No admin rights needed to install |
| Summary-info word count = 10 (compressed + "no elevation") | `adxpatch /UAC=Off` in the setup PostBuildEvent | No UAC prompt |
| `adxregistrator.exe /install="GLSense.dll" /privileges=user`, custom action type 1042 (deferred, impersonated) | CustomAction table | Registration runs as the user |
| Upgrade table: row 1 VersionMax 11.1.3, attributes 0 (exclusive) -> PREVIOUSVERSIONSINSTALLED; row 2 VersionMin 11.1.3, attributes 258 (detect only, inclusive) -> NEWERPRODUCTFOUND -> `ERRCA_CANCELNEWERVERSION` | Upgrade / CustomAction tables | A new 11.1.3 MSI **refuses** to install over an installed 11.1.3 ("a newer version is already installed"). This is why full releases need uninstall + install today. |
| `RemoveExistingProducts` at 6550, before `InstallFinalize` 6600 | InstallExecuteSequence | Once the Upgrade table removes the old product, the removal is inside the install transaction: a failure rolls back both |
| Uninstall cleanup custom action: condition `REMOVE="ALL" AND NOT UPGRADINGPRODUCTCODE` | fix log 62 / 73 | A major upgrade keeps `AddinCore\` (Versions, ReleaseHistory.json); a plain uninstall deletes it |
| MSI size ~11 MB (XLEdge ~9 MB) | built MSIs | Download is quick; no resume needed |
| XLEdge's MSI (16-Dec-2026 build) has the same settings: per-user, word count 10, `/privileges=user`, same two Upgrade rows, same cleanup action | XLEdge Upgrade / CustomAction tables | Same fix and same flow for both products |
| `GLSense.dll` is loaded by every running Excel | add-in architecture | Excel must have exited before msiexec runs |

## Decisions

1. **Same-version upgrade (option B).** After the MSI build and before signing, a script edits the MSI's Upgrade table:
   row 1 gets `VersionMax` inclusive (attribute 512), row 2 (NEWERPRODUCTFOUND) is deleted. One `msiexec /i` then
   replaces the installed product in one transaction. Rejected: uninstall-then-install (not atomic, loses Version
   History); bumping the third version number per MSI (changes the product version users and support see).
   The new MSI's own table decides the upgrade, so this works over every existing install from the first fixed MSI.
2. **Feature lives in the core (GLSense.Addin.Core)**, so it reaches every installed 11.1.3 host with a DLL-only
   release. No new `IGLSenseAddin` member; the existing `IRibbonController.GetRequiredInstaller()` stays the trigger
   (older hosts throw MissingMethodException - already caught by `PostLoginUpdateCheck`).
3. **Separate updater program** `GLSense.Updater.exe` (small, signed, no dependencies beyond .NET 4.8.1), shipped
   inside the core zip. The core copies it to a per-user temp folder before starting it (the zip folder may be
   replaced by the install).
4. **Excel is never killed.** The core asks Excel to quit (`Application.Quit`); unsaved-workbook prompts are Excel's.
   If the user cancels, Excel stays and the updater keeps waiting.
5. **Never quit Excel before the updater is confirmed running.** The updater writes a "started" file first; the core
   waits up to 15 s for it. If it never appears, nothing is closed and the user gets the "blocked" message.
6. **Every blocked case falls back to Download only** and a "Copy details for IT" text. No silent retries.
7. **No admin path.** Anything that needs admin rights (prerequisites, per-machine install, policy) is reported, not worked around.

## Server endpoints

### Download (built by the server team, 22-Dec-2026)

`GET {LoginUrl}/web/secure/addon-download?addonKey=GLSENSE` (XLEdge: `addonKey=XLEDGE`). `LoginUrl` already ends at
`/reporting`, e.g. `https://orbit.orbqa02.orbit8.com/reporting/web/secure/addon-download?addonKey=GLSENSE`.
Returns the MSI the server currently publishes for that add-in. Without a login it answers HTTP 401 (JSON) - checked
22-Dec-2026 on orbqa02.

To confirm with the server team before coding:
- **Authentication:** the add-in only has the login Bearer token (as for `/rest/secure/...`). Does `/web/secure/...`
  accept `Authorization: Bearer <token>`, or does it need the browser session cookie?
- **Response:** `Content-Type` (`application/octet-stream` / `application/x-msi`), `Content-Disposition` file name,
  `Content-Length`. HTTP status when no MSI is published for that key (404 expected).

### Installer details (still needed - not part of the download endpoint yet)

The add-in must know whether the published MSI is newer **before** downloading 11 MB at every login. Needed per
add-in: `releaseDate` (yyyy-MM-dd, = `<release_date>` in orbit-artifacts.xml and `InstallerRelease` in the build),
`version`, `size`, `sha256`, and optionally `selfInstall` (false = the server turns installing off; Download stays).
Any of these forms works; ask the server team which one they prefer:
- a small JSON endpoint, e.g. `GET {LoginUrl}/web/secure/addon-download/info?addonKey=GLSENSE` with
  `{ "fileName", "version", "releaseDate", "size", "sha256", "selfInstall" }`;
- or the same fields as response headers on a `HEAD` request to the download URL
  (e.g. `X-Release-Date`, `X-Version`, `X-SHA256`, `Content-Length`).

Until this exists, the add-in decides "newer installer needed" only from the existing OISR-23149 check
(`GetRequiredInstaller()`, i.e. a newer DLL release on the server needs a later MSI). That misses an MSI that is
published without a newer DLL release.

Checks stay in the add-in either way: size, SHA256 when the server sends it, and the Authenticode publisher
"Orbit Analytics" (always, even without SHA256). The server never needs to check the hash.

## Flow

1. **Trigger.** After login, `PostLoginUpdateCheck` gets `GetRequiredInstaller()` (a newer zip needs a later MSI).
   New: also read the installer details (see "Server endpoints"); if their `releaseDate` is later than the installed host's `InstallerRelease`, an
   installer update exists even when no zip asks for it. Not found / error -> log only; login continues.
2. **Pre-checks** (section "Blockers", part 1). A blocking pre-check -> prompt offers only Download + Not now, with the reason.
3. **Prompt** (GLMessageWindow, custom captions): "A new GLSense installer is available (released dd-MMM-yyyy)."
   Buttons: **Download and Install** / **Download** / **Not now**. If XLEdge also has one: "Install both" is the
   install button text and the updater installs both, one after the other.
4. **Download** to `%LOCALAPPDATA%\ORBIT\Excel_Logs\GLSense_Logs\InstallerUpdate\<fileName>` with a busy overlay and
   progress (MB). Verify: size, SHA256, Authenticode valid with signer "Orbit Analytics" (same publisher check as our
   DLLs). Any failure -> delete the file, message, stop.
5. **Download** button: copy the verified file to the user's Downloads folder, show "Saved to ... [Open folder]". Done.
6. **Download and Install**:
   1. Copy `GLSense.Updater.exe` to `InstallerUpdate\updater\`, start it with:
      `--msi "GLSense=<path>" [--msi "XLEdge=<path>"] --excel-pids <pid list> --result "<result.json>" --started "<started.flag>" --log-dir "<dir>" [--relaunch]`
   2. Wait <= 15 s for `started.flag`. Missing -> blocked by security software (see diagnosis), stop, Excel stays.
   3. `Application.Quit` (no Logout first: Logout also logs XLEdge out and shows a message; closing Excel normally doesn't
      log out either, and the server session expires as usual).
   4. Updater: window "Waiting for Excel to close..." (Wait / Cancel). Waits until **all** `EXCEL.EXE` of this user
      session have exited (not only the listed PIDs - hidden instances load the add-in too). Timeout 10 min, then asks.
   5. Updater: for each MSI, `msiexec /i "<msi>" /passive /norestart /l*v "<log>"`. 1618 -> retry 3x 20 s apart.
   6. Updater: reads event logs for its diagnosis, writes `result.json`, optionally starts Excel (`--relaunch`).
7. **Next Excel start** (`AddinEntry.Initialize`, after the ribbon is up): if `result.json` exists, show the outcome
   message once, log it, move it to `result-<date>.json`.
8. **Remember the outcome** in `InstallerUpdate\state.json` (`{ msiReleaseDate, outcome, when }`): after "Not now",
   "Download only" (outcome `Downloaded`) or a policy/security block, the next logins for the **same** MSI date show no prompt (the old one-line installer
   message instead). A newer MSI date prompts again. The Version History / Reload window keeps working as today.

## User interface

One dedicated window replaces message boxes for this feature: `GLInstallerUpdate` (core, `BaseWindow`, same theme,
icons and button styles as the other GLSense windows). The updater has its own small window. Same layout in XLEdge,
only the product name differs. Text is plain language: no internal names, codes or paths in the main text (they go
to "Details for IT").

### 1. Offer (after login)

```
+--------------------------------------------------------------+
| (i) A new GLSense installer is available                     |
|                                                              |
|   Installed:  11.1.3  (14-Dec-2026)                          |
|   Available:  11.1.3  (22-Dec-2026)       11 MB              |
|                                                              |
|   What happens if you install now                            |
|   1. The installer is downloaded and checked.                |
|   2. Excel closes. You are asked to save any open work.      |
|   3. GLSense is updated. No administrator rights needed.     |
|   4. Excel opens again.                                      |
|                                                              |
|   [x] Reopen Excel when the update is finished               |
|   [ ] Also update XLEdge (22-Dec-2026)   <- only if newer    |
|                                                              |
|  [ Download and Install ]  [ Download only ]  [ Not now ]    |
+--------------------------------------------------------------+
```

- Default button: Not now (nothing happens by accident). Esc = Not now.
- If a pre-check blocks installing: the steps list is replaced by the "Can't install on this computer" panel (3),
  and only Download only / Not now are shown.
- The Shared / VDI warning is a yellow line above the buttons; installing stays allowed.

### 2. Download and check (same window)

```
|   Downloading the installer...     6.2 of 11.0 MB  [=====   ] |
|   Checking the installer...        done                       |
|                                              [ Cancel ]       |
```

Then:
- **Download only:** "Installer saved to Downloads\OrbitGLSense.msi. Double-click it after closing Excel."
  Buttons: [Open folder] [Close].
- **Download and Install:** "Excel will now close. Save your work when asked." [Continue] [Cancel].
  Only after Continue is the updater started; Excel closes after the updater has confirmed it is running.

### 3. Can't install on this computer

```
| (!) GLSense can't be updated from Excel on this computer     |
|                                                              |
|   Why: Your company's security settings stop Excel from      |
|        starting the installer.                               |
|   What to do: Install it yourself from the saved file, or    |
|        send the details below to your IT team.               |
|                                                              |
|   Installer: Downloads\OrbitGLSense.msi                      |
|                                                              |
|  [ Open folder ]  [ Copy details for IT ]  [ Close ]         |
```

"Why" and "What to do" come from the outcome code (table in "Blockers"). "Copy details for IT" puts the full details
text on the clipboard and shows "Copied".

### 4. Updater window (while Excel is closed)

```
+----------------------------------------------+
| Updating GLSense                             |
|                                              |
|  v  Excel closed                             |
|  >  Installing GLSense...   [=====      ]    |
|     Installing XLEdge                        |
|     Reopening Excel                          |
|                                              |
|                               [ Cancel ]     |
+----------------------------------------------+
```

- While waiting: "Waiting for Excel to close. Save your work in Excel if it asks." with the count of Excel windows
  still open; [Cancel] stops the update (nothing installed).
- Cancel is disabled once msiexec has started (Windows Installer's own progress bar shows; it can roll back itself).
- On failure the window shows the same "Why / What to do" panel as (3) and keeps the installer file.

### 5. Result after Excel reopens

A short message once, after the ribbon is up:
- success: "GLSense was updated to the installer of 22-Dec-2026."
- failure / blocked: the panel from (3) with that outcome's text.

## Blockers

### Part 1 - checked before trying (no admin needed to read)

| Blocker | Detection | Outcome code | Message |
|---|---|---|---|
| Customer turned it off | `HKLM\SOFTWARE\Policies\Orbit Analytics\GLSense` `DisableInstallerUpdate=1` (also HKCU), or server `selfInstall:false` | `DisabledByOrganisation` | "Your organisation manages GLSense updates. Contact your IT team." Download only. |
| Installed per-machine by IT | `MsiEnumRelatedProducts(upgradeCode)` + `MsiEnumProductsEx` -> context MACHINE or USERMANAGED | `ManagedInstall` | "GLSense was installed by your IT team. Updates must come from them too." Download only. |
| Not installed with the MSI (no product with this UpgradeCode, e.g. a developer registration) | same calls find nothing | `NotInstalledByInstaller` | Download only. If msi.dll can't be asked at all, installing stays allowed. |
| Windows Installer off | `HKLM\SOFTWARE\Policies\Microsoft\Windows\Installer` `DisableMSI` 1/2, `DisableUserInstalls` 1 | `InstallerDisabledByPolicy` | "Your company's settings don't allow you to install software. Contact your IT team." Download only. |
| Prerequisite missing | .NET `Release` < 533320 (the MSI's own launch condition). VSTO runtime not checked: the add-in is an Add-in Express COM add-in and the MSI doesn't require it | `PrerequisiteMissing` | "This update needs a Windows component that only an administrator can install." Download only. |
| Low disk space | < 3 x MSI size free on the LocalAppData drive | `LowDiskSpace` | "Not enough free disk space to install the update." |
| Shared / VDI session | `SESSIONNAME` starts with `ICA`, or `HKLM\SOFTWARE\Citrix\VirtualDesktopAgent` exists (a plain remote desktop to the user's own PC is not counted) | warning only | "In shared environments updates are usually installed by IT." Install still allowed. |

### Part 2 - diagnosed after a failure

| Where | Evidence | Outcome code | Message |
|---|---|---|---|
| Download | HTTP status / network exception | `DownloadFailed` | "Could not reach the server to download the update." |
| File gone / locked / hash changed after writing | re-read + hash | `QuarantinedBySecurity` | "Security software on this computer removed the update file. Ask IT to allow it." |
| Signature / hash wrong | WinVerifyTrust / SHA256 | `VerificationFailed` | "The update file failed its security check and was not installed." |
| `Process.Start` of the updater throws | Win32Exception + Defender Operational event 1121 (ASR rule `D4F940AB-401B-4EFC-AADC-AD5F3C50688A`) in the last minute | `BlockedByAsr` | "Your company's security settings stop Excel from starting the installer. Install it from [folder] or contact IT." |
| Updater started but no `started.flag` in 15 s | flag missing; AppLocker EXE event 8004 / Code Integrity 3077 if readable | `UpdaterBlocked` | "Something on this computer blocked the update installer, probably security software. Install manually or contact IT." |
| Excel does not exit | timeout in the updater | `ExcelStillRunning` | "Excel is still running. Close all Excel windows to continue." (Wait / Cancel) |
| msiexec 1625, AppLocker "MSI and Script" event 8004 | exit code + event | `InstallBlockedByPolicy` | "Installing software is blocked by your company's policy. Contact your IT team." |
| msiexec 1618 | exit code (after retries) | `InstallerBusy` | "Another installation is in progress. Try again later." |
| msiexec 1602 | exit code | `Cancelled` | no error message |
| msiexec 1603 / other | exit code + first `Error 1xxx` / `Return value 3` lines of the log | `InstallFailed` | "The update could not be installed. Nothing was changed." + log path |
| msiexec 0 / 3010 | exit code | `Installed` / `InstalledRestartNeeded` | "GLSense was updated." / "... Restart Windows to finish." |
| anything else | - | `Unknown` | generic + details |

**Copy details for IT** (also written to the GLSense log): product, MSI version + release date, file path, SHA256,
publisher, outcome code, exit code, rule ID / event ID, MSI log path, Windows version, user context (per-user).

## Limitations (accepted)

- Excel must close; workbooks are not reopened in the first version.
- Silent blocks by third-party security software can only be reported as "something blocked it".
- Event-log reading may be restricted; only the specific wording is lost.
- Non-persistent VDI: a per-user install may be lost at logoff.
- The server becomes a channel for an installer; TLS (`StrictCertificateValidator`), SHA256 and publisher checks are mandatory.
- Option B allows an older same-version MSI to replace a newer one; the add-in only offers a newer `releaseDate`.
- The updater costs one signature per release in which it changes.
- Hosts older than the 14-Dec-2026 MSI (no `GetRequiredInstaller`) get only the server-date check (step 1, new part).
  The core reads the installed host's `InstallerRelease` from `GLSense.dll` next to `AddinCore\` (reflection-only,
  `CustomAttributeData`); a host without the attribute is older than every MSI that has this feature.

## Out of scope

Installing prerequisites, upgrading per-machine installs, bypassing any policy, reopening workbooks. XLEdge is not out
of scope: it gets the same behaviour, ported after GLSense is verified (plan phase 6).
