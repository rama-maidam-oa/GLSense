# Installer-aware add-in updates Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** The post-login update check, and the Reload window, tell the user whether to reload or to install a newer MSI.

**Architecture:** One hand-bumped installer date in `GLSenseSharedVersion.cs`. post_build.cmd copies it into every manifest as `requiresInstaller`. The host compares that date with its own and splits the newer releases into "reload" and "needs installer". A new `IRibbonController.GetRequiredInstaller()` lets the core show the installer message.

**Tech Stack:** C# .NET Framework 4.8.1, WPF, System.Text.Json, cmd/PowerShell build scripts.

**Spec:** `docs/superpowers/specs/2026-12-14-installer-aware-updates-design.md`

## Global Constraints

- Date format in the attribute and in manifests: `yyyy-MM-dd` (invariant). Display format: `dd-MMM-yyyy`.
- Attribute: `[assembly: AssemblyMetadata("InstallerRelease", "2026-12-11")]` (the value is the next MSI date; set it when that MSI is built).
- Manifest field name: `requiresInstaller`. Missing, blank or unparseable means "no requirement" (log at debug).
- Never add fields to `VersionInfo` (it crosses the AppDomain boundary); read `requiresInstaller` from raw JSON.
- A failed check never stops login: log, then continue to the broadcast.
- Calls into `IRibbonController` members added after 11.1.3's first release are wrapped in try/catch (MissingMethodException from an older host).
- Commit messages: plain, no Co-Authored-By / Claude trailer (user's global rule).
- Build: `"C:\Program Files\Microsoft Visual Studio\2022\Community\MSBuild\Current\Bin\MSBuild.exe" GLSense.sln /p:Configuration=Debug /p:SignAssembly=false /p:RegisterForComInterop=false` → 0 errors.

## Review Focus

1. Host has no `InstallerRelease` attribute (older or hand-built DLL) → treat installed date as `DateTime.MinValue`: every entry with a requirement needs an installer, entries without one are compatible. Test in Task 1.
2. Mixed list: a compatible newer zip and a newer zip needing an installer → installer message only, no reload. Test in Task 2.
3. Index entry without `folderName` → no requirement read for it (it can't be downloaded anyway). Test in Task 1.
4. manifest.json written as an array (post_build) or a single object (server per-version manifest) → both read. Test in Task 1.
5. Reload window Online list where every newer row needs an installer → no selectable row, step log says why. Checked by hand in Task 3.

---

### Task 1: Read the installer date and the manifest requirement

**Files:**
- Modify: `GLSenseSharedVersion.cs` (add the attribute)
- Create: `GLSense.Shared/InstallerRelease.cs`
- Create: `GLSense/Views/InstallerRequirement.cs`
- Modify: `GLSense.Shared/GLSense.Shared.csproj`, `GLSense/GLSense.csproj` (`<Compile Include>`; old-style csproj, no globbing)
- Test: `GLSense/Tests/InstallerRequirementCheck.ps1` (loads the built DLLs, asserts, exits 1 on the first failure)

**Interfaces:**
- Produces:
  - `GLSense.Shared.InstallerRelease.Read(Assembly assembly) : DateTime?` (the `InstallerRelease` metadata parsed as `yyyy-MM-dd`, null if missing/unparseable)
  - `GLSense.InstallerRequirement.TryParse(string text) : DateTime?`
  - `GLSense.InstallerRequirement.ReadIndex(string indexJson) : Dictionary<string, DateTime>`: key = `folderName` (OrdinalIgnoreCase), only entries that have both `folderName` and a parseable `requiresInstaller`. Invalid JSON → empty.
  - `GLSense.InstallerRequirement.ReadManifest(string manifestJson) : DateTime?`: object or array; for an array, the latest requirement among its entries.
  - `GLSense.InstallerRequirement.Display(DateTime date) : string` → `dd-MMM-yyyy` (InvariantCulture)

- [ ] **Step 1: Write the failing check script.** Asserts, using `Add-Type -Path` on `GLSense\bin\Debug\GLSense.Shared.dll` and `GLSense.dll`:
  - `TryParse("2026-12-11")` = 11-Dec-2026; `TryParse("")`, `TryParse("11/12/2026")`, `TryParse($null)` = null
  - `ReadIndex('[{"folderName":"v11.1.3_A","requiresInstaller":"2026-12-01"},{"folderName":"v11.1.3_B"},{"requiresInstaller":"2026-12-11"}]')` → 1 entry, key `V11.1.3_a` matches (case-insensitive), value 01-Dec-2026
  - `ReadIndex('not json')` → 0 entries
  - `ReadManifest('[{"requiresInstaller":"2026-12-01"},{"requiresInstaller":"2026-12-11"}]')` = 11-Dec-2026; `ReadManifest('{"requiresInstaller":"2026-12-11"}')` = 11-Dec-2026; `ReadManifest('[{"version":"11.1.3"}]')` = null
  - `InstallerRelease.Read([GLSense.InstallerRequirement].Assembly)` = 11-Dec-2026 (the attribute value)
  - `Display(11-Dec-2026)` = `11-Dec-2026`
- [ ] **Step 2: Run it; expected to fail.** `powershell -NoProfile -File GLSense\Tests\InstallerRequirementCheck.ps1` → type not found.
- [ ] **Step 3: Add the attribute and both classes** with the signatures above. Use `JsonDocument`; property names matched case-insensitively like `OnlineReleaseFilter.IsReleased`.
- [ ] **Step 4: Build, run the script; expected PASS.**
- [ ] **Step 5: Commit** `GLSense: Installer release date and manifest requiresInstaller reader`.

### Task 2: Post-login check decides between reload and installer

**Files:**
- Modify: `GLSense/OnlineUpdateCheck.cs` (`FindNewerReleaseAsync`)
- Modify: `GLSense/Views/OnlineReleaseRow.cs`
- Modify: `GLSense/AddinModule.cs` (`FindNewerAddinRelease`, new `GetRequiredInstaller`)
- Modify: `GLSense/RibbonController.cs`, `GLSense.Contracts/IRibbonController.cs`
- Modify: `GLSense.Addin.Core/Utilities/PostLoginUpdateCheck.cs`
- Test: extend `GLSense/Tests/InstallerRequirementCheck.ps1`

**Interfaces:**
- Consumes: Task 1's `InstallerRelease.Read`, `InstallerRequirement.ReadIndex`, `Display`.
- Produces:
  - `OnlineReleaseRow.RequiredInstaller : DateTime?` (set only when newer than the installed date); `NeedsNewerInstaller => RequiredInstaller.HasValue`; `IsSelectable` also requires `!NeedsNewerInstaller`; `StatusText` → `"Needs installer of " + Display(RequiredInstaller)` when set (checked before "Currently loaded"/"Already downloaded").
  - `InstallerRequirement.Apply(IEnumerable<OnlineReleaseRow> rows, Dictionary<string, DateTime> requirements, DateTime installed) : void`
  - `OnlineUpdateCheck.FindNewerReleaseAsync(...) : Task<UpdateCheckResult>`, where `internal sealed class UpdateCheckResult { OnlineReleaseRow Reload; DateTime? RequiredInstaller; }` (same file). Newer rows (existing date rule) needing an installer → `RequiredInstaller` = the latest of their dates, `Reload` = null. Otherwise `Reload` = the newest row, as today.
  - `IRibbonController.GetRequiredInstaller() : string`: the `dd-MMM-yyyy` text from the last `FindNewerAddinRelease` call, or null. Comment it as added after 11.1.3's first release.

- [ ] **Step 1: Extend the check script:**
  - `Apply` with installed 01-Dec: a row with requirement 11-Dec → `NeedsNewerInstaller`, `IsSelectable` false, `StatusText` "Needs installer of 11-Dec-2026"
  - a row with requirement 01-Dec → not flagged
  - a row with no key in the dictionary → not flagged
  - installed `DateTime.MinValue` → the 01-Dec row is flagged too
- [ ] **Step 2: Run it; expected FAIL** (`Apply` missing).
- [ ] **Step 3: Implement `Apply`, the row members and `UpdateCheckResult`.** In `FindNewerReleaseAsync`, after `Classify`, call `Apply(rows, ReadIndex(listJson), InstallerRelease.Read(typeof(AddinModule).Assembly) ?? DateTime.MinValue)`.
- [ ] **Step 4: `AddinModule.FindNewerAddinRelease`:** reset `_requiredInstaller` (string) with `_newerRelease`. When the result has `RequiredInstaller`, store `Display(...)`, log `Post-login update check: a release needs installer of {date} (installed {date}).`, return null. `GetRequiredInstaller()` returns the field. Wire it through `RibbonController` and `IRibbonController`.
- [ ] **Step 5: `PostLoginUpdateCheck`.** After both checks, read `host.GetRequiredInstaller()` inside the existing `Ask` wrapper (MissingMethodException → null). In `AfterCheck`, when it's set:
  - show the spec's installer message (`CommonFunctions.GLSenseMessage`, `MessageBoxImage.Information`, exact text with the date);
  - then call `Prompt(null, xledge)`, so an XLEdge update is still offered alone;
  - then the broadcast as today.
- [ ] **Step 6: Build (0 errors), run the script; expected PASS.**
- [ ] **Step 7: Commit** `GLSense: Post-login check asks for the new installer when a release needs it`.

### Task 3: Reload window, post_build and docs

**Files:**
- Modify: `GLSense/Views/GLReloadSourcePicker.xaml.cs` (Online load ~line 492, `ValidateCandidateAsync` ~line 359)
- Modify: `GLSense.Addin.Core/post_build.cmd` (STEP 4 manifest)
- Modify: `docs/DEPLOYMENT.md`, `CLAUDE.md` (new fix-log section)

**Interfaces:**
- Consumes: Tasks 1-2 (`Apply`, `ReadIndex`, `ReadManifest`, `InstallerRelease.Read`, `Display`, `NeedsNewerInstaller`).

- [ ] **Step 1: Online list.** After `Classify`, call `Apply` with the same arguments as Task 2. If any row `NeedsNewerInstaller`, add a step log line: `{n} newer release(s) need a newer GLSense installer and can't be loaded with Reload.`
- [ ] **Step 2: Offline.** In `ValidateCandidateAsync`, after the checksum, read `ReadManifest(File.ReadAllText(manifestPath))`. If it's later than the installed date, call `LogWarning("This version needs the GLSense installer of {date}. Close Excel and install it from the environment.")` and return.
- [ ] **Step 3: post_build.cmd.** Read the date before STEP 4:
  `powershell -NoProfile -Command "(Select-String -LiteralPath '%SOLUTION_DIR%\GLSenseSharedVersion.cs' -Pattern '\"InstallerRelease\",\s*\"(\d{4}-\d{2}-\d{2})\"').Matches[0].Groups[1].Value" > temp`, then `set /p`, the same temp-file pattern as RELEASE_DATE.
  Add `echo     "requiresInstaller": "%INSTALLER_RELEASE%",` after `"release"`. If the value is empty, echo a WARNING and leave the line out (an empty value would mean "no requirement" anyway).
- [ ] **Step 4: Build Debug**; open `GLSense.Addin.Core\SetupFiles\Debug\Manifest\manifest.json` and check that it has `"requiresInstaller": "2026-12-11"` and parses (`Get-Content ... | ConvertFrom-Json`).
- [ ] **Step 5: DEPLOYMENT.md.** In the full-release steps, before the build: "Set `InstallerRelease` in `GLSenseSharedVersion.cs` to the MSI's date (the same date as `<release_date>` in step 13)." Add one line to the DLL-only steps: "Don't change `InstallerRelease`."
- [ ] **Step 6: CLAUDE.md** new section with the rule, the files, the transition risk and the open items from the spec.
- [ ] **Step 7: Manual check (Excel, QA02).** Use a server index with two newer entries. Log in and check:
  - requirement = installed date → reload prompt;
  - requirement later than the installed date → installer message, then the broadcast;
  - the Reload window's Online list shows that row as "Needs installer of ..." and disabled.
  Also check an MSI install over the previous MSI (spec Open item 1) and adjust the message wording if an uninstall is needed.
- [ ] **Step 8: Commit** `GLSense: Reload window and build mark releases that need a newer installer`.
