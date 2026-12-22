# GLSense / XLEdge (AIPowered) – deploying to ORBIT

How to deploy AIPowered GLSense and XLEdge to the orbitbootapp branches (first done for 11.1.3 on 05-Nov-2026). Follow the steps in order.

A deployment isn't just an MSI copy any more. Each add-in has two parts on the server:

- **The MSI**, for new installs. It contains the first core (zip + `manifest.json`).
- **The update files**, for users who already have the add-in (Online Reload). These are served by `OrbitAddonsController`
  (`/rest/secure/orbit-addons/...?type=glsense|xledge`).

## Release types

| Type | When | What goes to orbitbootapp |
|---|---|---|
| **Full release** | The shell changed (`GLSense.dll`/`XLEdge.dll`, loader, contracts, installer), or this is a new product version | Signed MSI + `orbit-artifacts.xml` version and date + update files |
| **DLL-only release** | Only the core changed (`*.Addin.Core`) | Update files only: the new release folder, with its `manifest.json` entry **appended** to the history file. The MSI and `orbit-artifacts.xml` stay as they are (step 13). |

## Folder layout on the server (orbitbootapp)

```
orbit-app/ORBIT_HOME/download-artifacts/
├── orbit-artifacts.xml                      <version> and <release_date> per product
└── addons/
    ├── glsense/
    │   ├── OrbitGLSense.msi
    │   └── updates/
    │       ├── glsenseManifests.json        full history: one entry per release, appended
    │       └── <folderName>/                e.g. v11.1.3_2026-11-05T16-10-00
    │           ├── manifest.json
    │           └── <fileName>               e.g. v11.1.3_2026-11-05T16-10-00.zip
    └── xledge/
        ├── OrbitXLEdge.msi
        └── updates/
            ├── xledgeManifests.json
            └── <folderName>/
                ├── manifest.json
                └── <fileName>
```

- The history file name is `<type>Manifests.json`, with this exact case. The server only serves releases listed in it.
- `<folderName>` and `<fileName>` must match the release's `manifest.json` exactly.
- Each history entry is that release's `manifest.json` entry, copied as is.
- **`release` flag:** builds write `"release": true`. Online Reload shows only entries whose `release` is true, `"TRUE"`, blank or missing. When several fix builds are published before users get one, set the earlier entries to `false` in the history file, so only the latest is offered.
- `ORBIT_HOME` is gitignored, so new files must be added with `git add -f`.

## Repos and paths

| | GLSense | XLEdge |
|---|---|---|
| Repo / branch | `D:\SQLLite_Test\GLSense`, branch `11.1.3` | `D:\SQLLite_Test\XLEdge\BusinessLayers\11.1.3`, branch `11.1.3` |
| Solution | `AIPowered\GLSense\GLSense.sln` | `AIPowered\XLEdge\XLEdge.sln` |
| Release text | `GLSense.Addin.Core\ReleaseNotes.txt` line 1 | `XLEdge.Addin.Core\ReleaseNotes.txt` line 1 |
| Manifest + zip | `GLSense.Addin.Core\SetupFiles\Release\Manifest\` | `XLEdge.Addin.Core\SetupFiles\Release\Manifest\` |
| MSI | `GLSense\OrbitGLSenseSetups\Release\OrbitGLSense.msi` | `XLEdge\OrbitXLEdgeSetups\Release\OrbitXLEdge.msi` |
| Signing script | `AIPowered\GLSense\sign_file.cmd` | `AIPowered\XLEdge\sign_file.cmd` (gitignored; copy of GLSense's) |
| Archive | `D:\Orbit Excel Add-ons\Setup Files\GLSense\<version>\` | `D:\Orbit Excel Add-ons\Setup Files\XLEdge\<version>\` |

orbitbootapp `development` = `D:\projects\deveelopmet\orbitbootapp`.

## Steps

### A. Prepare (GLSense and XLEdge repos)

1. List the OISR tickets in this release for each add-in.
2. **Release text:** put the tickets on line 1 of each `ReleaseNotes.txt`, as `OISR-NNNNN: <short summary>`, separated by `; `. This becomes the manifest's `notes`, which every customer sees in Version History and the Online list (OISR-22872). So **don't paste the Jira title**: write a short, plain summary of what changed for the user, with no customer names or codes (e.g. "AVX"), no version prefixes ("11.1.1 -") and no internal terms (AppDomain, Addin.Core).
3. Version and commit date:
   - Check the version: `GLSenseSharedVersion.cs` / `XLEdgeSharedVersion.cs`.
   - XLEdge: set `XLEdgeAppConstants.DefaultCommitDate` to the release day.
   - AIPowered GLSense has no commit-date constant (it shows the build's `releaseDate`).
   - **Full release only (OISR-23149):** set `InstallerRelease` in `GLSenseSharedVersion.cs` / `XLEdgeSharedVersion.cs` to the MSI's date (`yyyy-MM-dd`, the same day as `<release_date>` in step 13). Every zip built after that records it as `requiresInstaller`. After login, a GLSense installed from an older MSI tells the user to install the new MSI instead of offering Reload. **DLL-only release: don't change it.** If it is forgotten, the new MSI and the old one share a date, and users on the old MSI are offered zips that may need the new host. See `docs/superpowers/specs/2026-12-14-installer-aware-updates-design.md`.
4. Commit and push both branches. The HEAD at build time is the build commit you quote in Jira.

### B. Build (Release)

#### Keys and certificates (build machine)

A build uses two kinds of signing. Neither needs an administrator shell: both work the same in a normal and in an elevated PowerShell, as long as it runs as the developer's own Windows user.

| What | Used for | Where it comes from |
|---|---|---|
| **Strong-name keys** (`.snk`) | Assembly identity of every DLL (Debug and Release) | **In the repo**, next to each project: `GLSense\GLSense.snk`, `GLSense.Contracts\GLSense.Contracts.snk`, `GLSense.Shared\GLSense.Shared.snk`, `GLSense.Loader.Core\GLSense.Loader.Core.snk`; XLEdge's `XLEdge*\*.snk`. Nothing to install, no password. MSBuild reads the file directly. |
| **Authenticode certificate** (DigiCert KeyLocker, Orbit Analytics, thumbprint `699E762289B0C51419206A0CA3A2591E6BBC1FD2`) | Publisher signature on DLLs and MSIs (Release only, via `sign_file.cmd`) | Set up once per developer machine. See the list below. |

Authenticode setup:
- **Windows SDK**, which provides `signtool.exe`. `sign_file.cmd` finds the newest installed version.
- **DigiCert KeyLocker Tools**, installed at `C:\Program Files\DigiCert\DigiCert Keylocker Tools\`. This gives the `DigiCert Signing Manager KSP` and the certificate file `orbit_analytics_inc_1272019481_New.p7b`.
- **DigiCert KeyLocker credentials** as the developer's **user** environment variables `SM_API_KEY`, `SM_HOST`, `SM_CLIENT_CERT_FILE`, `SM_CLIENT_CERT_PASSWORD` and the other `SM_*` values. They come from the company's DigiCert account.
  - These are user variables, so an elevated shell started by the same user sees them too.
  - Never commit them or put them in a script.
- The key container name and its KSP password are in `sign_file.cmd`, which is shared by both add-ins.
- XLEdge uses a gitignored copy of `sign_file.cmd` at `AIPowered\XLEdge\` (see below).

Each signing call uses up a DigiCert signing operation, so build in **Debug** for routine work and in **Release** only for a real release.

#### Sign only what ships (DigiCert signature quota)

The KeyLocker certificate (order `1272019481`) has a fixed pool of signatures: 1,000, topped up only by buying another 1,000. On 18-Dec-2026 only 87 were left. Every `signtool sign` call counts, including a retry. Before 18-Dec-2026 a full GLSense + XLEdge Release rebuild signed about 9 DLLs per add-in plus the MSIs every time, changed or not.

**In short: just build Release.** Leave `ORBIT_SIGN` unset and use `/Rebuild` or `/Build`. You don't need to pick which DLLs to sign or worry about signing the same code again. For each file it is asked to sign, `sign_file.cmd` does one of three things:

| The file is… | What happens | Signatures used |
|---|---|---|
| already validly signed | skipped | 0 |
| byte-identical to a file it signed before | the cached signed copy is put back | 0 |
| actually changed | signed, and a copy is kept for next time | 1 |

After the cache has filled, a release where only the core DLL changed costs about 1–2 signatures per add-in plus the MSI, against about 10 per add-in before. Exceptions: the first Release build on a machine signs everything once, a build on another PC starts again from an empty cache, and the XLSM templates aren't covered (see below).

**What really needs a new signature:** only a file whose bytes changed since it was last signed. Everything else can reuse an earlier signed copy. `sign_file.cmd` does this for you. It is the one script every post-build and setup pre-build signing call goes through, in every GLSense worktree and in XLEdge's copies.

- **Sign cache.** Every project builds deterministically (`<Deterministic>true</Deterministic>`; added to `GLSense.csproj` on 18-Dec-2026), so unchanged code gives a byte-identical DLL. After each signing, the signed copy is kept in `%LOCALAPPDATA%\ORBIT\SignCache\<SHA256 of the unsigned file>\`. When a build produces the same bytes again, the signed copy is put back and the log says `unchanged since last signing, reused the signed copy (no DigiCert signature used)`. Only `changed since last signing ... signing:` lines use a signature.
  - After a release, the files usually re-signed are the core DLL and whichever of `Contracts` / `Shared` / `Loader.Core` / `GLSense.dll` you changed. `adxloader*.dll`, `e_sqlite3.dll` and the second copy of a DLL (`obj\` and `bin\`) are reused from the cache.
  - The first Release build on a machine, or after the cache is deleted, signs everything once.
  - The cache is per machine. Don't delete it before a release.
- **`ORBIT_SIGN`** (set in the PowerShell window that runs `devenv.com`, never as a permanent variable):
  - not set, or `ALL`: sign whatever changed (normal release).
  - `NONE`: sign nothing. Use it to test a Release build for free. XLEdge's MSI build then fails with `XLEDGE0005`.
  - `GLSense.Addin.Core.dll` (names separated by `;`): sign only those files, for a patch release.
- **Patch release** (update files only): only the core DLL in the zip ships. Build the solution only (step 5). The setup project is not part of the solution build, so the shell DLLs and the MSI aren't signed. Don't sign the MSI.
- **XLSM / VBA templates** (GLSenseFinanceTemplate, PublisherReport): `SignTemplate.bat` is run by hand. Run it only on the final file you send out, not on every save or test copy.
- **Test in Debug first.** Switch to Release when the code is final.
- **If one file fails to sign** (for example a DigiCert timestamp error), run `sign_file.cmd "<that file>" Release` for that file only.
- **Check the remaining count** in CertCentral before a release. If fewer than ~50 are left, tell the person who manages the DigiCert account before you start.

Until 14-Dec-2026, `GLSense.Contracts` / `GLSense.Shared` / `GLSense.Loader.Core` used password-protected `.pfx` keys. Those needed a one-time admin `sn -i` import, and every build outside an elevated shell failed with `MSB3325`. They were converted to `.snk` files holding the **same** keys, so the public key tokens did not change.

**XLEdge's Authenticode signing:** XLEdge's `sign_file.cmd` must be present at `AIPowered\XLEdge\` (a gitignored copy of GLSense's). Without it, a Release build fails with `XLEDGE0002`.

5. Build each solution with `devenv.com <sln> /Build Release` (or `/Rebuild Release`), run from PowerShell (from Bash it exits without building). It:
   - signs the core DLLs before zipping;
   - writes the manifest and zip, plus `InstallerPayload\Orbit<Name>.zip`.

   The setup project (`OrbitGLSense` / `OrbitXLEdge`) is **not** part of the solution build (since 21-Dec-2026), so a patch release never signs the shell DLLs. **Full release only:** also run `devenv.com <sln> /Build Release /Project OrbitGLSense` (XLEdge: `/Project OrbitXLEdge`). That signs the shell DLLs in the setup project's pre-build step and builds the MSI.
6. Verify each build:
   - Full release: the MSI has today's timestamp.
   - `manifest.json` has the right `version`, `"release": true`, the OISR text in `notes`, and `requiresInstaller` = the current `InstallerRelease`.
   - The shell DLLs and core DLL are signed (`Get-AuthenticodeSignature` → Valid).
   - **Signing cost:** search the build output for `[sign_file]`. A DLL whose code you didn't change should say `reused the signed copy`. If it says `changed since last signing` on every build, it isn't building to identical bytes and uses a signature each time. Look into it before the next release. Each `[sign_file] SIGNING COST` line gives the running total for this machine: signatures used today, files reused or skipped for free, and signatures used this month. The last such line in a build gives the build's total. The full history, one line per file, is in `%LOCALAPPDATA%\ORBIT\SignCache\sign-log.csv`.
   - If a DigiCert timestamp call failed during the build, run `sign_file.cmd "<that file>" Release` for that file only. A failed signing call doesn't stop the build.
   - **MSI codes (full release):** compare each new MSI against the one it replaces in orbitbootapp. Read `ProductVersion`, `ProductCode` and `UpgradeCode` with the `WindowsInstaller.Installer` COM object. Check that:
     - the **UpgradeCode is the same** (GLSense `{D4B153A7-1EE7-49BB-94C8-912EC0D469F0}`, XLEdge `{D090F1E0-CA8E-4529-B78D-981652FFF708}`);
     - the **ProductCode is different**;
     - the **ProductVersion is the same or higher**;
     - the **Upgrade table** has one row, `PREVIOUSVERSIONSINSTALLED` with `Attributes` 512, and no `NEWERPRODUCTFOUND` row.
       GLSense's setup PostBuildEvent runs `fix_upgrade_table.ps1` for this (OISR-23238; XLEdge: same, once ported). The build
       output shows `[fix_upgrade_table] Upgrade table after:`. With it, a new 11.1.3 MSI upgrades an installed 11.1.3 in one
       `msiexec /i` (no uninstall first).

     Otherwise the new MSI installs next to the old add-in instead of replacing it, or refuses to install over the same version. On 05-Nov-2026 the recreated GLSense installer had the wrong UpgradeCode, fixed in commit `e4aee8e`.

### C. Sign and archive (full release only)

   The setup project's PreBuildEvent always signs the **Release** shell DLLs, even in a Debug build of the setup project. For a test build of the installer set `ORBIT_SIGN=NONE` first.

7. Sign each MSI with `sign_file.cmd "<msi>" Release` (with `ORBIT_SIGN` not set, `ALL`, or listing the MSI's file name). Check it with `Get-AuthenticodeSignature`: Valid, signer Orbit Analytics.
8. Copy the MSI, `manifest.json` and zip to the archive folder for the version.

### D. orbitbootapp (`development`)

9. Run `git -C <orbitbootapp> pull --ff-only`.
10. Full release: copy the signed MSIs over `addons/glsense/OrbitGLSense.msi` and `addons/xledge/OrbitXLEdge.msi`.
11. For each add-in, create `addons/<type>/updates/<folderName>/` and copy that build's `manifest.json` and zip into it.
12. Update `addons/<type>/updates/<type>Manifests.json`:
    - **DLL-only release:** **append** that build's manifest entry. Create the file as a one-entry array the first time. Never remove older entries. To hide an earlier fix build, set its `release` to `false`.
    - **Full release:** the new MSI carries its own core, so clean up: `git rm -r` every older `updates/<folderName>/` of that add-in, and make `<type>Manifests.json` a one-entry array holding only this build's entry (developer, 16-Dec-2026; done the same way on 14-Dec).
13. **Full release only:** update `orbit-artifacts.xml`, keeping the file's encoding:
    - Set `<release_date>` (DDMMMYYYY, e.g. `05NOV2026`) in the GLSENSE / XLEDGE product block of every add-in whose MSI you replaced. It is the MSI's build date.
    - Set `<version>` to the MSI's ProductVersion.
    - **DLL-only release: don't touch `orbit-artifacts.xml`.** `<release_date>` must always be the date of the MSI that is on the server, and a DLL-only release doesn't change the MSI. (Until 14-Dec-2026 DLL-only releases also bumped this date; that was wrong.)
14. Commit only these files, with `git add -f`. The commit message is:
    - line 1: all OISR keys;
    - then one line per ticket, `OISR-NNNNN <Jira title>`.
15. Push, then confirm with `git show --stat` and `git branch -r --contains HEAD`.

### E. Verify and hand off

16. On a test machine:
    - A fresh MSI install loads the add-in.
    - On an existing install: log in, open Reload, choose Online. The new release is listed with its OISR notes, and it downloads and loads.
17. In Jira, for each ticket:
    - Add a comment with the release date and the build commit (one commit, the version branch only).
    - **The comment's first line, in bold, says how testers get the build:** either **Hot Reload is sufficient**
      (DLL-only release: log in, Reload, Online) or **Full MSI uninstall and reinstall needed** (full release).
    - Set the fix version.
    - Move it to **QA Review**. The assignee stays the developer.
