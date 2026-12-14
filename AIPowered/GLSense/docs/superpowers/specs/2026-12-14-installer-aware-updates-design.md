# Installer-aware add-in updates (reload vs. reinstall)

Date: 14-Dec-2026. Scope: GLSense AIPowered 11.1.3. XLEdge has the same need; it is a separate port.

## Problem

QA can't tell when a fix needs a full MSI reinstall and when Reload is enough. Example timeline:

| Release | Date | orbit-artifacts.xml date bumped |
|---|---|---|
| MSI | 01-Dec | yes |
| DLL zip | 04-Dec | no |
| DLL zip | 07-Dec | no |
| MSI | 11-Dec | yes |
| DLL zip | 14-Dec | no |
| DLL zip | 19-Dec | no |

The add-in should decide for the user: reload, reinstall, or nothing.

## Facts this design rests on

- Every DLL zip is a whole GLSense.Addin.Core build, not a delta. Loading the newest compatible zip also brings every earlier fix, so there are no "missing dates" to load in order.
- The release index is behind a login (`/rest/secure/orbit-addons/manifests?type=glsense`). The check therefore runs right after login, not when Excel opens. The post-login check already exists (fix log section 146: `PostLoginUpdateCheck`, host `OnlineUpdateCheck`).
- The version number stays 11.1.3 for months, so it can't tell installers apart. The installer's release date can (the date already bumped in `orbit-artifacts.xml` for MSI releases only).
- A zip built for the 11-Dec host may call host members the 01-Dec host doesn't have. It must never load into the older host.

## Design

1. **Installer release date in the build.** `GLSenseSharedVersion.cs` gets `[assembly: AssemblyMetadata("InstallerRelease", "yyyy-MM-dd")]`, bumped by hand on every MSI release (same day as the `orbit-artifacts.xml` date). The host reads it from its own GLSense.dll.
2. **`requiresInstaller` in each manifest.** `post_build.cmd` writes `"requiresInstaller": "yyyy-MM-dd"` (the same value) into every manifest.json. So 04-Dec and 07-Dec zips carry `2026-12-01`; 14-Dec and 19-Dec carry `2026-12-11`. A manifest without the field (all zips published before this change) has no requirement.
3. **Compatible = `requiresInstaller` on or before the installed host's date.** Read from the raw JSON, not `VersionInfo` (it crosses the AppDomain boundary; same reason as the `release` flag).
4. **Post-login check.** Among released server entries newer than the loaded one:
   - any that needs a newer installer → show the installer message, offer no reload;
   - otherwise the newest compatible one → the existing "reload?" prompt;
   - none → nothing.
   The broadcast message follows as today. Failures are only logged; login always continues.
5. **Reload window.**
   - Online list: an entry needing a newer installer shows status "Needs installer of dd-MMM-yyyy" and can't be selected.
   - Offline: such a manifest is refused with the same wording.
6. **Version History browser** is not changed. A zip can only be cataloged on this machine after passing 4/5. Offline loading before this change is the one way around that, and it is accepted.

### Installer message (exact text)

> A new GLSense installer is available (released dd-MMM-yyyy).
> This update can't be applied with Reload. Close Excel, download the GLSense installer from the environment and install it.

Information icon, OK only. If testing shows the old version must be uninstalled first (see Open items), add "Uninstall the current GLSense first." before "Close Excel".

## Cases

| Installed | Opens Excel on | Sees after login |
|---|---|---|
| 01-Dec MSI on 02-Dec | 05-Dec | Reload prompt → 04-Dec |
| 01-Dec MSI on 05-Dec (seed = 01-Dec zip) | 05-Dec | Reload prompt → 04-Dec |
| 01-Dec MSI, reloaded to 07-Dec | 12-Dec | Installer message (11-Dec) |
| 11-Dec MSI | 15-Dec | Reload prompt → 14-Dec |

QA rule: install the MSI once, log in, and follow the prompt.

## Delivery and transition

This is host code, so it ships with an MSI. Hosts installed before that MSI don't know `requiresInstaller`; after a later installer they would still offer the newer zips. Mitigation: announce that everyone installs the first MSI carrying this feature. Until then, a zip that needs a newer host must not be marked `release: true`.

## Open items

- Verify a new MSI installs over the old one without uninstalling first. The version is the same 11.1.3; DEPLOYMENT.md step 6 already checks ProductCode/UpgradeCode. This sets the message wording.
- When XLEdge owns the prompt ("Update both"), a GLSense entry that needs an installer returns nothing to XLEdge, so no GLSense installer message is shown in that case. Fixed in the XLEdge port.
