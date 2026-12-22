# autoinstallmsi - start point for OISR-23238

When the developer says **"autoinstallmsi.md"**, development of this feature starts. Do this, in order:

1. Read `docs/superpowers/specs/2026-12-22-auto-install-msi-design.md` (what and why) and
   `docs/superpowers/plans/2026-12-22-auto-install-msi.md` (tasks). Ticket: OISR-23238 (description + comment 386234).
2. Work on GLSense branch `11.1.3` (worktree `D:\SQLLite_Test\worktrees\GLSense-11.1.3`). Clean tree first;
   `git fetch`; ask before pulling.
3. Ask the developer only what is still open (below), then start at the first unchecked task of the plan.
4. Tick tasks in the plan as they're done; commit per phase after the developer's OK (no push without OK).
   Every commit for this feature starts with `OISR-23238` and holds only feature changes (no unrelated fixes), so
   the feature can be taken out later with `git revert` of those commits.
   Keep the feature switched off (not called from the post-login check) until it is complete; the wiring is the
   last commit. 11.1.3 keeps shipping fixes in the meantime, and a DLL-only release must not expose half a feature.
   Test in Debug only (no signatures). Checkpoint before any feature code: tag `checkpoint/autoinstallmsi-start`.
   To remove the feature: `git log --oneline --grep OISR-23238 checkpoint/autoinstallmsi-start..` and revert those
   commits (don't reset to the tag - that would drop other 11.1.3 fixes made since).
5. Jira: move OISR-23238 Dev-ops Reviewing -> in progress only if the developer asks; comments say "the server".

## Open questions to ask at the start

- Download endpoint is `{LoginUrl}/web/secure/addon-download?addonKey=GLSENSE|XLEDGE`. To confirm: Bearer auth on it?
  installer details (releaseDate, sha256...) - info endpoint or HEAD headers? (spec "Server endpoints"). If not ready, build against
  the local fake server (plan 0.3).
- Updater: GLSense-only exe, or one exe shared with XLEdge?
- Relaunch Excel after install: on by default, off, or a checkbox?
- Prompt frequency after "Not now": once per MSI date (current design) - confirm.

## Decisions taken at the start (22-Dec-2026)

- Server endpoint details not confirmed yet: build against the local fake server (plan 0.3).
- One updater per add-in (GLSense.Updater.exe in the GLSense core zip; XLEdge its own). "Install both" is done by
  the add-in that shows the prompt, passing both MSIs to its updater.
- Reopen Excel: checkbox in the offer window, ticked by default.
- After "Not now": no offer again for the same MSI date; a newer MSI date offers again.

## Status

| Phase | State |
|---|---|
| Design / spec | done 22-Dec-2026, waiting for go |
| 0 Prerequisites | 0.2 done (XLEdge installer same as GLSense); 0.3 fake server done; 0.1 waiting for server team |
| 1 Installer upgrade fix | GLSense script + build step done (Debug build verified); VM test 1.4 open; XLEdge in phase 6 |
| 2 Updater | done for GLSense (GLSense.Updater project, in the core zip, signed by post_build.cmd); real install/relaunch checked in phase 5 |
| 3 Core check / download / verify | done (Utilities\InstallerUpdate\*, 44 harness checks); not called by anything yet |
| 4 Core prompt / flow | done (GLInstallerUpdate window, InstallerUpdateFlow, wired after login and at Excel start); full install path checked in phase 5 |
| 5 VM test matrix | not started |
| 6 XLEdge port | not started |
| 7 Release | not started |
