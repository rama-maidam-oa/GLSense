# autoinstallmsi - start point for OISR-23238

When the developer says **"autoinstallmsi.md"**, development of this feature starts. Do this, in order:

1. Read `docs/superpowers/specs/2026-12-22-auto-install-msi-design.md` (what and why) and
   `docs/superpowers/plans/2026-12-22-auto-install-msi.md` (tasks). Ticket: OISR-23238 (description + comment 386234).
2. Work on GLSense branch `11.1.3` (worktree `D:\SQLLite_Test\worktrees\GLSense-11.1.3`). Clean tree first;
   `git fetch`; ask before pulling.
3. Ask the developer only what is still open (below), then start at the first unchecked task of the plan.
4. Tick tasks in the plan as they're done; commit per phase after the developer's OK (no push without OK).
5. Jira: move OISR-23238 Dev-ops Reviewing -> in progress only if the developer asks; comments say "the server".

## Open questions to ask at the start

- Download endpoint is `{LoginUrl}/web/secure/addon-download?addonKey=GLSENSE|XLEDGE`. To confirm: Bearer auth on it?
  installer details (releaseDate, sha256...) - info endpoint or HEAD headers? (spec "Server endpoints"). If not ready, build against
  the local fake server (plan 0.3).
- Updater: GLSense-only exe, or one exe shared with XLEdge?
- Relaunch Excel after install: on by default, off, or a checkbox?
- Prompt frequency after "Not now": once per MSI date (current design) - confirm.

## Status

| Phase | State |
|---|---|
| Design / spec | done 22-Dec-2026, waiting for go |
| 0 Prerequisites | not started |
| 1 Installer upgrade fix | not started |
| 2 Updater | not started |
| 3 Core check / download / verify | not started |
| 4 Core prompt / flow | not started |
| 5 VM test matrix | not started |
| 6 XLEdge port | not started |
| 7 Release | not started |
