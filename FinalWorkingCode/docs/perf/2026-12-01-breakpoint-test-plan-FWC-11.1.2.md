# GLSense breakpoint / performance test plan - FinalWorkingCode 11.1.2 (VM automation)

Status: draft for review, nothing built yet.
Date: 01-Dec-2026. Branch target: 11.1.2 (FinalWorkingCode, the code that ships to customers today).
Sister plan: `AIPowered/GLSense/docs/perf/2026-12-01-breakpoint-test-plan.md` (AIPowered 11.1.3). Both plans use the
same workloads, sizes, thresholds and report format so the two codebases can be compared side by side.

## 1. Goal

Find out how large a GLSense workbook can get before an operation becomes too slow, hangs or crashes.
Record two levels per operation: the **soft limit** (first size that crosses a threshold) and the **break point**
(first size where GLSense actually fails: hang, crash, timeout, out of memory or wrong values). The break point is
the company's main question (section 4.1).
Every run must leave detailed logs with per-phase timings so a slow step can be found without rerunning it.

Operations in scope (FWC has no AppDomain / `AddinEntry`; everything is wired in `GLSense\AddinModule.cs`):

| Group | FWC entry point |
|---|---|
| Formula entry and recalc | UDFs in `GLSenseExcelFunctions.cs` (`GLSense_GetBalance` etc. return `Click Refresh...` until refreshed) |
| Refresh | `RibRefreshAll_OnClick` / `RibRefreshBook_OnClick` -> `BalanceRefresh.RefreshingBalancesAsync("Refresh", "Sheet"/"Book")`; `RibRefreshRange_OnClick` |
| Snapshot | `RibSnapShot_OnClick` (`RibSnapWorksheet` / `RibSnapWorkbook` toggles), `RibSnapSubmit_OnClick` |
| Reset / tools | `RibClearSheet_OnClick` / `RibClear_OnClick` -> `ResetBalances`, `RibHighlight_OnClick`, `RibHideRows_OnClick` / `RibUnHideRows_OnClick` (`RowProcessor`), `RibCellHighlight_OnClick` (`DrillCellHighlighter`) |
| Drilldowns | `RunBalanceDrilldownAsync("BL"/"BL_JL"/"BL_SL"/"UF")`, `RibJournalDD_OnClick`, `RibBalancesDDToSubLedger_OnClick`, `RibBalancesDDToUnified_OnClick`, `RibSubledgerDD_OnClick`, precedents (`DD_ExcelPrecedents.ProcessEPDrilldown`), drilldown-to-worksheet (`DDDatatoWorksheet`), Jobs Monitor (`RibDrillJobs_OnClick`, `GLSubmittedJobsViewModel`) |
| Workbook lifecycle | Open, Save, Close Excel (exit time already checked by `Close-Excel.ps1`, FAIL > 120 s) |

Out of scope for the first round: XLEdge, VB.NET add-ins, the server's own internals.

## 2. What the reference workbooks tell us (patterns, not values)

Two files were looked at only to learn how people lay reports out:

- `AABCJ sheet ebs down uday main.xlsx` (8 sheets, ~1,600 formulas)
- `HugeFormulas.xlsx` (23 sheets, 62,594 formulas per sheet, ~1.44 M in total, saved un-refreshed: every cell holds `Click Refresh...`)

**Do not copy their literal values.** Ledger names (`Vision Operations (USA)`), the 13-period calendar
(`Jan-00` ... `Dec-00`, `Adj-00`), the segment layout (`"01"`, `"0000"`, `"000"`), account values (`1000`, `1110`, `PTPL`)
and currency (`USD`) belong to one demo EBS instance. The generator must read all of these from the instance under test
(section 5.1).

Layout patterns to reproduce:

| # | Pattern | Seen in | Why it matters for load |
|---|---|---|---|
| L1 | **Grid report**: accounts down column A, periods across row 2, every cell a `GetBalance` that references its row header and column header, all other args literal. A `GetSegmentDesc` per row. | HugeFormulas (528 rows x 118 period cols per sheet) | Raw volume. The main breakpoint driver. |
| L2 | **Same grid copied to many sheets** (one per company/entity, sheet names like `T(00)`) | HugeFormulas (23 sheets) | Refresh Book / Snapshot Book scale with sheet count, not just cell count. |
| L3 | **Parameter matrix**: Activity across columns (`BB`, `EB`, `DR`, `CR`, `NET`), Balance Type down rows (`PTD`, `YTD`, `QTD`, `CTD`, `JED`, `JEDP`, `JEDU`), driven by header cells | AABCJ `with JE`, `AABCJ SINGLE/MULTI` | Mixed request shapes. JED*/CTD are heavier server queries than PTD. |
| L4 | **Date-range periods** built in the formula: `"2000-01-01"&"~"&"2025-12-31"` or `ref&"~"&"Jan-09"` | AABCJ `Sheet3`, `with JE` rows 44+ | Long ranges = large server aggregations. |
| L5 | **Multi-ledger** argument: `"Ledger A;Ledger B"` | AABCJ `AABCJ MULTI (3)` | One formula fans out to several ledgers. |
| L6 | **Account ranges / lists** in a segment arg: `"~118,1000"` | AABCJ `Sheet3` | One formula aggregates many accounts. |
| L7 | **Dynamic row chain**: each account row is `GetNextSegment(previous row,...)`, period columns from `GetPeriod(anchor, n, ledger)` | AABCJ `Sheet1` | Dependency chain: Excel must resolve rows in order; slow recalc rather than slow refresh. |
| L8 | **Hidden LOV sheets** (`<ledgerId>_LOV`) + `INDIRECT(...)` defined names for drop-downs | AABCJ | Added by the LOVs feature. Extra recalc load and workbook size. |
| L9 | **Mixed absolute/relative refs** (`D$7`, `$C8`, `$G$3`) and refs into the same sheet by name (`'with JE'!$G$2`) | both | Formula parsing cost in Refresh, and what the drilldown parser must handle. |

## 3. Workload profiles

Each profile is a generated workbook built from the target instance's metadata (section 5.1). Identical to the
AIPowered plan - the same generated files are used for both codebases.

| Profile | Built from | Content |
|---|---|---|
| P1 Grid-PTD | L1 | Accounts x periods, PTD, single ledger. Pure volume baseline. |
| P2 Grid-multi-sheet | L1 + L2 | P1 copied to N sheets, each sheet a different value of one segment (e.g. company). |
| P3 Matrix | L3 | Activity x Balance Type matrix per account, includes CTD/JED/JEDP/JEDU. |
| P4 Ranges | L4 + L6 | Long date ranges and account ranges/lists. Few cells, heavy each. |
| P5 Multi-ledger | L5 | P1 with a 2- and 3-ledger argument. |
| P6 Dynamic | L7 + L8 | `GetNextSegment` row chain + `GetPeriod` columns + LOV sheets. |
| P7 Customer-like | mix | ~70% P1, 15% P3, 10% P4, 5% P5, on 5 sheets. The "realistic" run. |

## 4. Size ramps (the breakpoint search)

Run each operation at increasing size. Record the soft limit, then keep going until it breaks (4.1).

| Dimension | Steps |
|---|---|
| Balance formulas per sheet | 1k, 5k, 10k, 25k, 50k, 62.6k (reference), 100k, 150k |
| Sheets per workbook (P2) | 1, 5, 10, 23, 40 |
| Total formulas per workbook | follows from the two above; reference point 1.44 M |
| Heavy formulas (P4) | 10, 50, 100, 500 |
| Drilldown result rows | 1k, 10k, 100k, 500k, ~1,048,000 (Excel's row limit) |
| Drilldown multi-select cells | 1, 10, 50, 100 |
| Snapshot | same sizes as Refresh, worksheet and workbook |

Each step is run **3 times** (report median and worst). First run of a session is reported separately (cold: JIT, login, caches).

Soft limit = the first size where 1, 2 or 4 happens. Break point = the first size where 3 or 5 happens, or a hang
that never recovers (4.1). Signals:
1. The operation exceeds its time threshold (section 7).
2. Excel stops responding longer than the hang threshold.
3. Excel crashes, the add-in is disabled by Excel, or an exception is logged.
4. Excel memory exceeds the memory threshold.
5. Wrong result: values differ from the reference values for that step (section 6.5).

### 4.1 Finding the break point (where GLSense stops working)

The company's main question is **at what level GLSense breaks**, not only when it gets slow. So the ramp keeps going
past the soft limit until a hard failure, using larger steps:

| Dimension | Extra steps after the table above |
|---|---|
| Balance formulas per sheet | 250k, 500k, 1M (until failure) |
| Sheets per workbook | 60, 100 |
| Total formulas per workbook | 2M, 3M, 5M |
| Heavy formulas (P4) | 1,000, 5,000 |
| Drilldown multi-select cells | 250, 500, 1,000 |

Once a step fails, **bisect** between the last passing size and the failing size until the gap is under 10%
(e.g. pass 250k, fail 500k: try 375k, then 312k or 437k...). The bisected size, run 3 times, is the reported break point.
If a size fails only some of the 3 times, report it as "unstable" and the last size that passed 3/3 as the safe limit.

Every step has a **watchdog**: 4x the time threshold, minimum 30 min. Past that the step is killed and counted as a
hang break (needed because some paths wait forever - see the timeouts in section 7).

Each break is classified, so the report says *how* it broke, not only where:

| Class | Signal |
|---|---|
| `timeout` | Server call hit the HTTP timeout (5 min / 10 min), error toast or log line |
| `hang` | Watchdog fired, or Excel "Not Responding" never recovered |
| `crash` | Excel process exited, WER report, or the add-in was disabled / not loaded on the next start |
| `memory` | Out-of-memory exception, or private bytes hit the 32-bit ceiling (~2 GB) before the crash |
| `excel-limit` | Excel's own limit hit (1,048,576 rows, 16,384 columns, formula length) |
| `wrong` | Finished but values missing or different from the reference (section 6.5) |
| `server` | Server returned an error or refused the request (recorded, owned by the server team) |

Expected first breaks (hypotheses the runs must confirm or reject):
- Refresh Sheet/Book: 32-bit memory or the 5-min request timeout, whichever comes first; bulk refresh has no
  timeout, so it is expected to hang rather than fail.
- Drilldown to worksheet: Excel's row limit, or memory while building the output before that.
- Snapshot Workbook: memory, since it holds values for every sheet.
- Multi-select drilldown: server request size or timeout.

Other ways to break it, run once the size breaks are known (one step each, at 50% of the found break point):
- **Repetition / leak**: the same Refresh 50 times in one Excel session; break = memory keeps growing or time
  rises more than 50% from run 1 to run 50.
- **Back-to-back operations**: Refresh Book while a background drilldown job is running; Snapshot right after Refresh.
- **Bad network**: added latency (100 / 300 ms) and the server stopped mid-refresh; break = hang, crash or
  wrong values instead of a clean error message.
- **Cancel**: cancel from the wait window at 10%, 50%, 90%; break = Excel left in a bad state (calculation manual,
  events off, screen not updating) or the next operation fails.

After any crash or hang the VM is reverted to the checkpoint before the next step, so one break cannot cause the next.

## 5. Harness (VM)

Builds on the existing `ExcelSmoke` setup (`D:\SQLLite_Test\ExcelSmoke\RUNBOOK.md`): `ExcelTest` VM,
`Clean - Automation` checkpoint, `Run-VMTest.ps1`, `SmokeLib.ps1`, results in `D:\VM-Out\run-*`.
The perf scripts (`ExcelSmoke\Perf\`) are shared with the AIPowered plan - one harness, two codebases.

### 5.0 FWC-specific harness changes

The runbook today says only AIPowered 11.1.3 can be VM-tested. What already works for FWC and what is missing:

| Piece | FWC status |
|---|---|
| `Install-Build.ps1` (MSI or Debug folder + `adxregistrator`) | Should work: installs by product, not by codebase. Verify once. |
| `Step1-OpenTab.ps1` | Already detects an FWC build (no `GLSense.Loader.Core.dll`) and skips the Reload / Version History checks. |
| `Host\Stage-Build.ps1` | **Needs a `-Codebase AIPowered\|FWC` switch.** It only knows AIPowered paths. FWC sources: repo `D:\SQLLite_Test\worktrees\GLSense-11.1.2\FinalWorkingCode`, Debug output `GLSense\bin\Debug` (single `GLSense.dll` + dependencies, no Addin.Core / Manifest seed), Release MSI `GLSense\GLSenseSetup\Release\OrbitGLSense.msi`. |
| Debug build | `FinalWorkingCode\GLSense.sln` (or `GLSense\GLSense.csproj`) with MSBuild `/p:Configuration=Debug /p:RegisterForComInterop=false`, laptop Excel closed. Same rule as the runbook: never test a `/p:SignAssembly=false` build. |
| Runbook | Add a short "FWC perf runs" section once 5.0 works. |

Only one GLSense build is installed per VM run (the checkpoint is restored every run), so FWC and AIPowered never
sit side by side in the same Excel.

### 5.1 Workbook generator - `Perf\New-PerfWorkbook.ps1` (shared)

- Logs in via the add-in, then reads **from the instance**: ledgers, calendar periods (including adjustment periods if
  the calendar has them), segment names/order, valid account and company values, currency. Nothing hardcoded from the
  reference files.
- Writes formulas through Excel COM in blocks (`Range.Formula` with a 2-D array, `Calculation = Manual`,
  `ScreenUpdating = False`). Writing 1 M+ formulas cell by cell would take hours.
- Parameters: `-Profile P1..P7 -Rows -Cols -Sheets -Ledger -Seed`. Same seed = same workbook, so runs are comparable
  and the same files are used for FWC and AIPowered.
- Saves to `C:\VM-In\perf\<profile>-<size>.xlsx`, un-refreshed (like HugeFormulas), so every run starts from the same state.
- Generation is not timed as part of the test. Pre-generate on the laptop and copy in if generating in the VM is too slow.

### 5.2 Runner - `Perf\Run-PerfRamp.ps1` (shared)

For each (operation, profile, size, repeat):
1. Open the workbook, wait for Excel idle.
2. Start the monitor (5.3), write a `PERF-MARK start` line to the results.
3. Trigger the operation through the ribbon (UI Automation, `SmokeLib.ps1`), answer any expected dialog.
   FWC ribbon control names match AIPowered's for these buttons (`RibRefreshAll`, `RibSnapShot`, ...) - verify the
   captions once on an FWC build, since the runner finds buttons by caption.
4. Wait for completion: wait window closed and no `Click Refresh...` / `#N/A` left in the target range, or the
   drilldown sheet / job finished. Hard timeout per step (e.g. 2x the threshold, max 60 min).
5. Stop the monitor, screenshot, `PERF-MARK end`, close without saving, kill Excel if it does not exit in 120 s.
6. Apply the stop rules (section 4) and move to the next size or the next operation.

### 5.3 Monitor - `Perf\Watch-Excel.ps1` (shared)

Every 1 s while a step runs, CSV row: time, Excel working set, private bytes, handles, threads, CPU %, `Responding`
flag, GDI/User objects. Hang = `Responding` false; record start and length of each hang.

FWC note: FWC runs all add-in work in Excel's own AppDomain, so memory leaked by a run stays until Excel exits
(AIPowered can unload its AppDomain). Restarting Excel between steps (5.2 step 5) keeps steps independent; also
record memory across the 3 repeats without restart once per profile to see growth.

### 5.4 Collector - `Host\Collect-PerfReport.ps1` (shared)

Merges results CSV, monitor CSVs, PERF log lines and Windows Event Log errors (Application Error, .NET Runtime,
Windows Error Reporting for EXCEL.EXE) into one `perf-report.csv` and an HTML summary per run.
A `-Compare <AIPowered run> <FWC run>` mode puts both codebases on the same charts.

## 6. Logs and timings

### 6.1 Add-in PERF lines (small code change, FWC 11.1.2)

Today only API calls are timed (`Helpers\PerformanceHelper.cs` is used only by `Helpers\APIHelper.cs`). Add one log
line per phase using the existing `PerformanceHelper.MeasureExecutionTime` scope, in **exactly the same format as the
AIPowered plan** so one parser handles both:

```
PERF op=RefreshSheet run=<guid> phase=Collect  ms=1234 formulas=62594 sheets=1
PERF op=RefreshSheet run=<guid> phase=Request  ms=...  batches=.. bytes=..
PERF op=RefreshSheet run=<guid> phase=Server   ms=...  (time between request sent and response received)
PERF op=RefreshSheet run=<guid> phase=Parse    ms=...  rows=..
PERF op=RefreshSheet run=<guid> phase=Write    ms=...  cells=..
PERF op=RefreshSheet run=<guid> phase=Recalc   ms=...
PERF op=RefreshSheet run=<guid> phase=Total    ms=...  result=OK|Cancelled|Error
```

Places (FWC files): `Drilldowns\BalanceRefresh.cs` / `Drilldowns\BulkRefreshProcess.cs` (refresh + snapshot),
`Drilldowns\DD_BL.cs`, `DD_JL.cs`, `DD_SL.cs`, `DD_ExcelPrecedents.cs`, `Drilldowns\DDDatatoWorksheet.cs`
(rows written, write time), `Drilldowns\DrillCellHighlighter.cs`, and in `AddinModule.cs`: `RibRefreshRange_OnClick`,
`RibHighlight_OnClick`, `ResetBalances`, the `RowProcessor` hide/unhide path.
Rules: per phase, never per formula (1 M lines would itself be the bottleneck). Always written, not only in Debug mode:
`LogUtility.LogDebug` returns immediately when Debug mode is off, so PERF lines must use an always-on level
(`LogUtility.LogInfo`/`LogWarn` or a dedicated `LogPerf`). No payload or customer data in PERF lines.

Branch handling: commit on 11.1.2 per the fix branch policy (FWC changes go to 11.1.1, 11.1.2 and 11.1.3; for perf
logging, 11.1.2 is enough unless the business wants it shipped elsewhere). Logging only, no behaviour change.

### 6.2 Other evidence per run

- Normal GLSense log (`%LOCALAPPDATA%\ORBIT\Excel_Logs\GLSense_Logs\GLSense_Logs_<dd-MMM-yyyy>.log`, NLog, rolls at
  20 MB into `(1)`, `(2)`... - collect all chunks), with Debug logs on for one repeat only (Debug logging slows things
  down and would skew timings).
- `ShutdownLogger` output under `GLSense_Logs\Logs` for the Close Excel step.
- Monitor CSV (5.3), screenshots at start/end/failure, Event Log export.
- Optional: ProcDump on EXCEL.EXE for a hang > 60 s or a crash (Sysinternals, free).
- Server side: request IDs/time from the server team for the same window, if they can provide them.

### 6.3 Results CSV (one row per step)

`run, codebase, version, timestampStart, operation, profile, sheets, formulas, heavyFormulas, ddRows, repeat, cold,
totalMs, collectMs, requestMs, serverMs, parseMs, writeMs, recalcMs, peakWorkingSetMB, peakPrivateMB, maxHangSec,
hangCount, errors, result, thresholdBreached, breakClass`

(`codebase` = `FWC` / `AIPowered` - the only column added for the comparison.)

### 6.4 Report

Per operation: chart of time vs size and memory vs size, threshold line, the breakpoint size marked, and the phase
that grew fastest (that is where a fix should go). Comparison view: FWC 11.1.2 and AIPowered 11.1.3 lines on the
same chart.

Summary table for the company: one row per operation and profile with soft limit, break point, break class (4.1),
the phase that grew fastest and the first error log line.

### 6.5 Correctness check

For each profile, refresh the smallest size once and save the values as the reference. Larger sizes reuse the same
first rows/columns, so those cells must match the reference after refresh. Count cells still showing
`Click Refresh...`, `#N/A`, `#VALUE!` or error text after the operation finished. FWC and AIPowered must produce the
same values for the same workbook - any difference is a bug in one of them.

## 7. Thresholds (proposed, to confirm with the business)

Same as the AIPowered plan. First run gives a baseline; until real numbers are agreed:

| Measure | Proposed limit |
|---|---|
| Refresh Sheet | 10k formulas < 60 s; 62.6k < 5 min |
| Refresh Book | 250k formulas < 15 min |
| Snapshot | Refresh time + 25% |
| Drilldown to worksheet | 100k rows < 2 min |
| Single-cell drilldown (BL/JL/SL) | < 30 s to show results |
| Excel "Not Responding" | no single hang > 30 s |
| Excel memory | 32-bit: < 1.5 GB private bytes; 64-bit: < 70% of VM RAM |
| Close Excel | < 120 s (existing check) |
| Errors | zero logged exceptions, zero wrong values |

Known FWC limits that will shape results: `APIHelper` HTTP timeout 5 min (10 min on one path), infinite timeouts in
`BulkRefreshProcess`, `AddinModule` (one path) and `GLSubmittedJobsViewModel`, Excel's 1,048,576 row limit for
drilldown sheets, 32-bit Excel's ~2 GB address space (shared with everything FWC loads, since there is no separate
AppDomain).

## 8. VM requirements

- Match a typical user machine: CPU cores, RAM (state it in every report), Windows and Office build,
  **Office bitness (32 vs 64-bit changes the memory breakpoint a lot - test both if customers use both)**.
- Enough disk for 1.4 M-formula workbooks (~15 MB each zipped, much larger in memory) and drilldown output.
- Network path to the test server similar to a customer's (note latency in the report).
- Checkpoint `Clean - Perf` = `Clean - Automation` + perf scripts + pre-generated workbooks (shared with AIPowered).
- VM not used for anything else during a run; laptop not running heavy builds.
- FWC and AIPowered comparison runs: same VM, same checkpoint, same server window, back to back.

## 9. Needed from the company before starting

1. Test instance + cube with realistic volume: many accounts, multi-year calendar, large journal/subledger data.
   A tiny demo cube will hide the breakpoints.
2. Test account(s) for that instance, stored like the existing ones (`GLSENSE_TEST_USER[_n]`). Never logged.
3. OK from the server team to load the server, and a time window (off-hours or a dedicated instance).
4. Agreed thresholds (section 7) or agreement to set them from the baseline.
5. Customer-like report examples if available (anonymised), to tune P7.
6. Which Office bitness / versions to cover, and target user machine spec.
7. Who receives the reports and in what form (HTML page, Jira, Confluence).
8. FWC-specific: which FWC version customers run (11.1.1 vs 11.1.2) - test that one if it isn't 11.1.2.

## 10. Phases

| Phase | Work | Done when |
|---|---|---|
| 0 | Answers to section 9, VM sized, `Clean - Perf` checkpoint | Checklist complete |
| 1 | Harness FWC support (5.0): `Stage-Build -Codebase FWC`, verify Install-Build + Step1 on an FWC Debug build | FWC Debug build installs and Step1 passes in the VM |
| 2 | PERF log lines in FWC 11.1.2 (6.1), Debug build | Lines appear for every op in a manual run |
| 3 | Generator (5.1) for P1 - shared with AIPowered, build once | 1k and 62.6k P1 workbooks open and refresh correctly on FWC |
| 4 | Runner + monitor + collector for Refresh Sheet, P1 ramp | One full FWC ramp with report and breakpoint |
| 5 | Refresh Book, Range, Snapshot, Reset, Highlight, Hide rows; P2-P6 | All profiles ramped |
| 6 | Drilldowns (single, multi-select, to worksheet, precedents, background jobs) | Drilldown ramp report |
| 7 | P7 customer-like run on the FWC Release MSI, plus side-by-side with AIPowered | Final report with all breakpoints and the FWC vs AIPowered comparison |

Phases 3-6 can run against both codebases at once once the shared scripts exist; the only per-codebase work is
phases 1-2. Repeatable afterwards: rerun phase 7 before each release.

## 11. Risks

- Load on a shared server slows other users and can make results noisy. Use a dedicated instance or a fixed window.
- VM timings differ from real machines. Report the VM spec with every result, compare runs only on the same VM.
- A crash mid-run can leave Excel or the add-in in a bad state: every step restarts Excel, every run starts from the checkpoint.
  If Excel disables the FWC add-in after a crash (Disabled Items), the next step must re-enable it or the run is invalid -
  Step1 catches a missing ribbon tab.
- FWC has no AppDomain isolation: a slow or leaking operation affects Excel directly, so FWC breakpoints are expected
  to be lower on memory than AIPowered's. That is a finding, not a harness error.
- Generated workbooks may not match how a given customer builds reports. P7 should be tuned with real (anonymised) examples.
