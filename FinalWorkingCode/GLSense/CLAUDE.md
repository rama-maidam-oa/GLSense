# GLSense (FinalWorkingCode) - fix log

This codebase is the older monolith counterpart to `AIPowered\GLSense`. Most fix work
happens in AIPowered (see that project's `CLAUDE.md` for the full log and the reasons
behind each fix); the two items below were explicitly reported as bugs in **both**
codebases and mirrored here identically.

## `Utilities\DpiAwareWindow.cs`

- **Windows not centered on screen in the shipped MSI**: `WindowStartupLocation="CenterOwner"`
  (set per-window in XAML, or via `WindowHelper.SetExcelAsOwner`) only centers a window
  once, at the moment WPF applies it. Two methods in this base class can resize the window
  afterward without ever recalculating position: `FitToAvailableWorkArea()` (runs once from
  `OnLoaded`, can shrink Width/Height to fit the screen's work area based on measured content
  size) and `EnsureFitsWorkArea()` (runs on every `OnRenderSizeChanged` - e.g. a DataGrid
  populating with data after an async load, or a DPI change - clamps Width/Height against
  Min/Max bounds). Both only ever changed Width/Height, never Left/Top, so a resize always
  grew/shrank anchored at the window's current top-left corner - the window's true center
  silently drifted away from wherever `CenterOwner` originally centered it.
  Fixed by adding `RecenterAfterSizeChange(previousLeft, previousTop, previousWidth,
  previousHeight)`: both methods now capture Left/Top/Width/Height before making their
  change, and if they actually changed the size, recenter around the same center point
  afterward (clamped so it can't be pushed off the visible work area). This is scoped
  narrowly - it only fires when these two methods themselves changed the size, so a plain
  user drag-resize (`ResizeMode="CanResize"`, used by nearly every window here) is
  completely unaffected, since `EnsureFitsWorkArea` only reassigns Width/Height when a drag
  actually violates Min/MaxWidth/Height (in which case recentering after the forced clamp
  is correct anyway).
  **Status: confirmed working, ported to AIPowered.** See AIPowered's `CLAUDE.md` for the
  equivalent write-up in `BaseWindow.cs` (`CenterWindowInExcel()`, `FitToAvailableWorkArea()`,
  `ForceSizeToContentResettle()`), which had the identical resize-without-recenter shape.

## `ViewModels\GLConfiguratorViewModel.cs`

- **Journal Source/Category always disabled**: `GetFieldValue()`'s `RefValue` branch
  returned the raw, unresolved cell-address string instead of resolving it through
  Excel, so setting Activity/BalanceType/CurrencyType via Reference (instead of the
  ComboBox) always failed `ValidateJournalFields()`'s token matching and left Journal
  Source/Category disabled. Fixed by resolving the ref through `GetRangeValueSafe()`
  first, mirroring the already-correct `GetResolvedAccountAssignmentValue()` pattern in
  the same file. (This file's `Converters\Converters.cs::JournalValidationConverter`
  already had the full token list - no change needed there, unlike AIPowered's copy.)

- **End Period not populating for CTD**: `OnFieldDependencyChanged`'s `BalanceType`
  case correctly enabled the End Period row for CTD but never called
  `UpdateEndPeriods()` to actually populate the `EndPeriods` collection. Added the
  missing call to the CTD branch.

See `AIPowered\GLSense\CLAUDE.md` sections 2.2/2.3 for the full write-up (exact
line-level reasoning, why the bug happened, what the "correct reference pattern"
looked like) - it applies here verbatim.

## `Views\GLBalanceConfigurator.xaml.cs` / `ViewModels\GLConfiguratorViewModel.cs`

- **DatePicker min/max wrong for non-standard fiscal calendars**: `DatePicker_CalendarOpenedEx`
  computed the selectable start/end range as `Periods[0].StartDate` and
  `Periods[Periods.Count - 1].EndDate` - i.e. it trusted list position instead of the actual
  dates. For a standard calendar this happens to work, but some ledgers use custom period
  sets (e.g. a "GOV Calendar" fiscal year running JUL-DEC-then-JAN-JUN, or other calendars
  shifted to start in a different quarter/month) where the first/last element of `Periods`
  is not guaranteed to be the true earliest/latest date.
  Fixed by computing the range as `vm.Periods.Min(p => p.StartDate)` /
  `vm.Periods.Max(p => p.EndDate)` instead, so the DisplayDateStart/DisplayDateEnd bounds
  and blackout ranges are correct regardless of what order the repository returns periods in.
  This fix is correct but on its own did **not** resolve the reported symptom (see next item)
  - it's still kept since it's a valid defensive fix regardless of calendar shape.

- **Root cause of the still-broken calendar: PERIODS cache never refreshes after first load**.
  Reported symptom: a ledger ("Progress US Primary Ledger", GOV Calendar period set) whose
  fiscal calendar had since been extended by the source system to DEC-28 still only showed
  JUN-28 as the last selectable date, even after the Min/Max fix above and a clean
  rebuild/fresh Excel session. Traced via direct query of the live local SQLite cache
  (`GLSense.sqlite`, `PERIODS` table) - confirmed the cache genuinely had no rows past
  2028-06-30 for that cube/ledger. `GLConfiguratorViewModel.LoadDataAsync` reads periods via
  `DataRepository.GetPeriods(cubeId, ledgerId)`, a plain `SELECT` against this local cache
  with no refresh trigger anywhere in that code path - once a ledger's periods were cached
  once, ever, nothing ever re-synced them from the source system again, even as the source
  system's fiscal calendar grew.
  Fixed by having `LoadDataAsync` call `CommonFunctions.FillResponsibilitiesAsync(ledgerId,
  cubeId, token)` - the existing remote ledger-setup-data fetch - every time the Balance
  Configurator loads for a ledger, before reading from the cache. This is safe to call
  repeatedly: `LedgerDataRepository.InsertLedgerDataAsync` already does a proper
  DELETE-then-INSERT per cubeId/ledgerId for every affected table (PERIODS, ACTIVITY,
  CURRENCIES, BUDGETS, SEGMENTS, etc. - see its `ClearExistingData` step) inside a single
  transaction, so re-running it just replaces stale rows with fresh ones rather than
  duplicating or erroring. The refresh is awaited but fully async (network call + a
  `Task.Run`-wrapped SQLite write), so it doesn't block the UI thread; failures (e.g.
  offline) are caught and logged, and the configurator falls back to whatever was already
  cached rather than blocking the user.
  Verified via temporary `LogWarn` diagnostics (logged the cached PERIODS row count before
  and after the refresh call, regardless of ribbon Debug mode) - confirmed the refresh runs
  and completes without throwing, and the row count/date range is unchanged (176 rows,
  through 2028-06-30) before and after. That, plus a direct read of the live source dates,
  showed there was no remaining caching bug: the "-28" suffix in this ledger's period names
  is a fiscal-year label (FY28 = Jul 2027-Jun 2028), not a calendar year, so e.g. "DEC-28" is
  real calendar December 2027 (already well within the selectable range), and the genuinely
  missing months are real Jul-Dec 2028, which belong to the next fiscal year (FY29) and don't
  exist in the source system yet - a data/calendar-setup gap upstream, not an app bug. The
  diagnostic `LogWarn` calls have been removed now that this is confirmed.
  **Status: fixed in FinalWorkingCode only so far** - port both this fix and the Min/Max
  fix above to AIPowered's identical `GLSense.Addin.Core\Views\GLBalanceConfigurator.xaml.cs`
  / `GLConfiguratorViewModel.cs` once requested.

## `Utilities\SegmentDiscoverer.cs`

- **"COM object separated from its underlying RCW" on Explode All / Explode 1 Level**:
  `SegmentAction` caches the source worksheet in a class-level field (`HrWorksheet =
  CellActive.Worksheet`) before doing any async work. Many awaits later,
  `CreateSingleSheetAsync` reads that cached field (`HrWorksheet?.Index`, then
  `HrWorksheet?.Copy(...)`) - but just before that, it calls `SheetExists`/
  `GetWorksheetByName` to check whether a sheet with the target name already exists,
  and both of those helper methods called `ExcelComHelper.SafeRelease(ws, "Worksheet")`
  (`Marshal.FinalReleaseComObject`) on *every* worksheet enumerated that didn't match the
  target name - including the source sheet, since the new sheet's sanitized name is
  essentially never equal to the source sheet's own name. Since .NET's classic COM
  interop layer caches one RCW per underlying COM object (within the same execution
  context), the `ws` yielded for that sheet during enumeration is the *same* wrapper as
  the cached `HrWorksheet` field - so releasing it there detached `HrWorksheet`'s RCW
  too, and the very next lines in the same call (`HrWorksheet?.Index`,
  `HrWorksheet?.Copy(...)`) threw "COM object that has been separated from its
  underlying RCW cannot be used." This was fully deterministic on the very first child
  sheet of the very first click, not timing-dependent.
  Fixed by removing the `SafeRelease` calls from `SheetExists`/`GetWorksheetByName`
  entirely - both are lightweight name-lookup helpers with no long-lived object graph to
  worry about (unlike Application/Workbook/Worksheets, which is what actually keeps
  Excel.exe alive after close, per the section below on that topic), so they don't need
  to force-release anything, and doing so here was unsafe given `HrWorksheet`'s lifetime.
  Verified these two methods are called from nowhere else in the file, so this doesn't
  affect any other code path.
  **Status: confirmed working, ported to AIPowered.** See AIPowered's `CLAUDE.md` section 34.

## `ViewModels\SegmentSelectorViewModel.cs` (GLSegmentValues)

- **Hierarchy field not cleared when segment changes**: `SelectedSegment`'s setter kicks
  off `LoadSegmentValuesAsync()` for the newly selected segment, which repopulates
  `HierarchyItems` (the Hierarchy combo's `ItemsSource`) for the new segment - but nothing
  cleared `SelectedHierarchy` itself (the combo's bound `SelectedItem`), so after picking
  a hierarchy value and then switching segments, the Hierarchy combo kept showing the
  previous segment's stale selection even though it no longer applied.
  Fixed by clearing the `_selectedHierarchy` backing field directly (not through the
  `SelectedHierarchy` property setter) whenever `SelectedSegment` actually changes.
  Bypassing the property setter is deliberate: setting it normally would also fire
  `LoadHierarchySegmentValuesAsync()`, which would run concurrently with (and race
  against) the `LoadSegmentValuesAsync()` call already firing for the newly selected
  segment - clearing the field directly and raising `OnPropertyChanged` avoids that.
  **Status: confirmed working, ported to AIPowered.** See AIPowered's `CLAUDE.md` section 35.

## `AddinModule.cs` / `Utilities\CommonMethods.cs`

- **Add-in crash on drilldown hyperlink click** (found while triaging a colleague's
  `GLSense_Logs_13-Aug-2026.log`): `CommonMethods.EnableExcelSettings()`/
  `DisableExcelSettings()` deliberately log-and-`throw;` on failure (e.g. a transient
  `COMException 0x800A03EC` toggling `DisplayAlerts` while Excel is busy/closing). That's
  fine for callers inside a `try` with their own `catch`, but 5 call sites in
  `AddinModule.cs` invoked them completely unguarded - either before the enclosing `try`
  even starts, or bare inside a `finally` block - in methods reachable from `async void`
  Excel-event/ribbon-click handlers (`adxExcelAppEvents1_SheetFollowHyperlink`,
  `RibHighlight_OnClick`, `RibRefreshRange_OnClick`, `ResetBalances` fire-and-forgotten
  from `RibClear(Sheet)_OnClick`, `RowProcessor.ExecuteAsync` awaited from
  `RibHideRows_OnClick`/`RibUnHideRows_OnClick`). An exception escaping an `async void`
  method (or a `finally` block) has no catch to land in - it reaches
  `AppDomain.UnhandledException` and takes the whole add-in down. Confirmed in the log:
  the very last thing before a ~52s gap and an add-in restart was exactly this - a
  drilldown's own `finally` caught its own restore failure locally (see
  `Drilldowns\DDDatatoWorksheet.cs`'s `DD_DatetoWorksheet`, which already guards this
  correctly), but the outer `SheetFollowHyperlink` handler's own `finally` calling
  `EnableExcelSettings()` was unguarded and crashed.
  Fixed by adding `CommonMethods.TryDisableExcelSettings(context)` /
  `TryEnableExcelSettings(context)` - non-throwing wrappers that log and swallow instead -
  and switching all 5 vulnerable call sites in `AddinModule.cs` to use them (pre-`try`
  `Disable` calls now `return` early if it fails, instead of proceeding as if Excel were
  actually in the disabled state).
  **Correction (same pass, caught on a second look prompted by "is that really all the
  call sites?")**: the note above originally claimed every *other* `Disable`/
  `EnableExcelSettings()` caller in this codebase was already safely inside a `try`/
  `catch`. That was only checked for the `Disable` half - the `Enable` half (almost always
  bare in a `finally`) was not actually re-checked file-by-file at the time, and turned out
  to have the exact same unguarded-in-`finally` shape in **8 more files**:
  `Drilldowns\BalanceRefresh.cs` (`InitializeAsync`'s pre-try `Disable` and
  `CleanupAsync`'s `Enable`, both inside a `RunExcelAsync` marshaling lambda),
  `DD_BL.cs`/`DD_JL.cs`/`DD_ExcelPrecedents.cs`/`DrillCellHighlighter.cs`/
  `Utilities\PeriodsDiscoverer.cs`/`SegmentDiscoverer.cs`/`Views\GLSegmentDiscovery.xaml.cs`
  (`Enable` bare in each one's outer `finally`), and `DD_SL.cs` specifically also had its
  `Disable` call sitting at the very top of the method with **no enclosing `try` at all**
  (matching `AddinModule.cs`'s worst case exactly). All 9 fixed the same way. Found by
  auditing AIPowered's equivalents first (see that repo's `CLAUDE.md` section 36) and
  finding the identical shape there, which is what prompted re-checking these
  FinalWorkingCode originals rather than assuming the first pass had been exhaustive.
  **Status: fixed in FinalWorkingCode (build-verified) and ported to AIPowered.**

- **Separately (not yet root-caused): continuous `GetRangeValueSafe` COM exceptions**.
  The same log had 5941 occurrences of `GLConfiguratorViewModel.GetRangeValueSafe`
  failing to resolve `Excel.Application.Range["AABCJ!..."]` (4 distinct cell refs on a
  sheet named `AABCJ`) - literally every time it was attempted, for the entire ~5 hour
  session. `LogException`'s 5-second dedupe window (see `Utilities\LogUtility.cs`) is why
  the log shows a clean ~5s cadence per message instead of the true call frequency - the
  underlying re-validation (`IsJournalValidationSatisfied`/`GetFieldValue`, triggered via
  `FieldBinding.IsComboEnabled`/`IsRefEnabled` getters) runs far more often than that.
  Not a crash - `GetRangeValueSafe` already catches and returns `null` - but it means
  some Balance Configurator field (Activity/BalanceType/CurrencyType/AccountAssignment)
  had its `RefValue` pointing at a sheet reference that never resolves in that user's
  workbook (renamed/deleted sheet, or wrong active workbook at read time are the two
  likely causes). Needs the reporting colleague's workbook/repro steps to pin down which
  field and why `AABCJ` doesn't resolve - not fixed yet.

## `Views\GLSegmentDiscovery.xaml.cs`

- **Excel crash/freeze double-clicking Insert (Hierarchy Discoverer)**: ported from
  `11.1.0_NewUI`'s already-fixed version of this same file (that branch had already hit
  and fixed this independently). Root cause: `BtnSubmit_Click` was a plain synchronous
  method with no re-entry guard and no busy overlay - a second "Insert" click queued on
  the message loop while the first write was still running (`WriteValuesToExcel` is a
  long, fully synchronous run of Excel COM calls) reached the handler a second time and
  started a second overlapping write into a cell range that already had formulas from the
  first write. With Calculation left on Automatic (the code only ever toggled
  ScreenUpdating/DisplayAlerts/EnableEvents via `DisableExcelSettings()`), each formula
  written references the previous cell in the chain, so every single `cell.Value`
  assignment in the write loop dirtied and immediately recalculated its own entire
  downstream suffix - an O(n^2) recalculation storm (525 cells measured as ~275,000 UDF
  calls elsewhere in this codebase for the identical class of bug) indistinguishable from
  a permanent freeze, with `DisplayAlerts=false` hiding any dialog that might have hinted
  Excel was still (uselessly) working. Separately, the busy overlay wasn't reliably
  showing before the freeze either, since nothing forced WPF to paint it before the
  synchronous write loop blocked the UI thread.
  Fixed by porting `11.1.0_NewUI`'s version of `BtnSubmit_Click` (now `async void`):
  bails out immediately if `btnSubmit.IsEnabled` is already `false` (a write in
  progress); disables `btnSubmit` and shows the busy overlay before the write, calling a
  new `PumpDispatcherFrame()` helper (WPF's "DoEvents" equivalent - pushes a nested
  dispatcher frame processed at Background priority) to force that overlay to actually
  paint first; switches `Excel.Calculation` to Manual for the duration of the write and
  does exactly one `Calculate()` pass afterward (O(n) instead of O(n^2)); restores
  `Calculation`/`btnSubmit.IsEnabled`/the busy overlay in `finally` regardless of outcome.
  Also added a `PumpEveryNWrites` helper (pumps the dispatcher every 20 writes) hooked
  into all four write loops (`WriteVerticalForward`/`WriteHorizontalForward`/
  `WriteVerticalBackward`/`WriteHorizontalBackward`) so the busy overlay's spinner/"Time
  Elapsed" counter keeps visibly animating during a large write instead of freezing on
  whatever frame was current when the loop started.
  `PumpDispatcherFrame()` didn't exist anywhere in this codebase (it lives on
  `11.1.0_NewUI`'s `BaseWindow.cs`, a shared base class this branch's `GLSegmentDiscovery`
  doesn't have - it derives from `DpiAwareWindow` instead), so it was added as a private
  method scoped to this one file rather than added to `DpiAwareWindow.cs` itself, to avoid
  changing behavior for the ~15 other windows that derive from it.
  **Status: build-verified on `11.1.0`.** Also needs the equivalent port into AIPowered's
  `GLSense.Addin.Core\Views\GLSegmentDiscovery.xaml.cs`, which has a different (already
  reliable, async-yielding) busy-overlay mechanism but is missing both the re-entry guard
  and the Calculation-manual/single-`Calculate()`-pass fix - see AIPowered's `CLAUDE.md`.

## Blank window on open (release-blocking, reported via video + screenshots showing all 3 stages of one sample window, `GLLOVs`)

Two distinct root causes, both fixed together per the user's request:

- **Universal, every window - WPF cold-start blank first frame.** The very first time WPF
  ever shows a `Window`/`DataGrid`/custom control of a given type in this process, it pays
  a one-time cost to parse XAML, apply styles/`ControlTemplate`s, and JIT-compile the
  generated code behind them - and the native HWND becomes visible (`Show()`/
  `ShowDialog()` returns control to Windows) before that first frame is actually
  composited, so the user sees a completely blank/white rectangle (confirmed in the first
  of the three shared screenshots - no title text, no static "Ledger:" label, nothing at
  all, not even elements that don't depend on any data binding) until WPF catches up. This
  is a well-known, generic WPF effect, not specific to `GLLOVs` or any one window - every
  `DpiAwareWindow`-derived window shares the same `DataGrid`/`ExcelRefEditControl`/
  `AppOverlay` controls that pay this cost.
  Fixed with a new `Utilities\WpfWarmup.cs`: `WpfWarmup.WarmUpInBackground()`, called once
  from `AddinModule.cs`'s `AddinModule_OnRibbonLoaded` right after
  `MahAppsBootstrapper.PreloadResources()` (the only prior "warm-up" in this codebase, and
  it only forces XAML *resource dictionaries* to parse - never instantiates an actual
  `Window`/`DataGrid`, so it never touched the JIT/template-application/first-composite
  costs that actually cause this). Dispatches at `DispatcherPriority.ApplicationIdle` (so
  it never blocks ribbon load or Excel's responsiveness) to construct a throwaway `Window`
  containing a `DataGrid` (with sample rows so its row/cell templates actually get
  exercised), an `ExcelRefEditControl`, and an `AppOverlay` - the controls shared by nearly
  every real window - positioned far off-screen with `Opacity=0`, `ShowActivated=false`,
  `ShowInTaskbar=false` so the user never perceives it, then `Show()`s and immediately
  `Close()`s it once `ContentRendered` fires. This pays the entire one-time JIT/style cost
  silently in the background before the user ever opens a real window, instead of it being
  visible on whichever window they happen to open first. `ExcelRefEditControl`'s own
  `Loaded` handler looks for an `IWarningHost` ancestor and finds none in the throwaway
  window, so `ExcelRefManager.SetupControl` is never called - no side effects from the
  warm-up itself. New file needed an explicit `<Compile Include>` entry in `GLSense.csproj`
  (old-style project format, no implicit globbing).

- **Per-window - initial data load runs with no loading indicator.** Separately from the
  above, `GLLOVs` (the second/third screenshots - static chrome rendered, but the LOVs
  `DataGrid` sitting empty for a further, unbounded stretch) and 10 other windows do a
  non-trivial data load in `Window_Loaded` where the busy overlay either never shows at
  all, or only covers a *later* phase of the load, leaving a real gap with zero loading
  feedback:
  - `GLLovViewModel.LoadLovRowsAsync`: busy overlay was gated on `!ledgerDataExist` (only
    shown on a cache-miss remote fetch) - in the common case (data already cached), the 8+
    local SQLite queries this method runs (SEGMENTS/ACTIVITY/BUDGETS/CURRENCIES/etc.) had
    no indicator at all. Also never hid the overlay in an exception path (no `finally`).
  - `GLGetPeriodModel`/`GLPeriodByDateModel`/`GLGetPeriodByYearModel`/`GLPeriodDetails`
    (shared by `GLGetPeriodDetails`/`GLGetPeriodStartEnd`) - all four `LoadDataAsync`
    methods fetch the initial ledger list (`GetConfiguratorLedgers`) with no overlay; the
    overlay only starts once `LoadPeriodsForLedger` runs afterward.
  - `SegmentSelectorViewModel.LoadSegmentsAsync` (`GLSegmentValues`/`GLSegmentRef`) - the
    initial `GetSegments` call had no overlay at all, unlike the hierarchy-loading path
    elsewhere in the same class which already does this correctly.
  - `SimpleSegmentViewModel.LoadSegmentsAsync` (`GLRollerGroups`) - this ViewModel had no
    `ShowBusyAction`/`HideBusyAsyncAction` properties at all; added them and wired them up
    in `GLRollerGroups.xaml.cs`'s constructor to match every other window's pattern.
  - `GLDailyRatesViewModel.LoadDataAsync` (`GLDailyRates`) - same as above, no busy-overlay
    mechanism existed on this ViewModel at all; added and wired up.
  - `GLCubeDetails.xaml.cs`: `LoadUserPreferencesForCube` (a real network API call) ran
    before `LoadCubeData`'s own `ShowBusyOverlayAsync` - overlay shown before it now (left
    up rather than shown-then-hidden-then-reshown, so `LoadCubeData`'s own call just
    updates the message with no flicker); added a safety-net `HideBusyAsync()` call in the
    outer `finally` at both call sites (`Window_Loaded` and `CmbCubes_SelectionCommitted`)
    in case `LoadUserPreferencesForCube` throws (cancellation) before `LoadCubeData` ever
    gets a chance to run its own hide.
  Fixed each by showing the busy overlay unconditionally for the actual full duration of
  the load (not gated on a cache-existence check), hiding in a `finally` so it can't get
  stuck showing on an exception path either. `GLUserConfig`/`GLJobsMonitor`/
  `GLSegmentFunctions`/`GLBalanceConfigurator`/`GLLogin`/`GLDrilldownCustomization`/`GLAbout`
  already did this correctly and needed no changes.
  **Status: build-verified (full solution).**

## `Views\GLDailyRates.xaml`

- **Cell Reference field's Select/Clear buttons unclickable**: reported as "unable to
  select or clear the reference" in `GLDailyRates`, while the same `ExcelRefEditControl`
  worked fine in `GLGetPeriod`. `ExcelRefEditControl.xaml`'s own layout puts its
  "Select Excel Cell" (`btnEdit`) and "Clear Reference" (`btnClear`) buttons at the
  control's right edge (`Grid.Column="1"`/`"2"`, `Auto`-width, after a `*`-width `TextBox`
  in column 0). In `GLDailyRates.xaml`'s Cell Reference row, the control spans
  `Grid.Column="1" Grid.ColumnSpan="2"` of the outer row Grid - but a leftover
  `<Border Grid.Column="2" ... Background="Transparent"/>` spacer was declared
  immediately after it in the same Grid. WPF hit-tests a `Background="Transparent"`
  element same as any opaque one (unlike a `null`/unset Background, which lets clicks
  pass through), and later-declared siblings paint on top - so this spacer sat directly
  over the right edge of the control, exactly where `btnEdit`/`btnClear` are, silently
  swallowing every click meant for them while leaving the left portion (the read-only
  text box) unaffected - matching the reported symptom precisely. `GLGetPeriod.xaml`'s
  equivalent Reference row has no such trailing Border, which is why it worked there. The
  same spacer pattern elsewhere in `GLDailyRates.xaml` (e.g. the Conversion Type row) is
  harmless, since those rows don't have a real interactive control spanning under it.
  Fixed by deleting the redundant spacer Border from the Cell Reference row, matching
  `GLGetPeriod.xaml`'s pattern exactly.
  **Status: same bug found on the `11.1.0-window-flash-redo`/`main`/`11.1.0` branches too
  (this one, `wpfui-removal-phase1`, has its own copy of `GLDailyRates.xaml` under a
  different base class - `views:BaseWindow` in AIPowered here vs. `utils:DpiAwareWindow`
  elsewhere - but the same Cell Reference row/spacer shape); fixed independently on each,
  in both FinalWorkingCode and AIPowered.

## `Drilldowns\DD_BL.cs` / `DD_JL.cs` / `DD_SL.cs`

- **GLWaitWindow processing title missing or wrong for some drilldowns**: reported as
  the processing/wait window not showing the drilldown's full name, or showing the wrong
  one, for some drilldown types. `GLWaitWindow.xaml`'s `txtTitle` defaults to
  "Refreshing Data" until `SetProcessTitle(...)` is called.
  - `DrilldownBl.ProcessBLDrilldown` (handles ddType `BL`, `BL_JL`, `BL_SL`, and `UF` -
    see `AddinModule.RunBalanceDrilldownAsync`) never called `SetProcessTitle` at all, so
    the window was stuck on the XAML default "Refreshing Data" for every one of those
    four drilldown types, regardless of which was actually running.
  - `DrilldownJl.ProcessJLDrilldown` (handles ddType `JL`, `BLDD_SL`, and `BLDD_UF` - see
    `AddinModule.RibJournalDD_OnClick`/`RibBalancesDDToSubLedger_OnClick`/
    `RibBalancesDDToUnified_OnClick`) stored `_ddType` in a field but hardcoded the title
    to the literal string `"Journals Drilldown"` regardless of its value - so the two
    Balances-Drilldown-to-X types launched through this class showed "Journals Drilldown"
    instead of their real names.
  - `DrilldownSl` hardcoded `"Subledgers Drilldown"` (lowercase "l"), which only differs
    from `DrilldownType.SL`'s canonical `[Description("SubLedgers Drilldown")]` by
    casing, but was still inconsistent with the single source of truth for these display
    strings.
  `Common\DrilldownMetadata.GetDisplay(DrilldownType)` (backed by
  `Common\DrilldownType.cs`'s `[Description(...)]` attributes) already existed as that
  source of truth and was already used correctly elsewhere (e.g.
  `DDDatatoWorksheet.cs`'s toast messages), just not wired into these three progress-window
  title call sites.
  Fixed by having `DrilldownBl`/`DrilldownJl` parse their own `_DDType`/`_ddType` field
  via `Enum.TryParse<DrilldownType>` and pass `DrilldownMetadata.GetDisplay(ddEnum)` as
  the title (falling back to the raw string if parsing fails), and switching `DrilldownSl`
  to call `DrilldownMetadata.GetDisplay(DrilldownType.SL)` instead of its hardcoded
  literal. Build-verified.
  **Status: fixed in both FinalWorkingCode and AIPowered.** AIPowered's
  `GLSense.Addin.Core\Drilldowns\DD_BL.cs`/`DD_JL.cs`/`DD_SL.cs` had the exact same three
  gaps and got the identical fix - see AIPowered's `CLAUDE.md` section 42.
  in both FinalWorkingCode and AIPowered.

## `Helpers\LogHelper.cs`

- **20MB log-file rollover used NLog's "Legacy/unstable" archive handler, and archived
  filenames carried no date**: `FileName` is a dynamic layout (`${date:format=dd-MMM-yyyy}`,
  see the header comment above about the log file being per-day), and the archive config
  additionally set `ArchiveFileName = "...\GLSense_Logs_{#}.log"`. NLog's own wiki warns
  this combination ("Dynamic FileName Archive Logic" + an explicit `ArchiveFileName`) causes
  "unexpected archive behavior" - confirmed by tracing NLog 6.1.4's own source
  (`FileTarget.cs`'s `CreateFileArchiveHandler`): merely setting `ArchiveFileName` at all,
  regardless of its content, forces the `LegacyArchiveFileNameHandler` path, which the
  source itself comments as `"Legacy / unstable because file-move can fail because of
  file-locks from other applications"` - a real risk here since this target also sets
  `KeepFileOpen = true` (an exclusive lock on the active file). Separately, `{#}` is
  deprecated syntax in NLog v6 (superseded by `ArchiveSuffixFormat`); its legacy
  compatibility shim only strips `{#}` when preceded by `.`/`_`/`-`, so archived files
  were named like `GLSense_Logs_00.log`, `GLSense_Logs_01.log` - the date was lost, and a
  size-rollover on one day's file shared the same flat sequence-number pool as any other
  day's rollovers, since nothing in the archive name distinguished dates.
  Fixed by removing `ArchiveFileName` entirely and setting `ArchiveSuffixFormat = "({0})"`
  instead. This routes size-based rollover through NLog 6's `RollingArchiveFileHandler`
  ("Updated dynamic sequence handling without file-move-logic" per its own source comment)
  - it opens a new, already-numbered file instead of renaming the full one, so there's no
  lock contention with `KeepFileOpen`. Per `FileTarget.cs`'s `BuildFullFilePath`, the suffix
  is only appended once `sequenceNumber > 0`, so the day's first/active chunk stays plain
  (`GLSense_Logs_{date}.log`), and each subsequent 20MB rollover produces
  `GLSense_Logs_{date}(1).log`, `(2).log`, etc. Numbering is naturally scoped per day too,
  since the wildcard NLog uses internally to find the next sequence number is derived from
  the already-dated active filename.
  Verified two ways: (1) a standalone NLog 6.1.4 console harness reproducing this exact
  `FileTarget` config against a 10KB threshold produced `GLSense_Logs_<date>.log` through
  `<date>(6).log` cleanly, no overwrites; (2) a real Excel run with
  `AppConstants.LogMaxFileSizeBytes` temporarily set to 10KB produced
  `GLSense_Logs_31-Aug-2026.log` through `(4).log` in the real logs folder, each ~10-11KB,
  content chronologically intact across the split (cross-checked via embedded HTTP response
  `Date:` headers in the logged API traffic). `LogMaxFileSizeBytes` was reverted to 20MB
  (`20 * 1024 * 1024`) after the test.
  Note: `FileTarget.Header` (the "Environment Snapshot" block) is written by NLog whenever
  it creates a new physical file - this was already true before this fix (any rollover, old
  handler or new, triggers it), so a 20MB size-rollover in production will still re-emit the
  header into the new file, not just once per day as the header's own placement comment
  assumes. Rare in practice at 20MB and not a regression from this fix, just worth knowing.
  **Status: fixed in both FinalWorkingCode and AIPowered.** AIPowered's
  `GLSense.Shared\Logger.cs` had the exact same `ArchiveFileName = "...\GLSense_Logs_{#}.log"`
  shape and got the identical fix - see AIPowered's `CLAUDE.md` section 43.

## `Views\AppOverlay.xaml.cs` and multiple `Views\*.xaml.cs` (GLJobsMonitor et al.)

- **GLJobsMonitor "Download Logs" window blurs but no success/error toast shown,
  intermittently on repeated clicks**: reported as the window going blurred without a
  message after clicking Download Logs, worse the more the user clicked - correctly
  suspected as a race condition. Root cause traced to two compounding gaps:
  1. None of `GLJobsMonitor.xaml.cs`'s footer buttons (Refresh/Download Logs/Download
     Outputs/Delete/Delete All) had a re-entrancy guard, so a second click before the
     first click's async operation finished started a second, concurrent call into
     `GLSubmittedJobsViewModel`, both driving the single shared `AppOverlayControl`.
  2. `AppOverlay.HideBusyAsync()` tracked its storyboard-completion callback in one
     instance field, `_hideBusyHandler`. When two `HideBusyAsync()` calls raced (from
     two overlapping operations, or from the busy overlay's own Cancel button firing
     `HideBusyAsync()` while the operation's own completion code called it again a
     moment later - `cancelAction` here doesn't actually cancel the underlying async
     work, it only hides the overlay early), the second call unsubscribed and
     discarded the first call's completion handler before it ever fired, and
     restarted the fade-out storyboard from scratch. The first call's
     `TaskCompletionSource` was then never completed, so its `await HideBusyAsync()` -
     called right before the success/error toast in every caller (e.g.
     `GLSubmittedJobsViewModel.DownloadLogsAsync`) - hung forever, and that toast never
     showed, while the overlay was left in whatever visual state the second call's
     animation produced.
  Fixed in two places:
  - `AppOverlay.HideBusyAsync()`: added a `_pendingHideBusyTcs` list. If a hide
    animation is already in flight (`_hideBusyHandler != null`) when a new
    `HideBusyAsync()` call arrives, it no longer steals/restarts the storyboard - it
    just adds its `TaskCompletionSource` to the pending list and lets the in-flight
    animation's completion handler (`CompletePendingHideBusy()`) resolve every pending
    caller at once. This is shared infrastructure used by every window that hosts an
    `AppOverlay`, so this half of the fix protects all of them, not just
    GLJobsMonitor.
  - Per-window re-entrancy guards, added to every window found (via a full audit of
    `Views\*.xaml.cs`) to have an `async void` button-click handler that touches the
    shared overlay with no existing guard: `GLJobsMonitor.xaml.cs` (all five footer
    buttons, plus the initial `Window_Loaded` load - one shared `_actionInProgress`
    flag + `SetActionButtonsEnabled(bool)`, since only one of these operations should
    ever run at a time regardless of which button started it),
    `GLDrilldownCustomization.xaml.cs` (`BtnSaveLocally_Click`), `GLLOVs.xaml.cs`
    (`CmdSubmit_Click`), `GLRollerGroups.xaml.cs` (`BtnOK_Click`),
    `GLSegmentValues.xaml.cs` (`BtnOK_Click`) - each via `if (_actionInProgress)
    return;` + disabling its own button for the duration, mirroring the pattern
    `GLSegmentDiscovery.xaml.cs`'s `BtnSubmit_Click` already used for the unrelated
    Explode-All double-click freeze bug (see that section above) - `if
    (!btnSubmit.IsEnabled) return;`.
    `GLCubeDetails.xaml.cs` (`BtnValidateCube_Click`/`BtnOK_Click`) and
    `GLUserConfig.xaml.cs` (`CmdSave_Click`/`CmdReset_Click`) got a narrower,
    same-button-only guard (`if (!btn.IsEnabled) return;`, toggled per-button) rather
    than a guard shared across both buttons in the pair, since those two already use a
    shared `_activeCancellation` field so that clicking one deliberately cancels an
    in-flight operation from the other (e.g. OK cancelling an in-flight Validate) -
    existing, intended behavior this fix does not change. `GLUserConfig.xaml.cs`'s
    Save/Reset buttons have no `x:Name` in XAML, so the guard toggles `IsEnabled` via
    `sender` instead of a named field.
  Audited every `Views\*.xaml.cs` file for this shape; windows with only synchronous
  click handlers (no `async void` touching the overlay) were left unchanged since they
  can't race this way.
  Build-verified (full solution). Needs the identical port to AIPowered's
  `GLSense.Addin.Core\Views\AppOverlay.xaml.cs`/`GLJobsMonitor.xaml.cs` (confirmed to
  have the exact same `_hideBusyHandler` shape) and its other affected windows.
  **Status: fixed in FinalWorkingCode and AIPowered.**

- **Correction - the fix above didn't fully resolve it: toast still appeared while the
  busy overlay was still visible, and closed without waiting its full duration**
  (reported via `videoframe_26987.png`, showing the "Downloading logs..." spinner and
  the "Logs downloaded to..." toast on screen at once). Root cause is a second, deeper
  bug the `_hideBusyHandler`/re-entrancy fix above never touched: `GLJobsMonitor.xaml.cs`
  wired `ShowInfoAsyncAction`/`ShowWarningAsyncAction`/`ShowStatusAsyncAction`/
  `ShowBusyAction`/`HideBusyAsyncAction` as `async () => await
  Dispatcher.InvokeAsync(async () => await AppOverlayControl.XyzAsync(...))`. This is a
  classic WPF `Dispatcher.InvokeAsync` gotcha: since the inner delegate is itself
  `async`, C# infers `Dispatcher.InvokeAsync<TResult>(Func<TResult> callback)` with
  `TResult = Task` - the `DispatcherOperation<Task>` is considered *complete* as soon as
  the delegate returns control at its own first `await` (handing back a still-pending
  `Task` as its "result"), not when that inner `Task` actually finishes. The outer
  `await Dispatcher.InvokeAsync(...)` awaits the operation, receives that pending `Task`,
  and never awaits it further - so `HideBusyAsyncAction()`/`ShowInfoAsyncAction()` were
  returning to `GLSubmittedJobsViewModel.DownloadLogsAsync` (and every other caller)
  almost immediately: before `AppOverlay.HideBusyAsync()` had actually collapsed the busy
  overlay, and before `ShowInfoAsync()`'s toast had run for its real duration - explaining
  both halves of the reported symptom (overlay+toast overlapping, and the toast's
  lifetime no longer being honored by anything awaiting it).
  This exact shape (and its fix) already existed once in this codebase -
  `GLWaitWindow.ShowConfirmToastAsync` uses `Dispatcher.InvokeAsync(() =>
  AppOverlayControl.ShowConfirmAsync(message)).Task.Unwrap()` specifically to avoid it -
  but `GLJobsMonitor.xaml.cs`'s constructor wiring (added independently) never used that
  pattern.
  Fixed by switching all five `GLJobsMonitor.xaml.cs` delegates to the same non-async
  delegate + `.Task.Unwrap()` shape: e.g. `HideBusyAsyncAction = () =>
  Dispatcher.InvokeAsync(() => AppOverlayControl.HideBusyAsync()).Task.Unwrap()`. Passing
  a plain (non-`async`) lambda makes `Dispatcher.InvokeAsync<Task>` hand back the real
  inner `Task` from `.Task` (a `Task<Task>`), and `.Unwrap()` turns that into a single
  `Task` that only completes when the real async work does. Needed a new `using
  System.Threading.Tasks;` in `GLJobsMonitor.xaml.cs` for `Unwrap()` to resolve.
  This same `Dispatcher.InvokeAsync(async () => await ...)` shape also existed in several
  other windows' constructors and helper methods, and was fixed there too in a follow-up
  pass (same `.Task.Unwrap()` treatment throughout):
  - `GLBalanceConfigurator.xaml.cs`, `GLDailyRates.xaml.cs`, `GLGetPeriod.xaml.cs`,
    `GLGetPeriodByDate.xaml.cs`, `GLGetPeriodByYear.xaml.cs`, `GLGetPeriodDetails.xaml.cs`,
    `GLGetPeriodStartEnd.xaml.cs`, `GLRollerGroups.xaml.cs`, `GLSegmentFunctions.xaml.cs`,
    `GLSegmentRef.xaml.cs`, `GLSegmentValues.xaml.cs`, `GLLOVs.xaml.cs` - ctor wiring of
    `ShowBusyAction`/`ShowWarningAsyncAction`/`HideBusyAsyncAction` (and, for the five
    `GLGetPeriod*` windows, a second standalone `HideBusyAsync()` call later in the
    file). `GLLOVs.xaml.cs`'s `HideBusyAsyncAction` had a slightly different but equally
    broken variant - `async () => await Dispatcher.InvokeAsync(() => ...)` (inner
    delegate not async, but the outer `await` on the `DispatcherOperation<Task>` still
    only unwraps to the inner `Task` once and never awaits *that* - same missing
    `.Task.Unwrap()` fix applies).
  - `GLConfiguratorPane.RelaunchPane()` and `GLCubeDetails.UpdateGridAsync()` - same
    shape, not overlay-related (a WPF control reload and a DataGrid population + a
    trailing async `DgGridUpdate` call respectively); the latter could let its caller's
    `finally { HideBusyAsync() }` hide the busy overlay before the grid actually finished
    populating. Both split into a named async local function passed (undecorated) to
    `Dispatcher.InvokeAsync(...).Task.Unwrap()`, since their bodies do real synchronous
    work before/around the inner `await`, not just a single call to forward.
  - `GLLogin.xaml.cs` (two identical `finally` blocks) - `await Dispatcher.InvokeAsync(async
    () => { await AppOverlayControl.HideBusyAsync(); webView.Visibility = Visibility.Visible;
    });` had the same issue: `webView.Visibility` could be set (or the whole await return)
    before `HideBusyAsync()` genuinely finished. Same named-local-function fix.
  - `GLUserConfig.xaml.cs` - six near-identical `Hide-busy-and-show-<Error/Success/Warn/
    Info>Async` helpers all had this exact shape (`Dispatcher.InvokeAsync(async () => {
    await AppOverlayControl.HideBusyAsync(); await AppOverlayControl.ShowXAsync(...); })`)
    - the same class of bug as the originally-reported GLJobsMonitor symptom, just not
    reported for this window yet.
  Each file needing it got `using System.Threading.Tasks;` added for `.Unwrap()` to
  resolve (`GLJobsMonitor.xaml.cs`, `GLDailyRates.xaml.cs`) - most already had it.
  Build-verified (`GLSense.sln`, Debug config, full solution).
  **Status: fixed in FinalWorkingCode only so far** - not yet ported to AIPowered.

## `AddinModule.cs`

- **No confirmation before deleting a saved drilldown customization**: `RibDDDeleteConfiguration_OnClick`
  deleted the saved customization for the selected cube (`DrilldownMetadataXmlStore.Delete`)
  immediately on click, with no chance to back out of an accidental click.
  Fixed by prompting with the existing `GLMessageWindow` (via
  `CommonFunctions.GLSenseMessage(..., MessageBoxIcon.Question, MessageBoxButtons.YesNo)`,
  the same pattern already used elsewhere, e.g. the chart-of-account-change prompt in
  `RunBalanceDrilldownAsync`) before deleting, with wording calling out that the deletion
  cannot be undone. Anything other than `Yes` (`No`, or closing the window) returns
  without touching the store.
  **Status: fixed in FinalWorkingCode and AIPowered.**

## `ViewModels\GLConfiguratorViewModel.cs`

- **Budget accidentally hidden from Actual Flag when Balance Type is CTD**: `IsBalanceTypeSupportingBudget()`
  only allowed PTD/YTD/QTD/PJTD, omitting CTD - so `UpdateActualFlagsForConditions()`
  (which calls it to decide `hideBudget`) hid `Budget` from the Actual Flag dropdown
  whenever Balance Type was CTD, even though Budget is a valid Actual Flag for CTD.
  This contradicted the code's own intent elsewhere in the same file:
  `UpdateBalanceTypesForConditions()`'s Issue-3 comment already documents "ActualFlag=Budget
  restricts Balance Type to PTD/YTD/QTD/CTD/PJTD" and always keeps CTD in the rebuilt
  `BalanceTypes` list regardless of Actual Flag, i.e. CTD+Budget was always meant to be a
  valid combination in that direction - `IsBalanceTypeSupportingBudget()` just never
  matched it in the reverse direction (Balance Type → Actual Flag options).
  Fixed by adding `AppConstants.BalanceTypeCTD` to `IsBalanceTypeSupportingBudget()`'s
  allowed list.
  **Status: fixed in FinalWorkingCode and AIPowered.**

## `Utilities\CommonMethods.cs` / new `Utilities\ComMessageFilter.cs`

- **Excel hangs on Hide Rows with Zeros / Unhide Rows if the user clicks into Excel while
  the process popup is showing** (reported via `GLSense_Logs_10-Sep-2026.log`, GLSense
  11.1.0 - confirmed present, byte-identical row-hide/unhide code and `CommonMethods.cs`
  between `11.1.0` and `11.1.1`). `RowProcessor.ExecuteAsync` (`AddinModule.cs`) disables
  `ScreenUpdating`/`DisplayAlerts`/`EnableEvents`, shows `GLWaitWindow` **non-modally**
  (`DpiAwareWindow.ShowWithOwner()` just calls `this.Show()`, not `ShowDialog()` - Excel
  behind the popup stays fully interactive), then loops setting `RowHeight` on Excel COM
  ranges with `await Task.Yield()`/`Dispatcher.InvokeAsync` between batches. Because the
  popup is non-modal and the loop repeatedly yields to the message pump, a user click into
  Excel during that window races with GLSense's own in-flight COM calls - Excel's
  automation layer rejects the incoming call as busy (`COMException 0x800AC472`,
  `VBA_E_IGNORE`). The codebase had no `IOleMessageFilter`/`CoRegisterMessageFilter`
  registered anywhere, which is the standard mechanism that would otherwise retry a
  busy-rejected automation call transparently instead of throwing. That exception then
  cascaded into cleanup: `CommonMethods.EnableExcelSettings()` set `ScreenUpdating`/
  `DisplayAlerts`/`EnableEvents` back to `true` **sequentially with no per-property
  handling** - if the first line (`ScreenUpdating = true`) hit the same busy rejection,
  the method threw immediately and never reached the other two properties, and
  `TryEnableExcelSettings` (the `finally`-block wrapper) just logged and swallowed it with
  no retry. Result: `ScreenUpdating` stuck at `false` with no recovery path - Excel stops
  redrawing and looks completely hung. The log's `16:17:33` and `17:31:22` entries show
  this exact sequence: `GetBalanceTotalRange`/`RowHeight` COM error → `Failed to enable
  Excel settings` → `Failed to restore Excel settings after RowProcessor.ExecuteAsync`.
  Fixed two ways:
  1. New `Utilities\ComMessageFilter.cs`: registers the classic OLE busy-retry
     `IOleMessageFilter` (`CoRegisterMessageFilter`) for the whole process, in
     `AddinModule_AddinInitialize`, revoked in `AddinModule_AddinBeginShutdown`. This lets
     a transient "Excel is busy" rejection retry automatically instead of throwing,
     addressing the underlying race for every COM call made from this add-in, not just
     the row hide/unhide path.
  2. `CommonMethods.cs`: `DisableExcelSettings()`/`EnableExcelSettings()` now set each of
     the three properties independently through a new `TrySetComProperty()` helper that
     retries up to 3 times (150ms apart) on a `COMException` before giving up, and no
     longer abandon the remaining properties when one throws. `DisableExcelSettings()`
     additionally rolls back whatever it did manage to disable if it can't fully succeed,
     so a partial failure never leaves e.g. `ScreenUpdating` stuck `false` with nothing
     queued to restore it (previously, `RowProcessor.ExecuteAsync` called
     `TryDisableExcelSettings` *before* its own `try`/`finally`, so a partial-disable
     failure there returned early with no `EnableExcelSettings` call ever reached).
  Since every `GLWaitWindow` non-modal-popup call site (`BalanceRefresh.cs`, `DD_BL.cs`,
  `DD_JL.cs`, `DD_SL.cs`, `DD_ExcelPrecedents.cs`, `DrillCellHighlighter.cs`,
  `PeriodsDiscoverer.cs`, `SegmentDiscoverer.cs` - found via a full `Show()`/
  `ShowDialog()` audit, see below) already routes through this same
  `CommonMethods.Disable/EnableExcelSettings`, this fix covers the identical race in all
  of them, not only Hide/Unhide Rows.
  Build-verified (`GLSense.csproj`, Debug config).
  **Status: fixed in FinalWorkingCode `11.1.0` and `11.1.1` (cherry-picked cleanly, no
  code differences between the branches) - still needs `11.1.2` and AIPowered's identical
  `GLSense.Addin.Core\Utilities\CommonMethods.cs`.**

  **`Show()` vs `ShowDialog()` audit (requested alongside this fix)**: repo-wide search of
  every `Window.Show()`/`ShowDialog()`/`ShowWithOwner()`/`ShowDialogWithOwner()` call in
  `GLSense\**\*.cs`.
  - **Non-modal on purpose, same exposure as the bug above (all `GLWaitWindow`
    progress/busy popups, all go through `CommonMethods.Disable/EnableExcelSettings`,
    now covered by the fix above)**: `AddinModule.cs` (`RowProcessor` - the reported bug),
    `Drilldowns\BalanceRefresh.cs`, `Drilldowns\DD_BL.cs`, `Drilldowns\DD_JL.cs`,
    `Drilldowns\DD_SL.cs`, `Drilldowns\DD_ExcelPrecedents.cs` (calls `SetExcelOwner()` +
    `Show()` directly instead of the `ShowWithOwner()` helper, same non-modal shape),
    `Drilldowns\DrillCellHighlighter.cs`, `Utilities\PeriodsDiscoverer.cs`,
    `Utilities\SegmentDiscoverer.cs`.
  - **Non-modal on purpose, unrelated to this bug (no Excel COM loop running while
    shown)**: `AddinModule.cs`'s `blpane.Show()` (a docked `ADXTaskPane` UserControl, not
    a `Window`), `Utilities\WebView2NavigationResilience.cs`'s `popup.Show()`,
    `Utilities\WindowLoadingPlaceholder.cs` (the shared cross-window loading placeholder),
    `Utilities\WpfWarmup.cs`'s off-screen invisible warm-up window (see the "Blank window
    on open" section above - deliberately never shown to the user).
  - **Everything else already modal** via `ShowDialogWithOwner()`/`ShowDialog()` - the
    large majority of real data/config windows, plus `Helpers\SnapshotDialogHelper.cs`,
    `Views\GLAccountsRef.xaml.cs`, and `GLMessageWindow` (`Utilities\CommonFunctions.cs`).
  No changes made from this audit alone - the `GLWaitWindow` popups are non-modal by
  design (so their Cancel button/live progress text stay usable while a long operation
  runs), and the message-filter + retry fix above addresses the actual race without
  changing that UX. Flagging in case there's an appetite to also make `GLWaitWindow`
  application-modal as a second layer of defense - that would prevent this specific race
  outright (no click can reach Excel while it's up) but is a bigger behavior change than
  what was asked for here.

## `Views\GLDrilldownDeleteCustomization.xaml`/`.xaml.cs`, `Common\DrilldownMetadataXmlStore.cs`, `AddinModule.cs` (OISR-22390 follow-up)

- **Testing-only `LogInfo` call left dumping the full raw drilldown-metadata JSON**:
  `DrilldownMetadataXmlStore.Save` had `LogUtility.LogInfo(rawJson)` at its top, added
  while testing the reading of drilldown customization removal - `LogInfo` writes
  regardless of the ribbon's Debug-mode toggle (see `LogUtility.cs`), so this was
  logging the entire raw API response on every save in production too. Switched to
  `LogUtility.LogDebug(rawJson)`, matching this same method's own `LogDebug` a few lines
  below it.

- **Delete window listed drilldown types with 0 columns saved**: `GLDrilldownDeleteCustomization`'s
  picker showed every DD type `DrilldownMetadataXmlStore.GetSavedTypeSummaries` returned
  for the cube, including ones with `RecordCount == 0` (e.g. `SubLedgers`/`Unified` on a
  cube where those types were saved but ended up empty) - nothing meaningful to delete
  for those rows. Fixed by filtering `savedTypes` to `RecordCount >= 1` right where
  `AddinModule.RibDDDeleteConfiguration_OnClick` fetches them, before both the "nothing
  saved for this cube" safeguard check and the window construction - so a cube whose
  only saved types are all empty now correctly hits the "no drilldown customizations
  exist" message instead of opening a picker with 0 meaningful rows.

- **Row-selection color matched Segment Configurator's "summary account" highlight**
  instead of a real "selected" color: the DataGrid's `RowStyle` had a
  `DataTrigger Binding="{Binding IsSelected}"` (checkbox-driven selection, since native
  `DataGridRow.IsSelected`/`HighlightBrushKey` are deliberately overridden to transparent
  in this window) set to `#FFF8E1` - visually indistinguishable from `#FFFFF0`, the color
  `GLSegmentValues.xaml`/`GLSegmentRef.xaml`/`GLLOVs.xaml` use for their unrelated
  `IsSummaryAccount` highlight, not an actual selection color. Every other DGV in this
  codebase that has a real "selected" indicator (`GLCubeDetails`, `GLJobsMonitor`'s native
  `IsSelected` trigger, `GLSegmentValues`/`GLSegmentRef`'s primary grids, `GLLOVs`) uses
  `#9bcee4` background + `#2E86AB` border + white foreground. Changed this window's
  checkbox-driven `IsSelected` `DataTrigger` to the same three setters, so a checked row
  now reads visually the same as "selected" everywhere else in the app.

- **Cube Name tooltip showed the label but a blank value**: added a tooltip to the Cube
  Name info bar (reported missing, then reported blank once added) whose value
  `TextBlock` originally used `{Binding Text, ElementName=txtCubeName}` - `ElementName`
  bindings can't resolve across a `ToolTip`'s own separate `NameScope` (like
  `ContextMenu`/`Popup`, a `ToolTip`'s content is a logically disconnected tree until it
  opens), so the binding silently returned nothing even though the label rendered fine.
  Fixed by naming the tooltip's own value `TextBlock` (`txtCubeNameTooltip` - still
  reachable as a code-behind field regardless of `NameScope`, since `x:Name`
  field-generation via `InitializeComponent`/`IComponentConnector.Connect` isn't affected
  by it) and setting its `Text` directly in the constructor alongside `txtCubeName.Text`,
  instead of relying on a binding at all.

- **DataGrid intermittently clipped or scrolled its last row, even for as few as 2-4
  rows**: initial diagnosis (disabling row virtualization, then a `Loaded`-triggered
  `RefreshWindowLayout()` re-fit pass) reduced but didn't fully fix this - a live test
  comparing a 2-row cube against a 4-row cube showed both opening at the *exact same*
  window height, proving the real row count never affected the computed window size at
  all. Root cause: WPF measures a Grid `Star` (`Height="*"`) row as effectively
  zero-height whenever the Grid itself is measured under an infinite constraint (there's
  no "total" to distribute a Star share of) - which is exactly what `DpiAwareWindow.
  FitToAvailableWorkArea` does (`root.Measure(Infinity, Infinity)`) to auto-size this
  window to its content from `OnSourceInitialized`. So the DataGrid's own row (`Grid.Row=
  "2"`, `Height="*"`) never contributed to the window's measured desired height,
  regardless of row count - the window just settled at whatever `MinHeight`/other-chrome
  size it always would, and the DataGrid was squeezed into whatever leftover space that
  left, clipping/scrolling as soon as there were more than a couple of rows. A
  `RowDefinition`'s (or a child's own) explicit `MinHeight` IS honored even under this
  "Star measured as zero" behavior, so `dgTypes.MinHeight` is now set explicitly in the
  constructor to the DataGrid's real required height - column header (38) + one row (36)
  per saved type - plus a 24px slack buffer (a real 4-row test showed the exact sum alone
  still clipped the bottom row by roughly half its height, from a rounding/DPI difference
  between the infinite measure pass and the window's real, finite Arrange pass). The
  window now grows to fit however many rows exist (still capped by the existing
  `MinHeight`/`MaxHeight` - 380/560 - and `DpiAwareWindow`'s own work-area clamp), with no
  scrollbar unless the data genuinely exceeds `MaxHeight`. `EnableRowVirtualization=
  "False"` was also added to the DataGrid from the initial diagnosis pass (harmless,
  negligible cost since this list is never more than the 4 known drilldown types) and the
  `Loaded`-triggered `await Dispatcher.InvokeAsync(() => RefreshWindowLayout(),
  DispatcherPriority.Render);` call (matching `GLSegmentValues.xaml.cs`/`GLSegmentRef.
  xaml.cs`'s own post-async-load pattern) is kept as a safety net for DPI changes, but
  neither of those was the actual fix - `dgTypes.MinHeight` is.
  Build-verified (`GLSense.sln`, Debug config and Release config, full solution).

**Status: fixed in FinalWorkingCode on `11.1.0`, `11.1.1`, and `11.1.2` (cherry-picked
cleanly onto all three - same feature/files present on all of them). Ported to AIPowered
on `11.1.2` **only** (per request) - see AIPowered's `CLAUDE.md` item 52 for that port;
the underlying per-type delete picker feature (item 49 there) doesn't exist on AIPowered's
`11.1.0`/`11.1.1`/`main` yet, so there was nothing to port these follow-up fixes onto
there.**

## `Views\GLSegmentValues.xaml`/`.xaml.cs` and `Views\GLRollerGroups.xaml`/`.xaml.cs`

- **Overwrite/Insert and By Rows/By Columns stayed enabled after unchecking "Write to
  Multiple Rows/Columns"** (reported via `MultiRows.png`, showing all four radio buttons
  still enabled/clickable with the checkbox unchecked). `IsMultipleRowsEnabled` and
  `IsMultipleRowsChecked` are two different things on both windows' ViewModels
  (`SegmentSelectorViewModel`/`SimpleSegmentViewModel`): `Enabled` is true only when the
  right-grid's selected items all belong to a single distinct segment (i.e. whether the
  checkbox is *available* at all), while `Checked` is the actual on/off state the user
  toggles - unchecking it means every selected value gets written into one single cell,
  at which point Overwrite/Insert (which cell(s) to write into) and By Rows/By Columns
  (which orientation to spread across) have nothing left to act on. Both XAML files had
  all four radio buttons' `IsEnabled` bound to `IsMultipleRowsEnabled` instead of
  `IsMultipleRowsChecked` - so unchecking the box while the selection still belonged to a
  single segment (leaving `Enabled=true`) left all four looking and behaving as if still
  live, exactly matching the screenshot.
  This was more than cosmetic: both code-behinds' `PerformInsertIfNeeded` only checks
  `rbInsert.IsChecked` (not any enabled/disabled state) before inserting a row/column and
  shifting existing content - so a user who picked Insert while checked, then unchecked
  the box, still got a spurious Insert-and-shift on the single-cell write path.
  Fixed by rebinding all four radios' `IsEnabled` to `IsMultipleRowsChecked` in both XAML
  files, and updating both code-behinds' `Vm_PropertyChanged` (previously resetting
  `rbOverwrite`/`rbByRows` back to checked-by-default only when `IsMultipleRowsEnabled`
  went false) to key off `IsMultipleRowsChecked` going false instead - this still covers
  the pre-existing multi-segment-disables-the-checkbox case (which also drives
  `IsMultipleRowsChecked` to false, per `UpdateNonRefWindowState`/the equivalent in
  `SimpleSegmentViewModel`), plus the newly-reachable manual-uncheck case.
  `GLSegmentRef.xaml` (the third window sharing `SegmentSelectorViewModel`, in "Ref"
  mode) has no equivalent UI at all - confirmed via grep, out of scope.
  Build-verified (`GLSense.sln`, Debug config, full solution).
  **Status: fixed in FinalWorkingCode on `11.1.1`, `11.1.2` (needs the identical port to
  AIPowered's `GLSense.Addin.Core\Views\GLSegmentValues.xaml(.cs)`/
  `GLRollerGroups.xaml(.cs)` on `11.1.2`).**

## `Drilldowns\DD_SL.cs`

- **Excel hangs/becomes unresponsive after "Current selection is empty!" on a Subledger
  drilldown**: reported as - performing a Subledger drilldown from the Journal Drilldown
  sheet (double-clicking an `Accounted_Credit_Amount` cell with no balance) shows "Current
  selection is empty!", and after clicking OK, Excel becomes unresponsive/hangs.
  Root cause: `DrilldownSl.ProcessSLDrilldown()` called `CommonMethods.TryDisableExcelSettings(...)`
  (sets `ScreenUpdating`/`DisplayAlerts`/`EnableEvents` all to `false`), then ran
  `IsValidSingleColumnSelection`/`HasAnyValue`/`IsInRange`/the header-index lookup as a flat
  sequence of early `return`s **outside of any try/finally** - only the later,
  actual-drilldown phase (after all of those checks pass) was wrapped in a try/finally that
  calls `CommonMethods.TryEnableExcelSettings(...)`. `HasAnyValue(SlRange)` returning `false`
  for an empty cell shows the "Current selection is empty!" message box and then hits
  exactly one of these unguarded early returns - leaving Excel with `ScreenUpdating=false`/
  `EnableEvents=false` permanently, with nothing left in the call chain to ever restore
  them. Not a genuine deadlock: Excel simply stops redrawing (`ScreenUpdating=false`) and
  stops responding to further events (`EnableEvents=false`), indistinguishable from a hang
  to the user. Confirmed via direct comparison against `DD_BL.cs`'s `ProcessBLDrilldown`/
  `DD_JL.cs`'s `ProcessJLDrilldown` in this same project, both of which already wrap their
  entire body (including every validation early-return) in one outer try/finally with a
  single `TryEnableExcelSettings` call - `DD_SL.cs` was the one file that deviated from
  that already-established, correct pattern.
  Fixed by wrapping everything from right after the successful `TryDisableExcelSettings()`
  call through the end of the method in one outer try/finally, moving the single
  `TryEnableExcelSettings(...)` call into that outer `finally` (removed from the old inner
  finally, which still handles `_ctsHelper` disposal/`SafelyCloseWindowAsync()` exactly as
  before). No business logic changed - purely a control-flow fix, matching `DD_BL.cs`/
  `DD_JL.cs`'s existing pattern.
  Build-verified (`GLSense.csproj`, Debug config).
  **Status: fixed in both FinalWorkingCode and AIPowered.** See AIPowered's `CLAUDE.md`
  section 47 for the identical port.

- **Whole-codebase audit for the same bug shape (performed on `11.1.1`, this fix's home
  branch), requested directly after the fix above**: checked every call site of
  `DisableExcelSettings`/`TryDisableExcelSettings`/`EnableExcelSettings`/
  `TryEnableExcelSettings` in FinalWorkingCode, plus every direct `ScreenUpdating`/
  `DisplayAlerts`/`EnableEvents`/`Calculation` toggle that bypasses those helpers, for
  whether every early `return` between the disable and its matching restore is actually
  covered by a try/finally (i.e. the exact structural gap `DD_SL.cs` had). **`DD_SL.cs`
  was the only occurrence** - every other site already follows the safe pattern:
  - `DD_BL.cs` (`ProcessBLDrilldown`), `DD_JL.cs` (`ProcessJLDrilldown`) - whole body in
    one try/finally.
  - `AddinModule.cs` - all 5 sites (`SheetFollowHyperlink`, `RibHighlight_OnClick`,
    `RibRefreshRange_OnClick`, `ResetBalances`, `RowProcessor.ExecuteAsync`) disable
    inside (or immediately before) a try whose finally always re-enables.
  - `Utilities\SegmentDiscoverer.cs` (`SegmentAction`), `Utilities\PeriodsDiscoverer.cs`
    (`FillPeriods`), `Views\GLSegmentDiscovery.xaml.cs` (`BtnSubmit_Click`),
    `Views\ExcelRefEditControl.xaml.cs` (`BtnEdit_Click`) - safe.
  - `Drilldowns\DrillCellHighlighter.cs` (`RibCellHighlight_OnClick`) - safe; also
    manually restores `DisplayStatusBar`/`Interactive`/`Calculation` via a
    `snapshotTaken` flag, correctly finally-guarded.
  - `Drilldowns\DD_ExcelPrecedents.cs` - disable/enable live in separate methods
    (`ExecuteDrilldownProcess`/`CleanupResources`), but the caller's (`ProcessEPDrilldown`)
    try/finally guarantees `CleanupResources` always runs.
  - `Drilldowns\BalanceRefresh.cs` - both `SubmitSnapshotInternalAsync` and
    `RefreshBalancesInternalAsync` (via shared `InitializeAsync`/`CleanupAsync`) - safe.
  - `Drilldowns\DDDatatoWorksheet.cs` (`DD_DatetoWorksheet`) - safe, `snapshotTaken` flag
    + finally.
  - `Drilldowns\BulkRefreshProcess.cs` (`RunSnapshotInIsolatedExcelAsync`) - not this bug
    class at all: spins up its own throwaway `Excel.Application` instance, always
    `Quit()`/released in `finally`, never touches the shared `AppState.Instance.ExcelApp`.
  Read-only audit - no code changed as a result (nothing else to fix).

## `AddinModule.cs` (`RowProcessor`/`HideRowProcessor`/`UnhideRowProcessor`)

- **"Hide 0's" / "Unhide Rows" silently only ever affected the first matching cell in a
  large selection**: reported directly against a real workbook - selecting `E6:E393` (a
  sheet with ~387 `GLSense_GetBalance` formula cells, several evaluating to 0) and
  clicking "Hide 0's" did not hide the zero-balance rows across that selection. Diagnosed
  by extracting the actual `.xlsx` and reading the sheet's raw XML directly, which
  confirmed the formulas/cached values were exactly what the feature is supposed to act
  on - pointing the investigation at the code path instead of the data.
  Root cause: `CommonFunctions.GetBalanceTotalRange` builds its result by unioning
  matching formula cells **one at a time in a loop** (`totalRange = totalRange == null ?
  cell : app.Union(totalRange, cell);`). `Application.Union` never coalesces cells into a
  single contiguous block - even physically adjacent single-cell unions remain separate
  `Areas`. Unioning ~387 individual cells this way produces a `Range` with ~387 `Areas`,
  even though the source selection is one unbroken column. `HideRowProcessor`/
  `UnhideRowProcessor`'s `GetFormulaAndValueArraysAsync` then did a **bulk read** -
  `selection.Formula`/`selection.Value2` - on that multi-Area range: a well-known Excel
  COM gotcha where `.Formula`/`.Value2` on a multi-Area `Range` silently returns only the
  **first Area's** data, no error. So the old array-based `FindHideRows` only ever
  evaluated one single cell - whichever formula cell happened to be unioned first - not
  the hundreds of rows actually selected. Every other consumer of `GetBalanceTotalRange`
  (`DD_BL.cs`'s `Balance_Drilldown`, etc.) avoids this because they iterate `.Cells` one
  at a time instead of doing a bulk `.Formula`/`.Value2` read - this `RowProcessor` region
  was the one place that took the fast/bulk path, and it's exactly the one that silently
  breaks on a multi-Area result.
  Fixed by replacing `GetFormulaAndValueArraysAsync`/`CoerceTo2D`/the array-based
  `FindHideRows(object[,], object[,], int)`/`ShouldHideRow` chain with a single
  `FindHideRows(Excel.Range balanceRange)` that iterates `balanceRange.Cells` directly -
  per-cell `.Formula`/`.Value2` reads have no multi-Area restriction, and each cell
  already knows its own `.Row`, so there's no need to reconstruct row numbers from an
  array offset (the old `startRow + (r - rLo)` arithmetic, which was also subtly wrong
  for any selection with gaps between matching cells). `IsGetBalanceFormula`/`IsZero`/
  `ProcessHideRowsAsync`/`ProcessUnhideRowsByBatchesAsync` (the contiguous-run batching +
  `RowHeight` toggle logic) are all unchanged.
  **Status: fixed in both FinalWorkingCode and AIPowered.** See AIPowered's `CLAUDE.md`
  section 48 for the identical port. Not independently build-verified in this pass - no
  MSBuild/Visual Studio toolchain was available in this environment - verified instead by
  manual review and a grep confirming no remaining references to the removed helpers.
  Not yet rebuilt/tested by the user against the real repro.

  **Follow-up, before the user even rebuilt**: asked directly what happens for a
  multi-column selection like `E7:L393` - the intended behavior is per-row AND across
  every balance-formula column in that row (hide row 7 only if E7 through L7 are ALL
  zero; leave it visible if even one column's balance formula is non-zero). The
  `FindHideRows` above (and, it turns out, the ORIGINAL pre-bug `ShouldHideRow` it
  replaced - this was never correct, even before the multi-Area bug) added a row the
  moment it found ANY matching zero cell (`return true` on first match) - "any column
  zero", not "every column zero". Invisible for a single-column selection (only one
  balance-formula column per row), which is why it hadn't surfaced yet. Also confirmed,
  per the user's separate safety question, that a whole-column selection (e.g. `E:L`,
  1,048,576 rows) is not dangerous: `balanceRange` is already pre-filtered through
  Excel's native `SpecialCells(xlCellTypeFormulas)` + the `GLSense_GetBalance` substring
  match before this code ever sees it, so it only ever contains actual formula cells,
  never the full blank-row span. Fixed by rewriting `FindHideRows` to group matching
  cells by row first (`Dictionary<int, bool> rowHasNonZero`, sticky-true once any
  balance-formula cell in that row is non-zero), then only adding a row to the hide list
  if its group's flag is still `false`. A column with no `GLSense_GetBalance` formula at
  all in a given row simply never contributes an entry - it doesn't force the row into
  either bucket. `IsGetBalanceFormula`/`IsZero` themselves are unchanged; only the
  aggregation logic changed. Implemented in both codebases, still not rebuilt/tested by
  the user (this correction landed before the user's first live test).

  **Second follow-up: "brief freeze before the animation starts"** - user reported the
  wait window looked hung for a few seconds before its progress messages started
  animating. Root cause: `CommonFunctions.GetBalanceTotalRange` (still in use at this
  point) builds its result by calling `Application.Union()` **once per matching cell**,
  which for a selection like `E7:L393` (~3,000+ matching cells) means thousands of
  sequential, un-yielded COM `Union` calls plus a `.Formula` read per cell - all running
  synchronously on Excel's own UI/STA thread, entirely before the row-scanning logic or
  `ProcessHideRowsAsync` ever got a chance to yield back to the message pump. The wait
  window itself lives on its own dedicated WPF dispatcher thread
  (`WpfAppManager.InvokeOnWpfThread` equivalent), but Excel's main thread being pegged
  for that long made the whole thing look frozen regardless.
  Fixed by dropping `CommonFunctions.GetBalanceTotalRange`/`Application.Union`/
  `ExcelExternalRef.BuildExternalAddress`/`BalancesRangeAsync` entirely for this feature.
  New `ScanZeroBalanceRowsAsync` scans the user's `selection.Areas` directly - a local
  copy of `CommonFunctions.GetFormulaCellsWithinArea`'s logic
  (`SpecialCells(xlCellTypeFormulas)` + `Application.Intersect`, per this file's own
  established per-file-duplication convention) finds each Area's formula cells without
  ever building a Union chain. Each matching cell now costs one COM round trip instead of
  two-plus-a-Union, and the scan loop calls `MessageWaitWindowAsync` + `await
  Task.Yield()` every 200 cells scanned so the wait window shows real, continuously-
  updating progress ("Scanning balance formulas… (N checked)") instead of staying static
  - `token.ThrowIfCancellationRequested()` is checked every cell too, so the scan is now
  cancellable mid-flight, which it never was before. `RowProcessor.ExecuteAsync` now
  calls this once (returning a `BalanceScanResult { AnyBalanceFormulaFound, ZeroRows }`
  struct) and passes the already-computed `ZeroRows` list straight into
  `ProcessRowsCoreAsync` - `HideRowProcessor`/`UnhideRowProcessor` no longer each run
  their own separate scan. `GetBalanceTotalRange` itself is untouched and still used by
  every other drilldown that needs an actual merged `Range` object back (e.g. `DD_BL.cs`)
  - only this `RowProcessor` region stopped calling it.
  **Status: fixed in both FinalWorkingCode and AIPowered.** **User-confirmed after
  rebuild: "Hide 0's" now works correctly** - no freeze, correct all-columns-zero-in-row
  semantics, all verified together in one live test. See the follow-up immediately below
  for an issue the same test found in "Unhide Rows".

  **Follow-up: Unhide Rows re-checking zero-ness against whatever columns happen to be
  reselected - wrong criterion entirely.** Found in the same live-test pass that
  confirmed the Hide fix above. Repro: select `J10:K10` (2 cells, row 10), click "Hide
  0's" - row 10 hides correctly (both zero). Then select `I9:J11` (a *different*, wider
  column range that still covers row 10) and click "Unhide Rows" - row 10 does NOT
  unhide. Selecting `J9:K11` (matching the original J:K columns exactly) does unhide it.
  Root cause: `UnhideRowProcessor` reused the Hide-style "every `GLSense_GetBalance` cell
  in this row, within the CURRENTLY selected columns, must be zero" criterion for Unhide
  too. Column `I` apparently has its own `GLSense_GetBalance` formula for row 10 that's
  non-zero (unrelated to the original hide, which only ever looked at J and K) - so
  re-running the all-zero check against the wider `I9:J11` selection dragged column I's
  non-zero cell into the test and failed it, even though row 10 was never hidden based on
  column I in the first place. This was the wrong criterion for Unhide from the start -
  its job isn't "are the currently-selected columns' balances still all zero," it's "was
  this row hidden by Hide 0's, and is it in my selection." Requiring an exact
  column-selection match to successfully unhide a row is not something any user could
  reasonably be expected to get right.
  Fixed by changing `ScanZeroBalanceRowsAsync`'s return shape from a flattened `ZeroRows`
  list to the raw per-row aggregation (`BalanceScanResult { AnyBalanceFormulaFound,
  Dictionary<int,bool> RowHasNonZero }`, method renamed `ScanBalanceRowsAsync`) - one
  shared scan, two different downstream filters. `HideRowProcessor` filters
  `RowHasNonZero` for rows where the flag is `false` (unchanged criterion, just moved out
  of the scan method itself). `UnhideRowProcessor` no longer looks at the zero flag at
  all - it takes every row key present in `RowHasNonZero` (any row with a
  `GLSense_GetBalance` formula anywhere in the current selection, regardless of columns
  or current value) as a candidate, then does one more per-row check:
  `sheet.Rows[row].RowHeight < 1.0` (the height `ProcessHideRowsAsync` set when it hid
  the row). Only rows that are BOTH a balance-formula candidate AND currently collapsed
  get restored - independent of which columns are selected or today's live balance
  value. This extra per-candidate-row `RowHeight` read is bounded by the number of
  distinct rows with a matching formula (typically at most a few hundred), not by raw
  selection size - same "stays cheap even for a whole-column selection" guarantee as the
  rest of this feature.
  **Status: fixed in both FinalWorkingCode and AIPowered.**

  **Correction - real build caught what manual review missed**: the user's actual build
  of this project failed with `CS0051: Inconsistent accessibility` on all three
  `ProcessRowsCoreAsync` declarations (`RowProcessor`/`HideRowProcessor`/
  `UnhideRowProcessor`) - `BalanceScanResult` was declared `private`, but it's used as a
  parameter type on `protected abstract`/`protected override` methods belonging to
  `public` nested classes. Since `RowProcessor` is `public` and not `sealed`, the
  compiler must assume it could be subclassed from outside this file/assembly, and an
  external override of `ProcessRowsCoreAsync` would have no way to reference a `private`
  type in its own signature - hence "less accessible than the method it belongs to."
  This exact same defect existed in AIPowered's `RowVisibilityProcessor.cs` too
  (identical structure), fixed proactively there as well even though it hadn't yet been
  independently compile-checked - this is exactly the class of mistake "verified by
  manual review only" cannot reliably catch; a real compiler run is genuinely load-
  bearing here, not a formality.
  Fixed by changing `BalanceScanResult` from `private readonly struct` to `public
  readonly struct` in both files - matching the effective visibility already implied by
  `RowProcessor` et al. being `public`. No other accessibility issues found by this
  build.

  **Second compile error, same root cause (manual review missing what only a real build
  catches)**: `CS0019: Operator '<' cannot be applied to operands of type 'object' and
  'double'` on `rowRange.RowHeight < 1.0`. `Excel.Range.RowHeight` (classic Interop PIA)
  is typed `object`, not `double` - it can return a special mixed-value sentinel when a
  Range spans multiple rows with different heights, so the interop layer never types it
  as a plain `double`. Since `sheet.Rows[row]` here always indexes exactly one whole row,
  a direct cast is safe. Fixed by casting: `(double)rowRange.RowHeight < 1.0`. The
  existing `RowHeight = 0.1`/`RowHeight = standardHeight` assignments elsewhere in this
  same region never needed a cast (assigning a `double` into an `object`-typed property
  is implicit), which is why only the new comparison tripped this.
  Not yet rebuilt/retested end-to-end for the actual Unhide behavior fix itself (this
  section's logic change) - only the compile errors are resolved so far.

  **Build succeeded but warned**: making `BalanceScanResult` `public` (to fix the first
  compile error above) made this project's COM type library exporter (`RegisterForComInterop
  =true`) try to export it, warning about its private auto-property backing fields and
  its `Dictionary<int,bool>` property (generic types aren't COM-exportable). Fixed with
  `[ComVisible(false)]` on the struct, matching the identical pattern already used
  elsewhere in this codebase for internal public types that shouldn't be part of the COM
  surface (`Models/AllModels.cs`, `Helpers/JsonHelper.cs`'s `FlexibleStringConverter`,
  several ViewModels) - opts the type out of TLB export with no functional effect. Ported
  the identical attribute to AIPowered's copy too, even though `GLSense.Addin.Core.csproj`
  doesn't set `RegisterForComInterop` today (so the warning wouldn't currently reproduce
  there) - for consistency between the two files.

## `Utilities\DpiAwareWindow.cs` (mouse pointer disappearing after GLSense login)

- **Reported: mouse pointer becomes invisible over Excel after logging into GLSense,
  clicks still register** (customer report, originally against an older GLSense 10.5.1
  VB.NET build, then separately reported against this codebase's `11.1.1` branch).
  Traced the 10.5.1 VB.NET source (`FormLogin.vb`) first: it hides its WebView2-hosted
  login control (`WebCtrl.Visible = False`) immediately on login success, then closes the
  whole login `Form` shortly after via `Me.Close()`, with no explicit release of Win32
  mouse capture anywhere in that teardown - if the Chromium renderer still held capture at
  that instant (e.g. the mouse hovering over the login page at the moment of the
  redirect), Windows can be left routing mouse messages to that now-destroyed window
  instead of whatever is really under the pointer, which reads exactly as "the pointer
  vanished but clicks still land."
  This codebase (`GLLogin.xaml.cs`/`WebView2PopupWindow.xaml.cs`/
  `GLDrilldownCustomization.xaml.cs`) has the identical shape - `webView.Visibility =
  Visibility.Collapsed` then later `Close()` - and had already independently hit and
  fixed a **sibling** symptom of the same underlying gap: `RestoreOwnerFocusOnClosed` was
  added specifically because "a live test with WebView2PopupWindow: focus landed on a
  background terminal window, not Excel" (see that method's own comment above), but it
  only ever restores *keyboard* focus, never *mouse capture* - confirmed via a full grep
  of GLSense's own source for `ReleaseCapture`/`GetCapture`/`ShowCursor`/`SetCursor`, all
  zero hits outside the vendored WebView2/MahApps/ControlzEx DLLs.
  Fixed by adding `ReleaseCapture()` (P/Invoke, `user32.dll`) to the top of
  `RestoreOwnerFocusOnClosed`, right alongside the existing focus-restoration logic - same
  centralization rationale as that method's original fix (every `DpiAwareWindow`-derived
  window gets this for free on any close, not just the three that host WebView2).
  `ReleaseCapture()` is a documented no-op when nothing currently has capture, so this
  can't regress any window that isn't already hitting this bug.
  **Status: applied as a defensive fix on `11.1.0`, `11.1.1`, and `11.1.2` (identical
  one-line-plus-declaration change, confirmed byte-identical across all three via diff).**
  Not yet confirmed against a live repro on this codebase specifically, or against the
  affected customer's own diagnostic data (a VBA macro reading `GetCursorInfo`/
  `GetCapture` was provided separately to gather that evidence on the 10.5.1 build) - this
  closes the identical gap the team already found and fixed once for keyboard focus,
  applied to mouse capture by the same reasoning, but should be verified against a real
  repro once one is available. No build verification possible in this environment
  (missing `AddinExpress.XL.2005` reference + a pre-existing `dotnet`-SDK/old-style-csproj
  resource-generation incompatibility, unrelated to this change - confirmed by
  reproducing the identical build failure with this change stashed out).

## `Models\BalanceDtoModel.cs` (segment-marker follow-ups to `8398ec3`)

- **Regression from `8398ec3` (tilde/hyphen positional-marker fix).** The Segment Values
  window writes NOTBETWEEN with `--` on **both** bounds
  (`SegmentSelectorViewModel.AddNotBetweenSelection`: `val1 = "--" + ...`,
  `val2 = "--" + ...`, joined as `--1000|--2000`). `8398ec3` replaced the old blanket
  `Replace("--", "")` in `CreateRangeSegmentValue` with a positional strip of the
  whole-expression prefix only, so the right-hand bound went out as `"--2000"`
  (`values: ["1000", "--2000"]`), a value that doesn't exist. Found during the
  GLSenseFinanceTemplate (VBA) parity audit, 2026-10-05.
  Fixed by also stripping a leading `--` from the right-hand bound, **only** when the
  range is NOTBETWEEN, so a BETWEEN bound is never altered. Embedded `--` inside a value
  is still preserved, which was the point of `8398ec3`.
  **Status: fixed in FinalWorkingCode on `11.1.0`, `11.1.1` and `11.1.2`; ported to AIPowered
  on `11.1.2` only (section 78), per request.**
  Build-verified (`GLSense.sln`, Debug config, full solution). Behavior verified by
  invoking the compiled private `BalanceDto.CreateRangeSegmentValue` via reflection on the
  fresh `bin\Debug\GLSense.dll`: `--1000|--2000` and `--1000~|--2000~` → `NOTBETWEEN
  [1000] [2000]`; `--1000|2000` → `NOTBETWEEN [1000] [2000]`; `1000|2000` / `1000~|2000~`
  → `BETWEEN [1000] [2000]`; `1000|--2000` → `BETWEEN [1000] [--2000]` (unchanged);
  `~118|~200` → `BETWEEN [~118] [~200]`. Not yet verified against a live server drilldown.

- **Trailing `~` now forces `summaryEnabled = false` (IN / NOTIN).** Confirmed by the user
  (2026-10-05): a trailing `~` on a segment value means a summary account the user
  converted to non-summary (unticked the Summary checkbox; `SegmentValueModel.IsModified`,
  checkbox only enabled for summary accounts). C# had never honored this since the initial
  import: it stripped the marker and took `summaryEnabled` from the DB summary flag
  anyway, so `1000~` went out as `summaryEnabled: true`. The GLSenseFinanceTemplate VBA
  port (`JSONBuilder.ParseSegmentToken`) already did this correctly.
  Fixed in `CreateSingleSegmentValue`: `convertedToNonSummary = raw.EndsWith("~")` is
  captured before the marker is stripped and passed through `CreateInSegmentValue`/
  `CreateNotInSegmentValue` to `CreateComparisonSegmentValue`
  (`summaryEnabled = !convertedToNonSummary && GetSummaryEnabledStatus(...)`). BETWEEN/
  NOTBETWEEN/LIKE already always send `false`. This is the single path for both the
  `GLSense_GetBalance` UDF and balance drilldowns (`CreateFromXllParameters`).
  **Status: fixed in FinalWorkingCode on `11.1.0`, `11.1.1` and `11.1.2`; ported to AIPowered
  on `11.1.2` only (section 78), per request.**
  Build-verified (both `GLSense.sln`, Debug). Verified via reflection on both compiled
  DLLs with summary accounts `~118`/`1000` and non-summary `2000`: `~118` → `IN true
  [~118]`, `~118~` → `IN false [~118]`, `1000~` → `IN false`, `--1000~` → `NOTIN false`,
  `1000`/`--1000` → `true`, `2000`/`2000~` → `false`. Not yet verified against a live
  server drilldown.

## `Helpers\APIHelper.cs` (`CleanResponse` corrupted string data containing "null")

- **`CleanResponse` ran `response.Replace("null", "")` over the whole response body**,
  including inside JSON string values, so real data containing lowercase "null" was
  silently changed (e.g. `"annulled"` -> `"aned"`, `"nullable"` -> `"able"`). Found during the
  GLSenseFinanceTemplate (VBA) request-parity audit, 2026-10-05. The VBA port has the same
  bug in a worse, case-insensitive form, and it's being fixed there separately.
  Fixed by replacing the blanket `Replace` with `RemoveNullLiterals`, a string-aware pass
  that removes `null` only **outside** string values (outside a string, `null` can only be
  the JSON literal). The existing colon pass is unchanged, so behavior for real nulls is
  identical to before: `"x":null` -> `"x":""`, `[null]` -> `[]`.
  **Status: fixed in FinalWorkingCode on `11.1.0`, `11.1.1` and `11.1.2`; ported to AIPowered
  on `11.1.2` only (section 79), per request.** Build-verified (`GLSense.sln`, Debug).
  Verified via reflection on the compiled `GLSense.dll` (8/8): `"annulled"`, `"NULL x"`,
  `"null"` and an escaped `\"null\"` inside strings are untouched; `"a": null` -> `"a":""`;
  `{"x":[null]}` -> `{"x":[]}`; `[null,1]` -> `[,1]` (unchanged from before); a trailing
  partial `nul` is left alone. Not yet verified against a live server response.

## `Drilldowns\DDDatatoWorksheet.cs` (honor `enabledFlag` in locally saved drilldown metadata)

- **Columns disabled in the drilldown customization were still written to the drilldown
  table.** With "Overwrite drilldown metadata with locally saved" on, `ResolveMetadataSource`
  uses the metadata saved via `GLDrilldownCustomization`'s "Save Locally", but nothing read
  its `enabledFlag`. And since records are keyed by `displayName`, `IncludeMissingRecordKeys`
  would have re-added a column even if its metadata entry were dropped.
  Fixed: new `FilterDisabledLocalColumns` drops entries whose `enabledFlag` is present and not
  `Y` (case-insensitive). A missing or empty flag still shows the column. The dropped entries'
  `displayName`/`columnName` go into `_disabledLocalColumns` (cleared at the start of each
  `ExtractMetadata`), which `IncludeMissingRecordKeys` skips. A name that an enabled entry
  also uses is never added to that set. Scope, user-confirmed: **local metadata only**;
  server metadata is unchanged. Non-metadata record keys (`DRILL_DOWN1-3`) and keys that
  appear only in some records still come through exactly as before.
  **Status: fixed in FinalWorkingCode on `11.1.0`, `11.1.1` and `11.1.2`; in AIPowered on
  `11.1.2` only (its section 80).** Build-verified (`GLSense.csproj`, Debug). Behavior verified
  by a reflection harness on the compiled DLL, using a real BALANCE response (15 metadata
  columns, 110 records; same `CleanResponse` the add-in applies):
  - All `Y`: same 18 columns as the old path.
  - `N`/`n` flags dropped, while empty, missing and `y` are kept (16 columns).
  - Records with uneven keys, plus a disabled column: the union still works.
  - All `N`: only the hidden `DRILL_DOWN1-3` columns are written.
  - Every case keeps display/actual lockstep, and every cell sits under its own header.
  Not yet verified in a live Excel drilldown.

## Mouse-pointer-missing-after-login: diagnostic logging (follow-up to the `Utilities\DpiAwareWindow.cs` fix above)

- Ported the VB.NET build's diagnostic commit (`69ca2ab`, `FormLogin.vb`) so a customer's
  log shows **which** of the two mechanisms (stuck mouse capture vs. the WebView2 152.x
  cursor-counter regression) they hit, without Debug mode on. All lines below use
  `LogInfo`, which isn't gated by the ribbon Debug toggle:
  - `DpiAwareWindow.RestoreOwnerFocusOnClosed`: logs only when something is wrong, so
    normal closes stay quiet:
    - `GetCapture()` before `ReleaseCapture()`, logging the capturing hWnd and `IsWindow`
      if anything held capture.
    - Whether the `ShowCursor(true)` loop had to restore a negative counter.
  - `GLLogin`: the WebView2 `BrowserVersion` (was `LogDebug`). Also "login window opened"
    (`GLLogin_Loaded`), "login success detected, hiding WebView2 control"
    (`WebView_NavigationCompleted`) and "closing login window" (`SuccessCube`).
  - `GLDrilldownCustomization`: the WebView2 `BrowserVersion` (was `LogDebug`).
  **Status: FinalWorkingCode `11.1.0`, `11.1.1` and `11.1.2`; AIPowered `11.1.2` (its section
  81).** Build-verified. Logging only, so there's no behavior change.
- **Removed again on `11.1.1` (25-Nov-2026, user's request, during OISR-23017):** the seven `LogInfo` lines
  above showed up in every log as noise. The two `RestoreOwnerFocusOnClosed` diagnostics and their
  `GetCapture`/`IsWindow` imports are gone, the three `GLLogin` lifecycle lines are gone, and both
  `WebView2 BrowserVersion` lines are back to `LogDebug`. The fix itself (`ReleaseCapture()` and the bounded
  `ShowCursor(true)` loop on every window close) is unchanged. Still present on `11.1.0`/`11.1.2`/AIPowered.

## Multi-ledger FSG templates: period functions, Periods Discoverer and period windows (OISR-22700)

- **Reported: the template of an FSG report scheduled with several ledgers kept showing
  "Click Refresh..." after Sheet Refresh.** FSG reports scheduled in the Orbit application
  can use more than one ledger, and the downloaded template carries them as one `;`-joined
  Ledger value, e.g. `Vision Operations (USA);Vision Brazil SL (USD)`. The period UDFs
  passed that whole string to `PeriodDataService.GetPeriodsForLedger`, whose
  `CubeRecord.GetLedgerIdByName` lookup only matches a single exact name, so
  `GLSense_GetPeriod` threw `Ledger '...;...' not found in selected cube` and returned
  `#GETTING_DATA`. The sheet refresh itself was fine: the server returned every balance,
  keyed by formulas with the real period (`"Jan-07"`). But every `GLSense_GetBalance` took
  its Period from those failed cells, so its local cache key carried `xlErrorGettingData`
  instead, never matched a returned balance, and fell back to "Click Refresh...".
  `GLSense_GetBalance` itself never needed a change: it sends the full multi-ledger string to
  the server, which already handles it.
- **Rule (agreed with the user and a colleague):** split the Ledger value on `;` and check the
  ledgers in the order given. For each one, check whether the local DB has period data for that
  cube and ledger, then whether the requested period exists in it. Use the first ledger that
  has the period; later ledgers are only checked when an earlier one has no period data or
  lacks the period. If none has it, return the first ledger that had data, so the caller's own
  "period not found" handling runs exactly as for a single ledger. A value without `;` takes
  the old path unchanged. An earlier attempt that just made `GetLedgerIdByName` fall back to
  the first listed ledger was reverted in favor of this rule, which keys off actual period data.
- **Period UDFs** (`GLSenseExcelFunctions.cs`): new `PModel(string, Func<PeriodModel, bool>
  periodMatch)` overload implementing the rule. All 8 period functions now call it with their
  own notion of "the period exists": period name for `GetPeriod`/`GetPeriodStart`/
  `GetPeriodEnd`/`GetPeriodNum`/`GetPeriodQuarter`/`GetPeriodYear`; year + period number for
  `GetPeriodByYear`; date containment for `GetPeriodByDate` (date parsing moved ahead of the
  period load so the match can use it). The unused `GetPeriods` helper was removed.
- **Periods Discoverer** (`Utilities\PeriodsDiscoverer.cs`): same overload, duplicated per this
  codebase's per-file convention, matching the active cell's period name. The cells it fills
  still pass the full multi-ledger reference to `GLSense_GetPeriod`, which now resolves it.
  On `11.1.2`, where the Discoverer also has a by-date mode, the base date/period name is now
  resolved before the periods are loaded so the ledger choice can use it.
- **Period windows** (`GLGetPeriod`, `GLGetPeriodByDate`, `GLGetPeriodByYear`,
  `GLGetPeriodDetails`, `GLGetPeriodStartEnd`): each `ValidateLedgerFromFormula` did an exact
  ledger-name lookup, so opening one on a multi-ledger formula showed "ledger not found" and
  fell back to defaults. New `CommonFunctions.ResolveMultiLedger(ledgerValue, periodMatch)`
  applies the same rule (falling back to the first ledger with data, then the first ledger
  that exists in the cube) and the windows write the resolved name back into `funcValues`,
  because each ViewModel's `ApplyFormulaParams` re-reads the ledger from there. `GLGetPeriodByDate`
  also replaces `funcArgs[1]`: its ViewModel passes the raw argument to `ProcessLedgerField`,
  so a `$C$7`-style reference would otherwise be re-read via `OnRefEditTextChanged` and
  rejected by `MatchLedger`. Clicking Insert then writes the single selected ledger into the
  formula, the same as these windows already did for any reference-supplied ledger.
  **Status: user-verified in Excel on `11.1.1` (sheet refresh, Discoverer and the period
  windows); released as the 16OCT2026 MSI. Ported to FinalWorkingCode `11.1.0` and `11.1.2`
  and AIPowered `11.1.2` (its section 82), build-verified only there.**

## `ViewModels\GLConfiguratorViewModel.cs` (Budget/Encumbrance required for their Actual Flag, OISR-22699)

- **Reported: the Balance Configurator inserted the formula with Actual Flag Budget,
  Encumbrance or Actual+Encumbrance and no Budget name / Encumbrance type selected.** The
  formula went out with an empty `""` in the Budget/Encumbrance slot
  (`GetBudgetEncumbranceValue()` just returns the empty field value).
  `ValidateMandatoryFields()` checked Ledger, Activity, Balance Type, Currency, Currency Type,
  Actual Flag, the period/date fields and the account assignment, but never the
  Budget/Encumbrance field that the chosen Actual Flag depends on.
- Fixed by adding `ValidateActualFlagSpecificFields()`, called from `ValidateMandatoryFields()`
  right after the required-field checks. It reads the Actual Flag through `GetFieldValue()`, so
  a flag supplied by cell reference is resolved too, and matches either the short name
  (`B`/`E`/`A+E`) or the full name. It then calls the existing `ValidateRequired()` on
  `BudgetField` for Budget, or on `EncumbranceField` for Encumbrance and Actual+Encumbrance; a
  selection or a cell reference both count as filled. The thrown message goes through the
  existing `BuildFormulaArguments()` catch, which shows the overlay warning toast and stops the
  insert, so nothing is written to the cell. Actual (`A`) is unaffected. Editing an existing
  formula uses the same Insert path, so it is covered too.
  **Status: fixed in FinalWorkingCode and AIPowered (its section 49) on `11.1.1`.**
  Build-verified.

- **Follow-up: a cell-referenced Actual Flag dropped the Budget/Encumbrance value.**
  `GetBudgetEncumbranceValue()` (the formula argument) and `AddConditionalBudgetEncumbrance()`
  (the parameter summary) picked the Budget or Encumbrance field from
  `ActualFlagField.ComboValue` only. With the Actual Flag supplied by cell reference the
  dropdown is empty, so both returned nothing and the formula was written with `""` even when
  the Budget/Encumbrance reference box was filled. Added `GetActualFlagType()`: it reads the
  flag through `GetFieldValue()` (cell reference resolved), matches B/E/A+E or the full names
  case-insensitively, and returns Budget/Encumbrance/Actual+Encumbrance (or the raw value).
  Both methods and `ValidateActualFlagSpecificFields()` now use it, so the check and the
  written formula always agree. Build-verified.

## `AddinModule.cs` (Segment box not cleared after changing the Ledger, OISR-22789)

- **Changing the Ledger from the ribbon left the old segment showing in the Segment box.**
  `UpdateRibbonUI` (run by `Ribledger_OnChange` -> `PerformLedgerChangeAsync`) cleared
  `RibSegS.Items` and reset `AppState.DefaultSegment`/`SegmentPickedIndex`, then reloaded the
  new ledger's segments, but never cleared `RibSegS.Text`. The ribbon kept showing e.g.
  "Account" while no segment was selected internally, so Discover treated it as unselected;
  the old segment may not even exist in the new ledger's chart of accounts. Added
  `RibSegS.Text = string.Empty` after `Items.Clear()`, the same as
  `GLCubeDetails.UpdateRibbonForCube` already does on a cube change.
  **Status: fixed in FinalWorkingCode on `11.1.1`, `11.1.2` and `11.1.3`.** Build-verified.

## `GLSenseExcelFunctions.cs` (Account Type / Segment DFF showed "#Empty Response", OISR-22785)

- **`GLSense_GetAccountType` and `GLSense_GetSegmentDFF` wrote the text `#Empty Response`
  into the cell when the server had no value** (e.g. an account with no account type).
  Both formulas parse the server reply through `ParseSegmentsApiResponse`, which returned that
  literal when the extracted value was blank. It now returns an empty string, so the cell shows
  blank. Nothing else checked for the `#Empty Response` text. The blank result is cached like any
  other value, so a sheet reopened before login still shows blank. If Fusion shows a value the
  server does not return, that is a server-side data issue the add-in cannot fill in.
  **Status: fixed in FinalWorkingCode on `11.1.1`, `11.1.2` and `11.1.3`.** Build-verified.

## `Drilldowns\DD_JL.cs` / `DDDatatoWorksheet.cs` (journal drilldown for PJTD, OISR-22795 / parent OISR-19531)

- **Journal / Subledger / Unified drilldown from a PJTD balances drilldown sheet.** The server now
  supports it (orbitbootapp PR #798) and returns a `PROJECT_TO_DATE_NET` amount column plus a new
  key column `DRILL_DOWN4`. `DrilldownJl.GetDrilldownType` only mapped PTD/YTD/QTD and the
  ENTERED/ACCOUNTED headers, so the PJTD column gave "Invalid selection"; `GetSearchTerms` had no
  PJTD mapping; and `DDDatatoWorksheet.InternalHeaders` did not hide `DRILL_DOWN4`.
  Added: a header match for `PROJECT_TO_DATE_NET` / `PJTD_NET` with or without underscores or
  spaces, any case (compares the key with underscores removed) -> `PJTD`; `PJTD` ->
  `DRILL_DOWN4`/`DRILLDOWN4`; `DRILL_DOWN4`/`DRILLDOWN4` hidden on drilldown sheets; the
  "Invalid selection" message now lists `PROJECT_TO_DATE_NET` (and the missing " or " before
  `ENTERED_DR`). The balance type sent to the server still comes from the drill key string.
  Same change in the Finance template (`GLSenseFinanceTemplate_VBA_Fixes.md` #29).
  **Status: fixed in FinalWorkingCode on `11.1.1`, `11.1.2` and `11.1.3`.** Build-verified; the
  header mapping was checked by reflection on the compiled DLL.
  **Removed again from `11.1.1` only (29-Oct-2026, at the user's request)**: the header mapping,
  `PJTD` -> `DRILL_DOWN4`, the hidden `DRILL_DOWN4` columns and `PROJECT_TO_DATE_NET` in the
  message were reverted. The " or " before `ENTERED_DR` was kept. Still present on `11.1.2`/`11.1.3`.

## `Drilldowns\DDDatatoWorksheet.cs` (local customization ignored a calculation column's display sequence, OISR-22802)

- **A calculation column saved to the workbook showed as the last drilldown column instead of at
  its display sequence.** "Save" in `GLDrilldownCustomization` stores the raw `drilldown-metadata`
  response, and the server appends personalized calc columns (`personalizedCalcColumn: true`)
  after every other column, whatever their `displaySequence`. With "Overwrite drilldown metadata
  with locally saved" on, `TryGetLocalMetadata` returned that list in saved order, and column order
  on the sheet follows metadata order. New `SortByDisplaySequence` sorts the local list by
  `displaySequence` (stable `OrderBy`; equal sequences keep saved order; missing/non-numeric go
  last). Server metadata is unchanged. Not a regression: local customization is new in 11.1.0 and
  never sorted (the VB 11.0.0 add-in has no such feature).
  **Status: fixed in FinalWorkingCode on `11.1.1`, `11.1.2` and `11.1.3`.** Build-verified; the
  sort was checked against the ticket workbook's saved JOURNAL metadata (NETA, sequence 50, moves
  from last to between LINE_DESCRIPTION 50 and JE_BATCH_NAME 60).

## `GLSenseExcelFunctions.cs` / `AddinModule.cs` (GLSense_GetAccountType hidden, OISR-22812)

- **`GLSense_GetAccountType` disabled for the 11.1.1 / 11.1.2 MSIs.** It is a REST call per cell;
  dragged over many cells it showed `#CALC`/`#GETTING_DATA` for a long time. Per the ticket it is
  hidden, not deleted: the UDF and its only helper `TryParseSegmentIndex` are wrapped in
  `#if ENABLE_ACCOUNT_TYPE`, and `AddinModule`'s constructor sets `RibSegmentAccountType.Visible =
  false` under `#if !ENABLE_ACCOUNT_TYPE` (kept out of the Designer file so it survives
  regeneration). The UDF has no function descriptor; Add-in Express registers every public static
  method of `XLLContainer`, so leaving it out of the build removes it from Insert Function and a
  typed formula shows `#NAME?`. The picker window / view-model `ACCOUNTTYPE` branches are only
  reachable from that button and were left as they are. To re-enable: add `ENABLE_ACCOUNT_TYPE`
  to `DefineConstants` in `GLSense.csproj`.
  **Status: FinalWorkingCode on `11.1.1` and `11.1.2` only (not `11.1.3`, user's call).**
  Build-verified.

## Formula builders left `&`/`$`/`!` literals unquoted (OISR-22864)

- **Reported: `XG&O` picked in the Account Assignment window went into the formula as `@XG&@O`
  and the cell stayed on "Click Refresh...".** The segment window returns `"XG&O"` correctly;
  `GLConfiguratorViewModel.GetAccountSegments` strips the quotes and re-formats each segment via
  `FormatFormulaArg`, which returned a value as-is if it contained `!` or `$` ("cell reference")
  or `&` ("already a concatenation"). So `XG&O` went in raw; Excel parsed it as names `XG` & `O`
  (`#NAME?`). The server still returned a balance for the echoed `XG&O`, but the UDF's evaluated
  arguments never matched it. The same 7 copies of `FormatFormulaArg` (configurator, segment
  functions, daily rates, the 4 period windows) had the flaw for any value with `&`, `$`, `!`
  (ledger, journal source, segment, DFF...).
- Fixed: each copy now leaves a value unquoted only if `ExcelRangeHelper.IsRealRange` says it is a
  real A1 reference (the test `NormalizeSegment` already used); everything else is quoted
  (numeric rule in the period windows kept). The `&` rule only existed for the CTD/JED
  `period&"~"&endPeriod` built by `CombinePeriod`: `GetFinalPeriodValue` now returns the period
  already formatted and `BuildFormulaArguments` no longer re-formats it.
- Related escapes: `ExcelRefEditControl` and both Discoverers double `'` in sheet names;
  `SegmentDiscoverer` doubles `"` in the segment/ledger literals; `ClsFormulaParser.ExtractArguments`
  allows `)` inside a quoted literal (a value with both `)` and `,` broke the refresh cache key).
- Not changed: embedded `"` in configurator values is still dropped (the refresh key strips quotes);
  values containing the segment window's separators `; , |`; `SegmentSelectorViewModel.IsExcelReference`.
  **Status: FinalWorkingCode `11.1.1`.** Build-verified; formatter/parser checked by reflection on
  the compiled DLL.

## `Helpers\ClsFormulaParser.cs` (typed segment value containing `$` dropped from drilldowns, OISR-22860)

- **Reported: a formula with a segment value typed as text containing `$` (e.g. `"11$9"`) refreshed
  after the server fix (orbitbootapp PR 1075), but Balance drilldown from it failed with "Server
  encountered an error".** The add-in sent the drilldown with no segments (`Account: ~`).
  `ClsFormulaParser` treated any argument containing `$` as a cell reference: `FormulaArgs_Values` /
  `ExtractArguments_WithValues` / `ResolveArgument` / `TrySplitArguments` sent `"11$9"` to
  `ValueFromReference` -> `RangeVal`, where `IsRealRange("11$9")` is false and it returned a lone `"`,
  which `BalanceDtoModel` normalised to empty and `CreateSegment` dropped. Same for literal ranges
  and lists (`"11$9~11$12"`, `|`, `;`), and a literal shaped like an address (`"AB$12"`) was replaced
  by that cell's value.
- Fixed: new `IsQuotedLiteral` (the whole argument is one Excel text constant, `""` escapes allowed).
  Those arguments are never resolved as references; `TrySplitArguments` gets the flag from the raw
  (still quoted) argument so a `;` literal is still split. References, `INDIRECT(...)` and `&`
  concatenations (`$E$5&"~"&$E$6`, `"~"&$E$5`) don't match and resolve as before. Matches Excel and
  the server: `"$E$5"` typed in quotes is text.
- Not changed: a literal concatenated with a reference (`"11$9~"&$E$6`) was already dropped for any
  literal; `Formula_ArgsCount`; `SegmentSelectorViewModel.IsExcelReference`.
  **Status: FinalWorkingCode `11.1.1`, `11.1.2`; AIPowered `11.1.3`.** Build-verified; checked by
  reflection on the compiled DLL (19 cases).

## `ViewModels\SegmentSelectorViewModel.cs` (typed value containing `$`/`!` reopened as a reference, OISR-22875)

- **Reported:** values picked directly in the Account Assignment window (e.g. `11$9`) showed in that
  segment's Reference box when reopened. `IsExcelReference` treated any part containing `$` or `!`,
  or starting with "Sheet", as a reference.
- **Fix:** it now uses `ExcelRangeHelper.IsRealRange`. `11$9`, `11$9~11$12`, `--11$9`, `!@#2` stay
  values; `QA!$E$3`, `$E$3`, `QA!F$1` are references. A typed value that is a valid address (`AB$12`)
  still reopens as a reference - the formula text can't tell them apart.
  **Status: FinalWorkingCode `11.1.1`, `11.1.2`, `11.1.3`; AIPowered `11.1.3`.** Build-verified.

## `Views\GLSegmentDiscovery.xaml.cs` (Discover formulas without the ledger, OISR-22856)

- **Reported:** Next/Previous Segment formulas written by Discover (as formula) had no Ledger
  argument, so they used whichever ledger was the default at calculation time.
- **Fix:** `BuildFormula` adds the ribbon's selected ledger (`AppState.Instance.SelectedLedger.LedgerName`)
  as the 5th argument of `GLSense_GetNextSegment` / `GLSense_GetPreviousSegment`, which already accept
  an optional Ledger.
- **Follow-up:** `BuildFormula` now doubles `"` inside the segment and ledger names and `'` inside the sheet name, so a name containing a quote no longer breaks the formula.
  **Status: FinalWorkingCode `11.1.1`, `11.1.2`, `11.1.3`; AIPowered `11.1.3`.** Build-verified.

## `Utilities\DpiAwareWindow.cs` and window creation (buttons flicker / need several clicks after a display-scale change, OISR-23017)

- **Reported (Mortenson, 150% scale):** in the Segment Values Configurator the Insert button's hover
  flickered and clicks took several attempts; setting 100% and reopening Excel made it go away.
- **Reproduced only when the display scale changes while Excel is open** (docking/undocking, changing
  Scale): Excel at 100% -> 150% gave 0/5 single clicks on Close. A fresh Excel at 100% or 150% was fine.
- **Root cause:** windows were meant to be Per-Monitor-V2, but `SetPerMonitorAware()` only wrapped the
  constructor; the HWND is created later in `ShowDialog()`/`Show()`, when Office has switched Excel's
  thread back, so all but `GLMessageWindow` came out System-aware at Excel's start-up DPI. After a scale
  change Windows kept the old-DPI rectangle for input (reported 1845x1404 for a window drawn at 1230x936),
  so the button seen and the button hit no longer matched.
- **Fix (three parts, all needed):**
  1. Create windows Per-Monitor-V2: `ShowDialogWithOwner`/`ShowWithOwner` wrap `ShowDialog()`/`Show()`
     in `SetPerMonitorAware()` (also covers popups opened while a modal window is up). Same for the direct
     `Show`/`ShowDialog` calls in `DD_ExcelPrecedents` (wait window), `CommonFunctions` (`GLMessageWindow`),
     `WebView2NavigationResilience` (popup) and `WindowLoadingPlaceholder` (its HWND is created once).
  2. Let WPF scale them: new `DpiAwarenessHelper.EnableWpfPerMonitorScaling()` sets
     `Switch.System.Windows.DoNotScaleForDpiChanges=false` first thing in the `AddinModule` constructor
     (backstop in `WpfAppManager.EnsureApplication`). Hosted in Excel the switch defaulted to on, so WPF
     drew every window at Excel's start-up DPI (part 1 alone gave correct clicks but windows too small at
     100->150 and taller than the screen at 150->100). `WndProc` no longer handles `WM_DPICHANGED` itself
     (its `newDpi/96` LayoutTransform would now double-scale; `AdjustForDpiChange` removed) - it only
     re-clamps with `EnsureFitsWorkArea` afterwards.
  3. Size/center against the window's own monitor: new `GetWorkAreaDip()` (monitor work area via
     `GetMonitorInfo`, in this window's DIPs) replaces `SystemParameters.WorkArea` (system-DPI units) in
     `FitToAvailableWorkArea`, `PositionAroundCenter`, `CenterOverOwnerOnce`, `EnsureFitsWorkArea`; the
     owner (Excel) rect is read with `GetWindowRect` under Per-Monitor-V2 so it is in physical pixels.
- **Verified on a laptop (QA02, Segment Values x5 + Rollup Groups + Insert LOVs per run):** 100->150 and
  150->100 with Excel open, fresh 150%, fresh 100%: hover steady (150/150 each run); Insert works on the
  first click with no segments (validation warning) and with a segment (value written to the cell); add
  and row selection 1 click; Close 1 click; windows at the right size for the scale (1230x936 at 150%,
  820x790 at 100%), centered over Excel and on screen. (Close needs 2 clicks right after the "no segments"
  warning in every run, including fresh 100%: the first click dismisses the toast - existing behaviour.)
- **Same-issue sweep:** every `Show()`/`ShowDialog()` in this project checked (above; `SnapshotDialogHelper`
  is a WinForms SaveFileDialog, `WpfWarmup` is off-screen - left). `GLConfiguratorPane` already creates its
  ElementHost under Per-Monitor-V2. `AppOverlay`'s `SystemParameters.WorkArea` height cap left (cosmetic).
  Same shape, not changed here: AIPowered `GLSense.Addin.Core\Views\BaseWindow.cs` (`ShowDialog()` calls
  `base.ShowDialog()` without the scope) and XLEdge `XLEdge.Addin.Core\Utilities\DpiAwareWindow.cs`.
  **Status: FinalWorkingCode `11.1.1`.** Build-verified, laptop-verified (Debug build).

- **Balance Configurator task pane:** after a scale change with Excel open the docked pane's WPF content
  was drawn too small (100->150) or too big and clipped on the left (150->100); a fresh Excel at either scale
  was fine, and the unchanged 11.1.1 build did the same (baseline run). The content keeps the DPI it was
  created with and a docked pane gets no WM_DPICHANGED. Fixed in `GLConfiguratorPane.cs`: new
  `SyncWpfContentScale()` (on HandleCreated, every Resize - what fires on a live DPI change - and before the
  pane is shown) scales the content by monitor DPI / WPF's DPI (1.0 = no transform when they agree), and
  `GetEffectiveDpi()` reads the monitor's real DPI first so the pane's min/default widths follow too. Needed
  `DpiAwarenessHelper.GetMonitorDpi(hwnd)` and a fix to its `GetDpiForMonitor` import: it was declared
  against `user32.dll` (the function is in `shcore.dll`), so it threw EntryPointNotFoundException on every
  call - the existing `GetWindowDpi` fallback had been failing silently the same way. Verified with temporary logging
  (removed): scale 1.5 (100->150) and 0.667 (150->100), none on fresh 100/150; pane screenshots match a fresh
  Excel at that scale.
  **Pane open while the scale changes** (opened at 100% then 150%, and the reverse): the content rescaled,
  but 150->100 left the pane at its 150% width (content clipped on the right) - `MinimumSize` was still in
  150% pixels (892) and `WM_WINDOWPOSCHANGING`/`SetBoundsCore` enforced it against the Resize clamp (695).
  `SyncWpfContentScale` now re-runs `ApplyDpiAwareSizing` for the new DPI when the scale changes (no loop:
  the next Resize finds the scale unchanged). Verified both directions with the pane open: 695 px at 100%,
  1042 px at 150%, everything visible.
  **Developer retest (manual):** 100->150 fine, but 150->100 with the pane open still showed it trimmed /
  shifted right (close button and right-hand controls hidden) until the pane was resized by hand - the pane
  shrinks, but Add-in Express does not re-lay out its docking area around it. `SyncWpfContentScale` (when
  called from Resize and the scale actually changed while the pane is visible) now re-shows the pane once
  (`Visible = false; Visible = true` via BeginInvoke, guarded against stacking) - the same path as opening it,
  where `ADXBeforeTaskPaneShow` sets the width for the current DPI. Content is kept: becoming visible only
  re-lays out `GLBalanceConfigurator` (`OnIsVisibleChanged`); the reload (`RelaunchPane`) runs only from the
  ribbon button's handler.
  First version of the re-show left the pane **closed** after the switch: `ADXBeforeTaskPaneShow` sets
  `Visible = AppState.displayConfigurator`, which only `RibFSG_OnClick` sets (true for the duration of the
  click, so Add-in Express cannot pop the pane up by itself). The re-show now sets it around the
  `Visible` toggle the same way (reset in `finally`).
  Window open times checked against the unchanged build (fresh 100%, construct -> content rendered):
  same within run-to-run noise (Segment Values 1.9-2.0 s on the cold first open in both, ~0.25 s after).
  **Developer retest (log):** 150->100 with the pane open, the pane ended at its 595 px floor and the right
  side was cut off; then the developer saw the same at a **fresh 100%** with no scale change at all.
  Window rects (live Excel) showed why: Add-in Express's docking area was **493 px** wide while the pane
  form, held up by its own minimum (SetBoundsCore / WM_WINDOWPOSCHANGING / Resize clamp), was 620 px - so
  the pane stuck out of the docking area and its right side ran off the screen. The docking area's width
  is Add-in Express's call (no public API to set it, nothing persisted in the registry for it); setting
  the pane's Width does not move it.
  Fixed (`GLConfiguratorPane.cs` + `GLBalanceConfigurator.xaml(.cs)`):
  - **Width values ported from 11.1.2/11.1.3 (`4c3abee`, AIPowered CLAUDE.md section 58)**: pane
    `_minWidthDip` 635, `_defaultWidthDip` 650, `_maxWidthDip` 940; content `MinimumConfiguratorWidth` and
    root `MinWidth` 635, inner Grid `MinWidth` 640. A set - change together.
  - **Pane fits the docking area**: the form no longer has a minimum width (`MinimumSize.Width` 0, so the
    WndProc guards stop forcing it; `SetBoundsCore` no longer floors width; the Resize and
    `RecomputeWidthBounds` clamps cap at the max only). The WPF host keeps the content's real minimum
    (`ContentMinWidthDip` = inner Grid 640 + vertical scrollbar ~18) and the form has `AutoScroll` with that
    `AutoScrollMinSize`, so a narrower docking area gets a horizontal scrollbar instead of clipping. The
    WPF layout itself is untouched (section 59 of AIPowered's log: removing the content's ScrollViewer cut
    off the row icons). User splitter drags are still kept within [min, max] by `ADXSplitterMove`.
  This replaces the interim 620/630 values tried earlier in this ticket.
  **Developer retest:** still trimmed at a fresh 100% (pane 480 px). Where the width comes from: Add-in
  Express saves the docking area's width when Excel closes, in
  `HKCU\Software\Microsoft\Office\Excel\Addins\ADXXLForm\Right_SizeP` (points x 100; `Right_State`
  next to it), and restores it on the next show, after `ADXBeforeTaskPaneShow` has set our default
  width. A width saved while the pane was narrower than the content (old builds, or 150->100) came back
  every time. Setting the pane's `Width` once the show has settled *does* move the docking area. So the
  new `ADXAfterTaskPaneShow` handler, via `BeginInvoke`, widens the pane to the default width (at least the
  content minimum, at most the max) when Add-in Express restored it narrower than the content.
  Verified with `Right_SizeP` set to 36000 (about 480 px) at a fresh 100%: the log shows "widening 478 -> 658",
  and the screenshot shows the whole pane (X, right-hand reference column, Factor, Insert/Close) with the
  sheet area shrunk to make room. With the developer's saved 703 px nothing changes (wide enough). The
  developer's value was restored afterwards. **Developer-confirmed: pane working correctly.**
  **To reproduce a narrow pane next time:** close Excel, set `Right_SizeP` to e.g. 36000 (about 480 px at
  100%; 52875 is about 705 px), open Excel and the pane. Add-in Express writes the value when Excel closes
  normally (a killed Excel keeps the old one). Back up the value first and restore it afterwards.
- **Display-scale changes are now logged.** The Environment Snapshot's "Screen DPI" is only the scale at
  start-up, so a change while Excel was open left no trace in the log. New
  `DpiAwarenessHelper.LogIfDpiChanged(dpi, source)` writes one `WARN` line per change (not Debug-gated):
  `Display scale changed: 96 DPI (100%) -> 144 DPI (150%), detected by <source>`. The baseline is
  `GetDpiForSystem()`, the same value the snapshot shows. It is called on `WM_DPICHANGED` and on the opening
  of every `DpiAwareWindow`, from the pane's `SyncWpfContentScale`, and from `adxExcelAppEvents1_WindowResize`
  (Excel's window resizes on a scale change, so the change is caught even with no GLSense window open).
  Verified: a 100->150 switch with the pane open logged the line once.
- **Debug noise removed:** `GLConfiguratorPane_ADXSplitterMove` (one line per mouse move while dragging),
  `GLConfiguratorPane_Resize` (several lines per resize), `GLBalanceConfigurator.OnParentPaneResize invoked`,
  and `ExcelRefEditControl_Loaded`'s "invoked" / "warning host found" (2 lines per Cell Reference box on
  every load: 32 per Balance pane open).
  Kept: `RecomputeWidthBounds` (only when it clamps), the `ADXAfterTaskPaneShow` widening line,
  `ADXBeforeTaskPaneShow`, `RelaunchPane`.

## `Views\ExcelRefEditControl.xaml` / `Views\GLLOVs.xaml` (Cell Reference text cut off, found with OISR-23017)

- **Cell Reference text sat low and was cut in half in Insert LOVs, most visible at 150%.** The control's
  TextBox was top-aligned with 6px top/bottom padding: a 13pt line (~17.3 DIP) + 12 padding + 2 border does
  not fit in Insert LOVs' Height=28 (3.3 DIP clipped) or quite in 30 (Segment Values, ~1 DIP).
  Fixed: `VerticalContentAlignment="Center"`, `Padding="8,0"` - the text is centred in whatever height the
  control has. Every use sets a fixed height (28/30/32, or 30 via `CompactRefEditControl`), so no control
  changes size. Insert LOVs' Cell Reference is now Height=30 like Segment Values. Verified by screenshot at
  100% and 150% (Insert LOVs and Segment Values now identical). AIPowered 11.1.3 has the same padding (its
  LOVs box is already 30) - open for the AIPowered port.

## `AddinModule.cs` / `Views\GLCubeDetails.xaml.cs` (long cube names in the ribbon, OISR-22854 port)

- Ported from AIPowered 11.1.3 `9a00c07`, with the limit set to 25 for FinalWorkingCode (user's call): new
  `AddinModule.SetCubeRibbonCaption(fullCaption)` shows the cube name in full up to 25 characters, longer
  names as their first 25 characters + "..." (the "Cube: " prefix is not counted), and puts the full
  "Cube: <name>" in its SuperTip; "Cube: Select cube" (written with 1-3 spaces in different places, compared without spaces) keeps
  the default SuperTip "Click to get list of available cubes". The 3 writers use it (cube refresh, logout,
  `GLCubeDetails.UpdateRibbonForCube`). Regression check: `RibGetCube.Caption` is never read back (the cube
  comes from `AppState.SelectedCube`); `RibbonStateHelper` only enables/disables by name; the only caption
  comparison (`RibSegS_OnChange`) is on the Segment dropdown's items, which this does not touch; nothing else
  sets the SuperTip. Truncation checked with a harness (25-char name unchanged, 26 -> first 25 + "...").
  **Status: FinalWorkingCode `11.1.1`.** Build-verified.

## `ViewModels\GLConfiguratorViewModel.cs` (Balance Configurator flooded the log ("Not a legal OleAut date") and read numbers as dates, OISR-23022)

- **Reported (QA, new MSI, many-sheet workbook):** slow refresh, no response, black screen while testing. QA's
  `GLSense_Logs_25-Nov-2026.log` has 24,003 of its 27,779 lines as one WARN, `GetRangeValueSafe: failed to convert
  OADate to DateTime (falling back): Not a legal OleAut date.`, about 10,000 a minute (11:28-11:31) while the Balance
  Configurator was open.
- **Cause:** `GLConfiguratorViewModel.GetRangeValueSafe` read every number in a referenced cell as an Excel date
  (`DateTime.FromOADate`). A number outside Excel's date range, such as an account code like 11520000, threw. Each
  throw logged an exception (plus a Debug line on every call). The function runs from `GetFieldValue`, which the
  field-state getters (`IsComboEnabled`/`IsRefEnabled`, Journal validation) call every time WPF re-reads them, so
  this was a hot loop on Excel's thread. Numbers inside the date range were wrong too: 1110 in an account
  reference came back as "1903-01-15".
- **Fix:** new `asDate` parameter. Only a date-type field (Start Date / End Date only; new `IsDateField`)
  converts a number, and only within Excel's date range (-657435 <= d < 2958466), so nothing throws. Every other
  number is returned as text. Callers: `GetFieldValue` and `OnRefEditTextChanged` pass `IsDateField(field)`;
  balance type and account assignment keep the default. The per-call Debug line is removed. Date fields keep the same yyyy-MM-dd result. Period / End Period are text period names
  ("Jan-24") matched by name, not dates (developer, 25-Nov-2026), so a number there stays text. A date in a Period cell is the user's
  mistake and the reference stays invalid. Cell text is now trimmed (`GetRangeValueSafe` returns `s.Trim()`): single-value
  fields compared it untrimmed, so " Jan-24 " never matched; multi-value fields already trimmed each part.
- **Verified:** build. A .NET check of the conversion: 11520000 -> "11520000" (the old code throws exactly "Not a
  legal OleAut date."), 1110 -> "1110", 45306 as a date field -> "2024-01-15", 45306 otherwise -> "45306",
  "Jan-24" unchanged.
- **Same-issue sweep (pattern: number -> FromOADate without a range check, logged per call):** all `FromOADate`
  uses in both trees. `GLDailyRatesViewModel`/`GLPeriodByDateModel` try it only on date input and catch silently;
  `GLGetPeriodByDate` already has `TryFromOADate`; the date UDF helpers convert a date argument once per formula
  call. None of them loops. AIPowered `GetRangeValueSafe` had the same flaw (its fix-log section 141), fixed the same way.
- **Also in the ticket, not code:** QA's MSI predates the refresh changes (gzip OISR-22975, Excel-thread refresh,
  busy guard); refresh/drilldown timings are being measured on the current build.
  **Status: FinalWorkingCode `11.1.1`/`11.1.2`/`11.1.3`.** Build-verified; Balance Configurator open 60 s on a numeric Activity reference: 0 OADate warnings (25-Nov-2026).

## `Models\BalanceDtoModel.cs` / `Drilldowns\DD_BL.cs` / `GLSenseExcelFunctions.cs` (GetBalance segment values with special characters: backslash/apostrophe changed, markers lost in the ";" form, OISR-22901)

- **Reported part (GetBalance, GLSense Online vs MSI):** QA's screenshots show the add-in correct for `!@#2`, `~118`
  and `11$9` (direct and by reference); GLSense Online shows #VALUE!/"Missing Segment value"/"No Data!!!". That part
  is on the Online side. Reviewing every add-in path that parses GetBalance arguments found three data errors:
  1. `BalanceDto.NormalizeStrings` (and the copy in `DD_BL`) ran `Regex.Unescape` on every argument: `100\200` ->
     `100`, `\118` -> `8`, `C:\1000` -> `C:@0`, and `A\B` threw, so that formula got no balance at all.
  2. The same function trimmed apostrophes at either end: `'118` -> `118`.
  3. All segments in one argument (`"01;--1000;1000~"`): `GLSenseExcelFunctions.NormalizeCombinedSegment` ran
     `CleanSegmentValue` on each piece, so `--1000` (exclude) was sent as include, `1000~` (non-summary) as summary,
     and `--2000|--3000` as BETWEEN 2000 / --3000. Drilldown splits the same text without stripping, so refresh and
     drilldown disagreed.
- **Fix:** `NormalizeStrings` uses the value as given: trims whitespace and surrounding double quotes (straight and
  curly) only. `NormalizeCombinedSegment` only trims; the request builder (`CreateSingleSegmentValue` /
  `CreateRangeSegmentValue`) already reads "--", "|" and a trailing "~".
- **Note:** cache keys of ";"-form formulas that use "--" or a trailing "~" change (the markers are now part of the
  key), so such cells need a refresh once; before, an exclude and an include of the same value shared one key.
- **Verified:** builds; copies of the new code: `100\200`, `\118`, `A\B`, `'118` unchanged, `"118"` -> `118`,
  a lone `"` -> empty, curly quotes removed; `01;--1000;1000~;--2000|--3000;"~118"` -> each piece keeps its marker.
  Not yet run in Excel.
- **Same-issue sweep (pattern: argument text rewritten before it is read):** AIPowered 11.1.3 has the same three
  (fixed the same way, its CLAUDE.md 142). Still open, in the formula-text parser `ClsFormulaParser` used by
  drilldown, the Balance Configurator and the period windows: only `$` references are resolved (a relative `B2` is
  read as the text "B2"), `&` is removed or turned into a quote (`R&D` -> `RD`), and unquoted empty arguments are
  dropped in cells with several calls. The 11.1.3 refresh reads formulas with its own resolver and is not affected.
  Values containing `,` `;` `|` `%` or a trailing `~` can't be written at all: those are GLSense's operators.
- **Follow-up: `Helpers\ClsFormulaParser.cs` (drilldown, Balance window, Excel-precedents drilldown).** Legacy VB.NET
  logic, ported as is. Its "$ = reference" rule matches what GLSense writes (RefEdit always writes a `$`: `$A$1`,
  `$A1`, `A$1`), and its "&" handling exists for the CTD/JED period range GLSense writes (`start&"~"&end`) - both
  kept. Run on ~30 formula shapes (real parser source, Excel replaced by fake cells) it showed three bugs, fixed:
  - A. `FormulaArgs_Values` / `ExtractArguments_WithValues` removed every "&" from an argument that also had "~",
    including a plain quoted value: `"R&D~"` -> `RD~`, `"~R&D"` -> `~RD`. Now only for a non-literal (the period join).
  - B. `Formula_Values` (Excel-precedents sheet) turned "&" into a quote in every argument: `"R&D"` -> `RD`, and a
    referenced cell holding `R&D~` -> `RD~`. Now a plain quoted value and a resolved reference are used as they are;
    only `"Jan-24"&"~"&"Mar-24"` text gets the replacement it was written for.
  - C. `Formula_Values`: any `$` reference in the last two arguments took the "combined segments" branch, which kept
    only the first 10 arguments - the reference's value landed in JE Category and the other segments were dropped
    (same in VB; GetBalance has 11 fixed arguments there too). Now only a real ";" list in a segment argument
    (index 11+) is expanded, in place, with the arguments around it kept and their references resolved; a ";" in JE
    Category ("Cat A;Cat B") is no longer split into segments.
  Unchanged on purpose (hand-written formulas only; the 11.1.3 refresh evaluates them through Excel): relative
  references, sheet-qualified relative refs, names, INDIRECT/functions, `$A$1&"|"&$B$1` / `"--"&$A$1` / `$A$1&"~"`,
  doubled quotes, unquoted empty arguments and `IF(...)` in cells with several calls. Harness: old vs new output
  differs only in the cases above; the CTD period range is identical for all four forms.
  **Status: FinalWorkingCode `11.1.1`/`11.1.2`/`11.1.3`.** Build-verified.

## `Models\BalanceDtoModel.cs` / `Service\PeriodDataService.cs` / `Helpers\APIHelper.cs` (drilldown hung on ledger-setup-data; server waits not in the log, OISR-23022)
- **Seen:** a Balances drilldown on a ledger whose setup data was not cached yet logged the ledger-setup-data request and
  then nothing - no response, no error, no 5-minute timeout - until Excel was killed. Nothing in the log said whether
  GLSense or the server was waiting.
- **Root cause:** `BalanceDto.EnsureLedgerDataLoaded` (and `PeriodDataService.EnsureLedgerDataLoaded` /
  `EnsurePeriodDataLoaded`, used by the period windows and the LOV window) blocked the calling thread with
  `FillResponsibilitiesAsync(...).GetAwaiter().GetResult()`. On Excel's/a window's thread the call's continuations
  (`ExecuteWithRetry` -> `ExecuteApiCall` -> `SendRequestAsync`, no ConfigureAwait(false)) were posted back to that
  blocked thread: the response was never processed and the HttpClient timeout's continuation never ran either.
  Measured on AIPowered (same code) on QA02: 8+ min hang before, 10 s after.
- **Fix:** the three fetches run with `Task.Run(...)` before blocking; `ApiHelper.ServerAPI`/`ExecuteApiCall`/
  `SendRequestAsync` and `ApiOperationHelper.ExecuteWithRetry` awaits use ConfigureAwait(false) (no UI work after them).
- **Logging:** `ApiHelper.ServerWait` - while a request is open, "Still waiting for the server: <endpoint> - no response
  from the server yet / the server answered HTTP n after x s, still receiving its response, after N s (<url>)" every
  30 s as WARN (written without debug mode); then "Server timing: <endpoint> - HTTP n, server's first answer after x s,
  response complete after y s, n chars" (INFO above 10 s, else DEBUG). Used by `ServerAPI` (every drilldown, ledger/
  segment/period fetch, login, cube, jobs), `HttpUploadFileAsync` and the workbook refresh upload (`BulkRefreshProcess`).
  The HttpClient timeout is logged as "The server did not answer <endpoint> within 5 minutes" instead of "API call
  cancelled". So a log now shows whether the server answered and when.
- **Same-issue sweep (blocking wait on a server call):** no other `.GetAwaiter().GetResult()` / `.Result` on a server
  call in FinalWorkingCode's GLSense project besides the three fixed. AIPowered 11.1.3: same fix (its CLAUDE.md 144, 147).
  Attachment/job-output downloads (`GLSense_DownloadFile`, `GLSubmittedJobsViewModel`) are awaited, not blocked; no
  ServerWait there.
  **Status: FinalWorkingCode `11.1.1`/`11.1.2`/`11.1.3`.** Build-verified; not yet run in Excel.

## `Models\BalanceDtoModel.cs` / `Drilldowns\DD_BL.cs` (Balance drilldown on a combination-string formula sent no segments; account lookup crashed, OISR-22982)

- **QA (08-Dec):** Balance drilldown failed on formulas whose segments are one combination string (`;;~118,1000;;`).
  Not special-character related: in the VM every `;;...;;` formula failed, plain `;;1000,1100;;` too.
- **Cause 1:** drilldown passes the 13 formula arguments (refresh pads to 32). `ProcessSegmentsBasedOnFirstValue`
  read `Math.Min(segment count, argument count)` pieces of the combination string - 2 here, both empty - so the
  request had no `segments` and the server answered HTTP 500.
- **Fix 1:** a combination string carries every segment in one argument; it is read for all segments.
- **Cause 2:** `ExtractAccountValue` indexed `funcValues[11 + accountIndex]` without a bound check: a formula with
  fewer segment arguments than the account's position (`1000|1110` in argument 12) threw ArgumentOutOfRange.
- **Fix 2:** returns empty when the slot isn't there; the title skips an empty account.
- **Verified:** VM (Excel, QA's workbook, cube "102 EBS to Blaze"): `;;1000,1100,1110,1400;;`, `;;~118,1000;;`,
  `;;11$9,1000;;`, `;;!@#2,1000;;`, QA's F12 drill down (HTTP 200, 133-row drilldown sheet);
  `1000|1110` / `~118|1110` no longer crash (HTTP 200, "No Balance drilldown exists").
- **Same-issue sweep:** `CreateFromXllParameters` is also used by the UDF path (padded arguments, not affected).
  AIPowered 11.1.3 had both bugs (its CLAUDE.md 152). XLEdge has no such code.
- **Status: FinalWorkingCode `11.1.1`/`11.1.2`/`11.1.3`.** Build-verified, VM-verified.

## `Drilldowns\DDDatatoWorksheet.cs` / `Helpers\DrilldownHelpers.cs` (drilldown sheet used range out to column XEZ, OISR-23106)

- **Reported:** a drilldown sheet with data up to column Z showed every column as in use, so the horizontal scroll bar
  thumb was tiny and dragging it jumped thousands of columns.
- **Cause:** the drilldown writes its sheet-name marker (used to recognise the sheet for Journal/Subledger drilldown and
  the ribbon state) to `XEZ5` (`AppConstants.DrilldownSheetMarkerCellAddress`), column 16,380.
- **Fix (developer's choice):** the marker is now in `G1`, in row 1's header band. Its font colour is set to the cell's
  fill colour, or white when the cell has no fill (`HideWorksheetMarker`, called when the marker is written and again
  after `FinalizeSheet` fills rows 1-3). The three readers (`DDDatatoWorksheet.GetWorksheetMarkerValue`,
  `AddinModule.GetDrilldownSheetMarkerValue`, `RibbonStateHelper.GetSheetMarkerValue`) now share
  `DrilldownHelpers.ReadSheetMarker`, which reads `G1` and falls back to `XEZ5`
  (`AppConstants.LegacyDrilldownSheetMarkerCellAddress`) for sheets saved by older builds. Drilling into such a sheet
  again (developer's requirement: existing files get fixed too) clears it (`ws.Cells.Clear()`, and
  `StoreWorksheetMarker` clears `XEZ5` explicitly and reads `UsedRange` so Excel shrinks the used range), then
  writes the marker to `G1`.
- **Known effect:** a non-empty `G1` stops the `C1` timestamp from spilling past column F (only if C:F are narrow).
- **Same-issue sweep:** no other far-away cell writes in this project (`XEZ`/`XFD` grep). AIPowered 11.1.3 has the same
  `XEZ5` marker (`GLSense.Addin.Core\AppConstants.cs`, plus a copy in `GLSense\AddinModule.cs`), not changed here.
  **Status: FinalWorkingCode `11.1.1`.** Build-verified. Excel-verified locally (`ExcelSmoke\Tests\OISR-23106.ps1`, QA02,
  09-Dec-2026) on QA's OISR-22982 workbook, whose `special_BL_G9` was made by an older build (used range `A1:XEZ15`,
  marker in `XEZ5`): Balances drilldown on `special!G9` reused that sheet, `XEZ5` emptied, G1 = sheet name with font =
  fill colour, used range `A1:AD14` (table ends at AD). With the marker only in `XEZ5` and the sheet renamed, a second
  drilldown still found the sheet through `XEZ5` (sheet count unchanged) and cleaned it the same way.

## `GLSenseExcelFunctions.cs` / `AddinModule.cs` / `ViewModels\GLConfiguratorViewModel.cs` (#CALC! after changing a referenced cell; Live Calc only from the Balance Configurator, OISR-23100)

- **Reported (Mortenson):** changing YTD to PTD in a referenced cell turned every balance cell to `#CALC!`; after a
  Range refresh some cells kept their value and others showed `#CALC!`.
- **Causes found:**
  1. `RefreshFormulaCells` (Range refresh) set `AppState.SingleRefresh` (the ribbon "Calculate Now" / Live Calc flag)
     to true and only reset it on an exception. After any successful Range refresh, every later recalculation sent one
     balance request per cell, all at once, with the ribbon still showing Live Calc off.
  2. `GLSense_GetBalance` decided cache / server / batch inside its `Task.Run`, so it read whichever flag value was set
     by then, not the one of the calculation that called it. It also kept the caller address in a shared static
     (`XLLR1C1`), which concurrent cells overwrote.
  3. Even a plain cache read went through the async path, leaving the cell pending until the background task returned
     the result. `#CALC!` is not produced by GLSense; the likely source is Excel abandoning pending async results when a
     recalculation is cancelled or restarted (not proven).
- **Rule (developer, 09-Dec-2026):** Live Calc is honoured only when the Balance Configurator inserts a formula. An
  Excel-triggered recalculation, Calculate Now, and Sheet/Book/Range refresh never look at it. Order: Sheet/Book refresh
  (batch) → Range refresh (server) → Configurator insert with Live Calc on (server) → otherwise cache, else
  "Click Refresh...".
- **Fix:** new `AppState.ForceServerBalance`, true only around GLSense's own calculation of the cell: each
  `cell.Dirty(); cell.Calculate()` in `RefreshFormulaCells`, and the `rng.Formula = ...` write in
  `GLConfiguratorViewModel.WriteFormulaToCell` (set from `SingleRefresh`, i.e. only when Live Calc is ticked). Both are
  reset in `finally`. `RefreshFormulaCells` no longer touches `SingleRefresh`, which is now only the ribbon checkbox
  state. `GLSense_GetBalance` reads `StartBatchCalc` / `ForceServerBalance` synchronously. A plain recalculation
  returns the cached value or "Click Refresh..." directly (no `Task.Run`). The batch and server paths still run in the
  background, with the caller address captured beforehand and passed to `ExecuteSingleRefreshAsync`. The result
  conversion moved to `ToBalanceResult` (same mapping).
- **Same-issue sweep:** `SingleRefresh` had no other readers. The other async UDFs (`GLSense_GetDailyRate`,
  `GLSense_GetAccountType`, `GLSense_GetSegmentDFF`) always call the server and don't use Live Calc or the cache, so they were left as they
  are. AIPowered 11.1.3 routes Live Calc through `OnRibbonAction("SingleRefreshToggled")` into its own core, not
  changed here.
  **Status: FinalWorkingCode `11.1.1`.** Build-verified. VM run (`ExcelSmoke\Tests\OISR-23100.ps1`, QA02, 576 cells,
  09-Dec-2026): no `#CALC!` at any stage (quiet B1 changes, B1 changes with 12 grid clicks during the recalc, Range
  refresh, Calculate Now, Live Calc ticked + recalc). Balance requests: exactly 600 = 576 (cache fill by Range refresh)
  + 24 (S5 Range refresh); 0 for every recalculation, including after a Range refresh and with Live Calc ticked; no
  ERROR lines. Uncached PTD shows "Click Refresh...", cached YTD shows the values. The `#CALC!` was never reproduced on
  the VM before the fix either, so its removal is inferred, not proven. Sheet refresh not covered: the server rejects
  this test sheet (`$G$40 ... comma separated values`, server-side). Configurator insert with Live Calc not covered.

## OISR-23149: System.Text.Json and its sibling packages -> 10.0.16 (security, 16-Dec-2026)

- **Why:** GHSA-jhxf-6qff-p2jg / CVE-2026-128145 (.NET denial of service) affects System.Text.Json 10.0.0-10.0.15.
- **Change (commit `71fafb2`, branch `11.1.1`):** `GLSense.csproj` System.Text.Json and System.Text.Encodings.Web 10.0.16
  (System.IO.Pipelines and Microsoft.Bcl.AsyncInterfaces follow as dependencies); `GLSenseSetup\OrbitGLSense.vdproj` the four
  assembly entries 10.0.0.16; `app.config` the two stale 8.0 binding redirects (8.0.0.5 / 8.0.0.0, never shipped) now
  10.0.0.16. Supporting packages (System.Memory 4.6.3, Buffers 4.6.1, Tasks.Extensions 4.6.3, ValueTuple 4.6.2) already
  meet 10.0.16's needs.
  The same commit moves the AIPowered folder's Addin.Core and Shared from 10.0.9/10.0.11 (compile-checked with
  SignAssembly=false: its .pfx strong-name keys need an admin import).
- **Status:** Debug build OK, no vulnerability warning, bin DLLs 10.0.0.16. Not run in Excel. Ships only with a new MSI
  (uninstall + reinstall); not deployed.

## `Utilities\StrictCertificateValidator.cs` (every server with an ECDSA certificate rejected, 16-Dec-2026)

- **Seen:** login to `https://orbpgqa.orbit8.com/reporting` (new PostgreSQL-based QA server) failed on the first REST
  call after the browser login: `NotSupportedException: The certificate key algorithm is not supported` from
  `PublicKey.get_Key()` in `IsStrongCertificate`; no chain errors, so Windows trusted the (ECDSA) certificate.
- **Cause:** `cert.PublicKey.Key` supports only RSA/DSA on .NET Framework and throws for an EC key; the validator's
  catch rejected the connection. Any server with an ECDSA certificate failed every REST/POST call.
- **Scope:** every call to the server, not only login - the validator is on every GLSense HttpClient: `APIHelper`
  (login, cubes, ledgers, segments, periods, drilldowns, uploads), Sheet/Book Refresh and Snapshot (JSON and zip),
  job logs/outputs (`GLSubmittedJobsViewModel`), `AddinModule.GLSense_DownloadFile`, About.
- **Fix:** `GetRSAPublicKey()` / `GetECDsaPublicKey()`; accept RSA >= 2048 or ECDSA >= 256 bits, reject any other key
  type (DSA was accepted before). Chain, revocation, server-auth EKU and the MD5/SHA-1 rule unchanged; an exception
  still rejects. Rejection log line names the key and signature algorithm.
- Same change as FinalWorkingCode `11.1.2` (`1306c6b`), where the compiled check was tested (RSA 1024 rejected, RSA
  2048 / ECDSA P-256/384/521 accepted) and the orbpgqa login worked in Excel. AIPowered 11.1.3: its CLAUDE.md 162.
  **Status: FinalWorkingCode `11.1.0`, `11.1.1`, `11.1.2`, `11.1.3`.** Build-verified on `11.1.1`; not run in Excel here.

## `Drilldowns\DDDatatoWorksheet.cs` (repeat drilldown kept the old scroll position, OISR-23184)

- **Reported:** after scrolling a drilldown sheet (e.g. to AS16) and running the same drilldown again, the new data
  was written to that sheet but the window stayed scrolled away from A1, so the header and rows were off screen.
- **Cause:** `PrepareWorksheet` reuses the existing sheet (activate + `Cells.Clear()`), but nothing reset the window's
  scroll position; a new sheet happened to open at A1.
- **Fix:** `FinalizeSheet` activates the sheet and calls `Application.Goto(ws.Range["A1"], true)`, which scrolls A1 to
  the top-left and selects it. Every drilldown type finishes through `FinalizeSheet`.
- **Same-issue sweep:** `DD_ExcelPrecedents` always adds a new sheet; `Clear_Sheet` / the ledger-refresh clear act on
  the user's own active sheet; the LOV sheet in `GLLOVs` is hidden. None changed. AIPowered 11.1.3 had the same gap
  (its CLAUDE.md 164).
  **Status: FinalWorkingCode `11.1.1`, `11.1.2` (`0cebd28`), `11.1.3`; AIPowered `11.1.3`.** Build-verified; not yet run in Excel.
