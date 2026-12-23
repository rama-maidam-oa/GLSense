# GLSense (AIPowered) - fix log / session overview

This file catalogs bugs found and fixed in this codebase across recent work sessions,
organized by area. Read this before touching a file listed below - it explains *why*
the code looks the way it does, so a fix doesn't accidentally get reverted or
re-derived from scratch. For the underlying architecture (AppDomain/hot-reload
boundary, thread-affinity rules, porting-from-FinalWorkingCode conventions), see
`PORTING_GUIDE.md` in this same folder.

Scope note: unless stated otherwise, every fix below is **AIPowered-only**
(`GLSense.Addin.Core` / `GLSense` host project). Two fixes were explicitly mirrored
into `FinalWorkingCode\GLSense` as well (called out below) because the user reported
them as bugs in both codebases.

**Standing rule (developer, 10-Nov-2026): every fix gets a same-issue sweep.** Name the
bug's pattern, search every other window/handler/code path here, in FinalWorkingCode and
in XLEdge for the same shape, fix the matches or list them as open with the reason, and
record the sweep in the fix's entry below ("Same-issue sweep:"). A fix without a recorded
sweep is not finished.

---

## 1. Window "blank gap" saga (SizeToContent) - READ THIS FIRST

**STATUS: RESOLVED, user-confirmed.** The fix in **1.4e** (`Window.ContentRendered`
hook in `BaseWindow.cs`) was tested by the user after a clean rebuild + fresh Excel
session and confirmed to have "perfectly solved the issue" across `GLCubeDetails`,
`GLServerConfiguration`, and `GLMessageWindow` - the last 3 windows that were still
showing the gap. Combined with 1.4 (`SizeToContent="Width"` for static-content
windows) and 1.4b/1.4c (per-window post-async-load resettle hooks), this closes the
saga. If this exact symptom (blank gap on open, fixed by a manual resize or a click on
the resize border) ever reappears on a window not listed below, re-read 1.4e first -
don't re-derive 1.1/1.2/1.3 from scratch, they were real but insufficient steps along
the way, not the actual fix.

Many `BaseWindow`-derived dialogs (GLMessageWindow, GLLoginDetails, GLDailyRates,
GLGetPeriod family, GLSegmentDiscovery, GLSegmentFunctions, etc.) showed a blank gap
near the window edge/footer on open, which only corrected itself once the user
manually resized the window. This went through several iterations before landing on
the actual fix - the earlier iterations are documented here too because their
supporting code (`BaseWindow.ForceSizeToContentResettle`/`PumpDispatcherFrame`, the
DPI-change resettle) is still in place as defense-in-depth, even though it's no longer
the primary fix for the windows listed in 1.4.

### 1.1 First theory (superseded): `"*"` row collapse

Original theory: a bare `Grid.RowDefinition Height="*"` for a window's content row
collapses toward 0 during `SizeToContent`'s infinite-availSize measurement pass
(opposite of how DataGridColumn `"*"` behaves). Fix applied: convert the
content-driving row from `"*"` to `"Auto"`, add a genuine empty `"*"` spacer row
between content and the footer, bump the footer row's `Grid.Row` index. Applied to
~10 windows. This helped in some cases but did **not** fully explain the bug - the gap
still recurred (see 1.2-1.4).

### 1.2 `BaseWindow.OnLoaded` resettle timing fix

`BaseWindow.cs` has `ForceSizeToContentResettle()` (toggles `SizeToContent` off/on with
a sub-pixel Width/Height nudge to force a genuine native HWND resize, since
`UpdateLayout()` alone only flushes WPF's logical tree, not the Win32 window). This was
originally deferred via `Dispatcher.BeginInvoke(..., DispatcherPriority.ContextIdle)`,
which raced against the window's first paint: on a cold first open (JIT/resource
loading busy the dispatcher long enough), the deferred fix usually won; on a warm
reopen of the same window type, the stale layout would get painted first. Fixed by
calling `ForceSizeToContentResettle()` synchronously in `OnLoaded`, then pumping a
nested dispatcher frame (`PumpDispatcherFrame()`, WPF's "DoEvents" equivalent) to flush
all pending layout/native-resize work before `OnLoaded` returns - removing the race
entirely. Both methods live in `Views/BaseWindow.cs`.

**Correction (see 1.4d below): the nudge amount used here was itself broken from the
start** - it was only `+0.1` logical units, which rounds to under one physical device
pixel at every DPI scale WPF actually renders at, so the native HWND very likely never
changed size at all. 1.4d fixes this - read it before assuming this section's
`ForceSizeToContentResettle()` genuinely forces a resize.

### 1.3 DPI-change resettle

`BaseWindow.AdjustForDpiChange` (fired on `WM_DPICHANGED`) applies a `LayoutTransform`
to rescale window content and calls `InvalidateMeasure()` - a purely logical
invalidation, same category of problem as 1.2. Since this add-in only applies
Per-Monitor-V2 DPI awareness via a scoped thread context (not a real app manifest,
because it's hosted inside Excel's own process - see `DpiAwarenessHelper`), Windows
commonly fires `WM_DPICHANGED` moments after a window opens even without moving
monitors, especially at >100% display scaling (125%/150%, the norm on business
laptops). This could silently re-collapse a window right after `OnLoaded`'s resettle
already fixed it. Fixed by also calling `ForceSizeToContentResettle()` +
`PumpDispatcherFrame()` from inside `AdjustForDpiChange` for `SizeToContent` windows.

### 1.4 Actual root fix (current, canonical): drop the buggy axis entirely

After a clean rebuild + fresh Excel session (version folder deleted and recreated) the
gap **still occurred on every window**, disproving 1.1 as a full explanation (by then
`GLLoginDetails.xaml` had zero `"*"` rows at all and still showed it). The real,
user-confirmed fix: for any dialog whose content height is static (fixed number of
rows, nothing conditionally shown/hidden via `Visibility="{Binding ...}"`), don't use
`SizeToContent="WidthAndHeight"` at all - switch to `SizeToContent="Width"` and give the
window an explicit `MinHeight`/`MaxHeight` range instead. This removes the height axis
from WPF's (buggy, in this hosting environment) dual-axis auto-measurement entirely,
rather than trying to patch around it.

Applied to (all confirmed via grep to have zero conditional rows):
`GLLoginDetails.xaml` (user's own fix, MinHeight="100" MaxHeight="230"),
`GLDailyRates.xaml` (350/450), `GLGetPeriod.xaml` (345/450),
`GLGetPeriodByDate.xaml` (345/480), `GLGetPeriodByYear.xaml` (345/480),
`GLGetPeriodDetails.xaml` (300/450), `GLGetPeriodStartEnd.xaml` (300/450),
`GLSegmentDiscovery.xaml` (345/520), `GLSegmentFunctions.xaml` (440/520).

**`GLMessageWindow.xaml` was deliberately left on `SizeToContent="WidthAndHeight"`** -
its message text genuinely varies in length, so a fixed height range would clip long
messages or leave dead space for short ones. It still benefits from 1.2/1.3's
defensive resettle. If it ever shows the same gap, don't reach for 1.1/1.2/1.3 first -
work out the correct mirrored fix (`SizeToContent="Height"` with a narrower/fixed width
range) instead, following the same reasoning as 1.4.

**If a new window shows this same gap symptom:** check whether its content rows are
ever conditionally hidden. If no: apply 1.4 (this is the fix that actually works).
If yes (content height genuinely varies): leave `SizeToContent="WidthAndHeight"`,
rely on 1.2/1.3's resettle safety net, and consider whether an inner `ScrollViewer`
with a sane `MaxHeight` is a better fit than fighting `SizeToContent` on that axis.

### 1.4b GLCubeDetails: content that loads asynchronously *after* Loaded

`GLCubeDetails` correctly keeps `SizeToContent="WidthAndHeight"` (it has a real
`DataGrid` in a `"*"` row - see 1.5's legitimate-`*`-usage list) and still showed the
gap on initial open, clearing only once the user picked a cube. Root cause: its own
`Window_Loaded` handler is a *second* `Loaded` subscriber (wired via XAML,
`Views/GLCubeDetails.xaml.cs`) that runs after `BaseWindow.OnLoaded` in the same
routed-event dispatch. `BaseWindow.OnLoaded`'s resettle (1.2) is synchronous and
finishes before `Window_Loaded`'s async chain (`Window_Loaded` -> ...
-> `LoadCubeData` -> `UpdateGridAsync`) has set `dgCubes.ItemsSource` - several
`await`s deep - so the resettle always measures an empty grid. Selecting a cube later
runs the same `UpdateGridAsync` while the window is already visible, which is just an
ordinary live-content relayout WPF handles correctly on its own - that's why "picking a
cube fixes it" looked like the trigger, when really it was just the first time real
row data existed at all.

Fix: made `ForceSizeToContentResettle()`/`PumpDispatcherFrame()` `protected` (were
`private`) in `BaseWindow.cs` so a derived window can call them again once its own
async content has actually loaded. `GLCubeDetails.xaml.cs`'s `UpdateGridAsync` now
calls both right after `dgCubes.ItemsSource` is set and `DgGridUpdate` completes. If
another window shows this "gap until data loads" variant (as opposed to 1.1's
already-fixed variant or 1.4's), the fix is this pattern, not another row-structure
change: call `ForceSizeToContentResettle()` + `PumpDispatcherFrame()` again from
wherever that window's real async content finally lands, not just once in `OnLoaded`.

### 1.4c The 1.4b pattern applied to every other window with the same shape

Once 1.4b's pattern (resettle again after real async content lands, not just once in
`OnLoaded`) was identified, every other `BaseWindow`-derived window still on
`SizeToContent="WidthAndHeight"` with a `DataGrid`/data-driven content was audited for
the same bug shape. Two call-graph shapes turned up, needing two different fixes:

**Shape A - content-loading chain is fully `await`ed by `Window_Loaded` itself.** Just
call `ForceSizeToContentResettle()` + `PumpDispatcherFrame()` right after that `await`
returns, in the View's code-behind:
- `GLAbout.xaml.cs` - `AboutWindow_Loaded`, right after `await CheckInstanceCompatibility()`.
- `GLJobsMonitor.xaml.cs` - `Window_Loaded`, right after `await vm.LoadJobsAsync()`.
- `GLRollerGroups.xaml.cs` - `Window_Loaded`, right after the `Dispatcher.InvokeAsync`
  block that follows `await vm.LoadSegmentsAsync(...)` (verified `LoadSegmentsAsync`'s
  internal `SelectedSegment` setter calls the synchronous, non-fire-and-forget
  `LoadSegmentValues()` directly, so by the time the `await` returns the grid's real
  data is already in place).

**Shape B - the ViewModel populates the grid via a fire-and-forget call, detached from
`Window_Loaded`'s own `await` chain** (e.g. a property setter does
`_ = SomeAsyncLoad();`/`Task.Run(...)` rather than being awaited by the caller) - there
is no View-side `await` point to hook after. Fixed with a callback property on the
ViewModel (matching the existing `ShowWarningAction`/`HideBusyAsyncAction` convention
already used in these ViewModels), invoked from inside the ViewModel right after the
grid's backing collection/property is actually populated on the UI thread, with the
View wiring it in its constructor next to those other callbacks:
- `GLLovViewModel.cs` - added `Action DataLoadedAction`, invoked inside
  `LoadLovRowsAsync`'s `_dispatcher.InvokeAsync` block, right after the `LOVRows.Add(r)`
  loop (population is triggered by `LOV_SelectedLedger`'s setter calling
  `LoadLovRows()`, which does `Task.Run(async () => await LoadLovRowsAsync())` -
  fire-and-forget). Wired in `GLLOVs.xaml.cs`'s constructor.
- `SegmentSelectorViewModel.cs` - added `Action DataLoadedAction`, invoked at the end of
  `UpdatePagingAndGrid()` (population is triggered by `SelectedSegment`'s setter doing
  `_ = LoadSegmentValuesAsync();` - fire-and-forget). `UpdatePagingAndGrid()` is a
  shared choke point for every paging/filter/search update too, not just the initial
  load - deliberately left un-guarded (no "first load only" check) since resettling an
  already-correctly-sized window is a cheap no-op. This ViewModel is shared by three
  windows, all wired the same way in their constructors: `GLSegmentRef.xaml.cs`,
  `GLSegmentManager.xaml.cs`, `GLSegmentValues.xaml.cs`.

**Ruled out** (checked, don't need this fix): `GLUserConfig` (grid fully populated
synchronously in the constructor before the window shows), `GLServerConfiguration`
(synchronous `XDocument.Load`, no `await`), `GLLogin` (server list loaded
synchronously; WebView2 content isn't row-driven), `GLDrilldownCustomization`
(WebView2-only, not row-driven), `GLMessageWindow` (fully synchronous constructor, no
`Loaded` handler - see 1.4's own note on why it stays `WidthAndHeight`), `GLWaitWindow`
(no data-driven content). `AttachmentsDialog` has the same `Window_Loaded`-runs-after-
`OnLoaded` shape but populates synchronously and already has a defensive
`ScrollViewer.MinHeight="220"` floor (see 1.1) - flagged as low-priority/likely already
masked rather than fixed outright.

**If yet another window turns up with this symptom:** first figure out which shape it
is (does `Window_Loaded` fully `await` the load, or does a property setter fire it
off detached?) before choosing which of the two fixes above to copy.

### 1.4d The actual reason the gap survived every fix above: the nudge never worked

After 1.4b/1.4c shipped, the user re-tested and the gap was **still there on both
`GLCubeDetails` and `GLServerConfiguration`** - the second of which was in 1.4c's own
"ruled out" list (its grid loads fully synchronously before `Loaded` even fires, so
`OnLoaded`'s single resettle should have measured it correctly the first time). That a
window with zero async-loading quirks still showed the bug meant the resettle
mechanism itself - not its timing - was broken. The user also reported the specific,
crucial detail that a mere **click** on the resize border (not even a drag) fixes it.

Root cause: `ForceSizeToContentResettle()`'s Width/Height nudge was only `+0.1` logical
units. At every DPI scale WPF actually renders at (100%/125%/150%...), `0.1` logical
units rounds to under one physical device pixel - so the native HWND's actual on-screen
size never changed at all. The whole "toggle SizeToContent off/on + nudge" trick had
likely been a near-total no-op at the Win32 level since it was introduced in 1.2 - it
just happened to go unnoticed on windows where 1.1's row-structure fix or 1.4's
`SizeToContent="Width"` change independently masked the symptom. A user clicking
(not even dragging) the resize border works because Windows' modal sizing loop forces
an actual non-client-frame recalculation and lets DWM recompose the window - a Win32-
level action, not a WPF logical-layout one.

Fixed in `ForceSizeToContentResettle()` (`Views/BaseWindow.cs`) two ways:
1. The nudge amount changed from `+0.1` to `+1.0` - a full logical pixel, guaranteed to
   produce an actual device-pixel size delta regardless of DPI scale.
2. Added an explicit `SetWindowPos(hwnd, ..., SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER |
   SWP_NOACTIVATE | SWP_FRAMECHANGED)` call (new P/Invoke declaration, next to the
   other Win32 imports near the bottom of the file) right after the `SizeToContent`
   toggle - this is the direct, well-known Win32 idiom for "force this window's
   non-client frame to recompute and let DWM redraw it" without actually moving or
   resizing anything, and is functionally what a resize-border click triggers
   internally. This does not depend on the Width/Height nudge working at all, so it's
   the more load-bearing half of this fix.

This should be the actual, final fix for every window still depending on
`ForceSizeToContentResettle()` (i.e. everything NOT already moved to
`SizeToContent="Width"` per 1.4) - `GLCubeDetails`, `GLServerConfiguration`,
`GLMessageWindow`, `GLAbout`, `GLJobsMonitor`, `GLRollerGroups`, `GLLOVs`,
`GLSegmentRef`/`GLSegmentManager`/`GLSegmentValues`, `GLUserConfig`, `GLLOVs`,
`GLDrilldownCustomization`, `GLLogin`, `GLWaitWindow`. If the gap survives THIS fix on
any of them, the resettle mechanism itself is no longer the suspect - look elsewhere
(e.g. genuinely re-verify the deployment/rebuild note at the bottom of this file first,
then reconsider whether that specific window's content is measured correctly at all).

**This diagnosis turned out to be incomplete - see 1.4e, the actual final fix.**

### 1.4e The REAL final fix: `SetWindowPos` only works on an already-painted window

1.4d's fix was real and necessary, but not sufficient. The user re-tested and precisely
scoped the remaining bug: the gap survived on **exactly** `GLCubeDetails`,
`GLServerConfiguration`, and `GLMessageWindow` - and on **no other window**, including
several with the identical DataGrid-in-`"*"`-row/`SizeToContent="WidthAndHeight"` shape
(`GLAbout`, `GLJobsMonitor`, `GLRollerGroups`, `GLLOVs`,
`GLSegmentRef`/`GLSegmentManager`/`GLSegmentValues`, `GLUserConfig`). That precise a
split meant there had to be a real, mechanical difference between these 3 and
everything else - not just "some windows have async content and some don't" (several
working windows have async content too).

The actual difference, found by tracing every one of these windows' invocation
(`ShowDialog()`, all of them, always `new`, no cached instances - ruled out),
`XAML` attributes/Min-Max ranges (no pattern), and exactly *when* each window's own
code calls `ForceSizeToContentResettle()` a second time:

- Every "working" window happens to get a **second** resettle call from somewhere that
  is only ever reached *after* `ShowDialog()`'s nested message loop has already painted
  the window once - either an `await`-chained continuation in its own `Window_Loaded`
  (1.4c Shape A: `GLAbout`, `GLJobsMonitor`, `GLRollerGroups`) or a `DataLoadedAction`
  ViewModel callback (1.4c Shape B: `GLLOVs`, the `SegmentSelectorViewModel` trio).
  `GLUserConfig` similarly has an unconditional `Window_Loaded` that always runs a
  busy-overlay/network round trip after first show. This was never a deliberate part of
  1.4b/1.4c's design - it was an accidental side effect of those windows needing
  *some* post-load hook for other reasons, which happened to also run after paint.
- `GLServerConfiguration` and `GLMessageWindow` have **no `Loaded` handler of their own
  at all** - all their content loads/builds fully synchronously in the constructor,
  before the window is ever shown. The only resettle call either of them ever receives
  is `BaseWindow.OnLoaded`'s, which runs *inside* the `Loaded` routed event - i.e.
  before `ShowDialog()`'s message loop has painted the window for the first time.
- `GLCubeDetails` has a second resettle call inside `UpdateGridAsync` (1.4b), but on a
  fresh open with no cube already selected in `AppState`, the `Window_Loaded` branch
  that would reach it is gated behind a "was a cube already selected" check and never
  runs at all - collapsing this window to the same single-pre-paint-resettle situation
  as the other two on that (common) code path.

The mechanism: `SetWindowPos(..., SWP_FRAMECHANGED)` (1.4d) tells Windows to recompute
a window's non-client frame and let DWM recompose it - but that only has something to
act on once the window actually has a first frame on screen. Calling it *before* the
window has ever been painted is as much of a no-op as a user trying to "click the
resize border" of a window that isn't visible yet. Every fix through 1.4d kept
targeting *how* the resettle worked; this is the first one that identifies *when* it
was actually running.

**Fix**: `BaseWindow`'s constructor now also subscribes
`this.ContentRendered += OnContentRendered;` - `Window.ContentRendered` is the one WPF
event guaranteed to fire only after the window's content has actually been rendered/
painted on screen for the first time. `OnContentRendered` calls the exact same
`ForceSizeToContentResettle()` + `PumpDispatcherFrame()` pair as `OnLoaded` does. This
gives every `BaseWindow`-derived window a guaranteed post-paint resettle pass
regardless of whether that specific window happens to have its own async
`Window_Loaded` continuation or `DataLoadedAction` callback - fixing `GLCubeDetails`,
`GLServerConfiguration`, and `GLMessageWindow` without any window-specific changes, and
without needing to remove the (now largely redundant, but harmless) per-window hooks
added in 1.4b/1.4c.

**If the gap survives this fix on anything**, `ForceSizeToContentResettle`/
`PumpDispatcherFrame`/`OnContentRendered` are no longer credible suspects - by this
point every plausible timing/mechanism gap in the resettle approach has been closed.
Re-verify the deployment/rebuild note at the bottom of this file first, and if that's
genuinely not it, treat it as a new, unrelated bug rather than another variant of this
one.

**CONFIRMED**: user rebuilt clean, relaunched Excel, and reported this "perfectly
solved the issue" on `GLCubeDetails`, `GLServerConfiguration`, and `GLMessageWindow` -
the whole saga (1.1 through 1.4e) is closed. No further action needed on this bug
unless a genuinely new trigger surfaces.

### 1.4f 1.4's own fix reintroduced a different, purely cosmetic gap - reverted for 8 windows

User supplied screenshots of `GLGetPeriod`, `GLGetPeriodByDate`, `GLGetPeriodByYear`,
`GLGetPeriodDetails`, `GLDailyRates`, and `GLSegmentFunctions`: every one showed a large
dead grey gap between the field content and the footer buttons - i.e. exactly the
visual symptom 1.4's fix was supposed to have eliminated.

Root cause: 1.4's fix (`SizeToContent="Width"` + fixed `MinHeight`/`MaxHeight` + a
genuine `"*"` spacer row between content and buttons) does stop the *collapse-until-
manual-resize* bug, but it does so by removing height from `SizeToContent` entirely -
the window opens at a **fixed height within its Min/MaxHeight range**, and whenever the
actual field content is shorter than that fixed height, the leftover space has nowhere
to go except that spacer row, appearing as a big dead gap. FinalWorkingCode's equivalent
windows don't have this problem because `DpiAwareWindow` (`Utilities/DpiAwareWindow.cs`)
implements its own custom height-fitting logic in `AdjustSizeAndScale`/similar - it
measures `root.DesiredSize.Height` and explicitly sets `Height` to fit the actual
content (clamped to available screen space), even though the XAML itself says
`SizeToContent="Manual"`. AIPowered's `BaseWindow` has no equivalent mechanism, so
1.4's fixed-height-range approach left a real, user-visible gap that 1.4 itself never
actually eliminated for these windows - it only masked the original collapse bug.

Since then, **1.4e** (`Window.ContentRendered`-based resettle in `BaseWindow`'s
constructor) was confirmed to fix the collapse-until-resize symptom **generically**,
for every `BaseWindow`-derived window, regardless of `SizeToContent` mode. That means
1.4's height-axis-removal workaround is no longer needed to avoid the collapse bug -
so windows can go back to `SizeToContent="WidthAndHeight"` (matching FinalWorkingCode's
actual shrink-to-fit visual result) without reintroducing the original problem.

**Fix**: reverted 8 windows from `SizeToContent="Width"` + spacer-row back to
`SizeToContent="WidthAndHeight"`, removed the dead `"*"` spacer row (3 total rows now:
title/content/buttons, matching FinalWorkingCode's row count exactly), and shifted the
buttons `Border`'s `Grid.Row` from `3` down to `2` accordingly: `GLGetPeriod.xaml`,
`GLGetPeriodByDate.xaml`, `GLGetPeriodByYear.xaml`, `GLGetPeriodDetails.xaml`,
`GLGetPeriodStartEnd.xaml`, `GLDailyRates.xaml`, `GLSegmentFunctions.xaml`,
`GLSegmentDiscovery.xaml`. `MinWidth`/`MaxWidth`/`MinHeight`/`MaxHeight` were left
unchanged on all of them (still useful as clamps for `WidthAndHeight`'s own sizing).

Worth calling out separately: `GLSegmentFunctions.xaml` should never have been put in
the "Width"-only bucket in the first place - its
`ParentChildSection`/`AttributesSection`/`ResultSection`/`IncludeValuesSection` borders
are conditionally `Visibility.Collapsed` in code-behind depending on the selected
function type, so its content height genuinely varies. 1.4's own documented decision
tree says exactly this case ("content height genuinely varies") should stay on
`WidthAndHeight` rather than being forced into a fixed range - this window was
mis-categorized in the original 1.4 pass.

**`GLLoginDetails.xaml` was deliberately left untouched** - it's called out in 1.4 as
"the user's own fix" (their own `MinHeight="100" MaxHeight="230"` choice), so it wasn't
touched here even though it uses the same pattern; if it turns out to have the same
dead-gap symptom, that's a decision for the user to make, not an automatic revert.

**Status**: implemented, not yet rebuilt/tested by the user.

### 1.5 Other window-chrome/layout facts established while debugging this

- `Wpf.Ui.Controls.FluentWindow` (the `BaseWindow` base class) does **not** add hidden
  chrome/margin for a normal, non-maximized window on Win11 - traced via the actual
  package source (`Wpf.Ui 4.3.0`). Don't re-suspect `WindowChrome`/glass-frame margins
  without new evidence.
- `BaseWindow.FitToAvailableWorkArea()` only shrinks (`Math.Min` against the screen
  work area) - it never grows `Height`/`Width`/`Max*` beyond a window's own
  content-driven size, so it can't be the cause of a gap getting bigger.
- Legitimate uses of a `"*"` row (NOT a bug, leave alone): `DataGrid` (GLCubeDetails,
  GLUserConfig, GLServerConfiguration, GLLOVs, GLRollerGroups, GLAbout's
  Instance-Compatibility grid), `TabControl` (GLDrilldownCustomization), `WebView2`
  (GLLogin).

---

## 2. GLBalanceConfigurator (`Views/GLBalanceConfigurator.xaml` +
`ViewModels/GLConfiguratorViewModel.cs`)

This view is a `UserControl` (not a `BaseWindow`), hosted via `ConfiguratorPaneHost.cs`
in a plain `Window` with `SizeToContent="Manual"` - none of section 1's fixes apply to
its outer host, only to its own internal layout.

### 2.1 Row spacing / label width

- Field rows (Ledger/Activity/Balance Type/.../Account Assignment(s)) were packed too
  tightly with a large unused blank area below (before the collapsed "Get Balance
  Function Parameters" accordion). Fixed by widening the shared `ConfigRowStyle`
  margin from `0,3` to `0,8`.
- That extra height, across up to ~12 simultaneously-visible rows, could exceed the
  inner field-list `ScrollViewer`'s `MaxHeight`, clipping the last row (reported as
  "Account Assignment(s) label not fully visible"). Fixed by bumping that `MaxHeight`
  from `500` to `620`.
- Separately, `ConfigLabelStyle`'s `Width` (and each row's label-column
  `ColumnDefinition`) was `140`, too narrow for longer labels like
  "Account Assignment(s):", causing visible text truncation. Widened to `190` in both
  places (15 rows + the shared style), taking the space from the combo/refedit `"*"`
  columns.

### 2.2 Journal Source/Category always disabled (fixed in **both** AIPowered and
FinalWorkingCode)

`GLConfiguratorViewModel.GetFieldValue()`'s `RefValue` branch returned the raw,
unresolved cell-address string (e.g. `'Sheet1'!$B$2`) instead of resolving it through
Excel - so whenever Activity/BalanceType/CurrencyType was set via Reference (instead of
the ComboBox), `ValidateJournalFields()`/`IsJournalValidationSatisfied()` could never
match the raw address against the hardcoded tokens (Debit/DR/Credit/CR/Net,
PTD/YTD/CTD/JED variants, E/Entered/Total), permanently disabling Journal
Source/Category. Fixed by resolving the ref through `GetRangeValueSafe()` first,
mirroring the already-correct `GetResolvedAccountAssignmentValue()` pattern in the same
file, falling back to the raw ref text only if resolution fails.

Also fixed a related token-list mismatch: AIPowered's `Converters.JournalValidationConverter`
(bound directly in the XAML `MultiBinding`s) only allowed `{PTD,YTD,CTD}` and
`{E,ENTERED}`, while `IsJournalValidationSatisfied()` (used by `FieldBinding`'s
enable-state logic) already allowed the fuller `{PTD,YTD,CTD,JED,JEDP,JEDU}` and
`{E,ENTERED,TOTAL}`. Brought the converter's lists in line with the ViewModel's. (No
change needed in FinalWorkingCode - its converter already had the full list.)

### 2.3 End Period not populating for CTD (fixed in **both** AIPowered and
FinalWorkingCode)

`OnFieldDependencyChanged`'s `BalanceType` case (which fires on every interactive
Balance Type combo pick, via `FieldBinding.ComboValue`'s setter) correctly set
`IsEndPeriodsEnabled = true` for CTD but never called `UpdateEndPeriods()` to actually
populate the `EndPeriods` collection - that method was only wired up for the
Period-changed handler, `ApplyDefaultSelections`, and formula-param loading. Added the
missing `UpdateEndPeriods()` call to the CTD branch.

### 2.3b Label-to-combo gap + combo/refedit width balance

- **Fixed 190px label column left a dead gap after short labels**: `ConfigLabelStyle`
  hardcoded `Width="190"`, so a short label like "Ledger:" left a big blank strip
  before its combo started, while the longest label ("Account Assignment(s):") used
  nearly all of it. Fixed properly (not by guessing a smaller fixed pixel value) using
  WPF's shared-size-group mechanism: each row's label `ColumnDefinition` changed from
  `Width="190"` to `Width="Auto" SharedSizeGroup="ConfigLabelCol"`, and the parent
  `StackPanel` wrapping all ~15 rows got `Grid.IsSharedSizeScope="True"`. This makes the
  label column auto-size to the single widest label across every row (so all rows'
  combos still line up at the same x), while removing the dead space after shorter
  labels down to a 1px margin (`ConfigLabelStyle`'s `Margin` changed from `0` to
  `0,0,1,0`). `ConfigLabelStyle`'s own `Width` setter was removed entirely since the
  column now controls sizing.
- **Combo vs RefEdit width balance**: previously both were `Width="*"` (50/50 split).
  Per request ("increase combo size, reduce refedit width"), changed each row's third
  column (RefEdit) from `Width="*"` to a fixed `Width="150"`, so the combo (still `*`)
  now claims all the space the fixed-width label + fixed-width refedit don't use -
  effectively larger than before, while RefEdit is narrower and consistent across rows.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 2.4 Cross-thread `NotSupportedException` on reopen

Closing and reopening the Balance Configurator threw
`System.NotSupportedException: This type of CollectionView does not support changes to
its SourceCollection from a thread different from the Dispatcher thread` out of
`PopulateDynamicCollections`. Root cause: `GLConfiguratorViewModel.LoadDataAsync`'s
continuation after `await Task.WhenAll(tasks)` could resume on a ThreadPool thread
instead of the UI thread, because this add-in's HWND-reparented WPF host (unlike
FinalWorkingCode's `ElementHost`) doesn't reliably install a
`DispatcherSynchronizationContext`. Fixed by wrapping the whole post-fetch
collection-population block in `_dispatcher.InvokeAsync(...)`, matching the pattern
already used everywhere else in that class.

Also fixed (same investigation): `GLBalanceConfigurator.xaml.cs`'s
`ShowBusyOverlayAsync` now calls `ShowOverlay()` directly via
`Dispatcher.CheckAccess()` instead of always hopping through
`Dispatcher.InvokeAsync(..., Background)`, and `ReLoadConfigurator`'s lambda has a
defensive `BalanceParametersExpander.Dispatcher.CheckAccess()/Invoke` guard around
`IsExpanded = false`.

### 2.5 Reopen: values silently fail to populate (same cross-thread root cause, different call site)

User reported: first open populates every field correctly; close and reopen the
configurator and no fields populate - no visible error (no toast), but an exception was
in the logs. Confirmed from the live log:

```
System.InvalidOperationException: The calling thread cannot access this object
because a different thread owns it.
   at System.Windows.Threading.Dispatcher.VerifyAccess()
   at System.Windows.DependencyObject.SetValue(DependencyProperty dp, Object value)
   at GLConfiguratorViewModel.UpdateParameterSummary()
   at GLConfiguratorViewModel.Ledger_PropertyChanged(...)
   at GenericLedgerModel.OnPropertyChanged(String propertyName)
   at GenericLedgerModel.set_IsSelected(Boolean value)
   at GLConfiguratorViewModel.ApplyDefaultLedgerSelection()
   at GLConfiguratorViewModel.ApplyDefaultSelections()
```

Same root cause family as 2.4 (this add-in's HWND-reparented WPF host doesn't reliably
install a `DispatcherSynchronizationContext`, so `await` continuations can resume on a
ThreadPool thread) but a different, previously-unguarded call site:
`LoadConfiguratorAsync` calls `ApplyDefaultSelections()` directly (not wrapped in
`_dispatcher.InvokeAsync`) right after `await UpdateUIAsync()`. On reopen, that
resumption can land off the UI thread; `ApplyDefaultSelections -> 
ApplyDefaultLedgerSelection` sets `GenericLedgerModel.IsSelected = true`, which
synchronously fires `PropertyChanged -> Ledger_PropertyChanged -> 
UpdateParameterSummary()`, which does a `DependencyObject.SetValue` - throwing off the
UI thread.

Compounding it: `ApplyDefaultSelections`'s own `catch` only called
`ServiceLocator.Logger?.LogException(ex)` - logged, never surfaced to the user - so the
symptom looked like silent failure rather than a visible error. Because the exception
aborted the method partway through (right after the ledger selection), every field
after it in that method (Activity/BalanceType/Currency/CurrencyType/ActualFlag/Sign/
Zeroes/Factor) was left unset - this is why "nothing was populated," not just the
ledger.

**Fix**:
- Wrapped the call in `LoadConfiguratorAsync`:
  `await _dispatcher.InvokeAsync(() => ApplyDefaultSelections());` instead of a bare
  `ApplyDefaultSelections();` call - guarantees the whole synchronous chain (including
  `UpdateParameterSummary`'s `SetValue`) runs on the UI thread, matching the pattern
  used everywhere else in this class.
- Hardened the catch block: now also calls `ShowWarningAction?.Invoke(...)` (the same
  toast delegate used elsewhere in this ViewModel) so any future failure here is
  visible to the user instead of log-only.
- **Status**: implemented, not yet rebuilt/tested by the user.

---

## 3. Ribbon / login-state

- `RibbonController.SetControlLabel` was calling `GetProperty("Label")` via reflection,
  but AddinExpress `ADXRibbonButton`'s visible-text property is actually `"Caption"` -
  the reflection was silently no-op'ing every ribbon-caption update (e.g. selected cube
  name never appearing in `RibGetCube`) with no exception/log. Fixed to
  `GetProperty("Caption")`.
- `AddinEntry.Logout()` only cleared in-memory `AppState` (`SelectedCube`/
  `SelectedLedger`), not the ribbon UI. Added explicit `SetControlLabel("RibGetCube",
  "Selected Cube : Select cube")`, `ClearComboItems("Ribledger")`,
  `SetComboText("Ribledger", string.Empty)`, `ClearComboItems("RibSegS")` right after
  `AppState.Instance.Reset()`.
- Ribbon caption format standardized to `"Selected Cube : {name}"` /
  `"Selected Cube : Select cube"` in both `AddinEntry.SyncRibbonSelectionWithAppState`
  and `GLCubeDetails.xaml.cs`'s `UpdateRibbonForCube`.
- **Ribledger dropdown only showing one value**: `GLCubeDetails.xaml.cs`'s
  `ProcessCubeSelectionNew`/`ProcessCubeSelectionReload` called
  `await LoadCubeLedgers(cube, ...)` (which populates the full `Ribledger` item list via
  `SetComboItems`) *before* committing `AppState.Instance.SelectedCube`/`SelectedLedger`
  - even though the identical-looking ordering fix for `UpdateRibbonForCube`'s caption
  update (the "commit to AppState before touching the ribbon" comment already in this
  method) was already in place. `LoadCubeLedgers` marshals its `SetComboItems` call onto
  the dispatcher at `DispatcherPriority.Background` - low/preemptible - so if Excel's
  `WorkbookActivate` handler (`AddinEntry.SyncRibbonSelectionWithAppState`) fired
  mid-flight (e.g. from a focus change caused by the busy overlay), it would read the
  *old* `AppState.Instance.SelectedCube` and repopulate `Ribledger` from the old cube's
  (possibly single-ledger) list right after the new cube's full list had just been set.
  Fixed by moving the `AppState.Instance.SelectedCube = cube; AppState.Instance.SelectedLedger
  = ledger;` commit to before `LoadCubeLedgers` in both methods (it was already correctly
  placed before `UpdateRibbonForCube`, just not before `LoadCubeLedgers`).
  - **Re-verified** after a follow-up report worrying this might be a "we're only
    setting the caption, not actually filling the items" bug: it isn't.
    `RibbonController.SetComboItems` (`GLSense\RibbonController.cs`) genuinely rebuilds
    the AddinExpress control's real `Items` collection via reflection (`Clear()`, then
    constructs an `ADXRibbonItem` per string and `Add()`s it) - it's a completely
    separate method from `SetComboText` (which only sets the display string), and this
    reflection logic isn't Ribledger-specific (shared verbatim with `RibSegS`). Also
    re-confirmed `UpdateRibbonForCube` never touches `Ribledger` at all (only
    `RibGetCube`/`RibSegS`), and `AddinEntry.SyncRibbonSelectionWithAppState` (the
    `WorkbookActivate` handler that originally raced with this) reads
    `AppState.Instance.SelectedCube.Ledgers` - the same object the ordering fix above
    now guarantees is already the NEW cube by the time this could fire, so even a
    concurrent race would populate the correct, full ledger list. If this symptom is
    still observed after re-testing, it's almost certainly the deployment/rebuild trap
    at the bottom of this file (stale build), not a code issue - re-verify a clean
    rebuild + fresh Excel relaunch happened before assuming a new bug here.
  - **Cross-checked against FinalWorkingCode's reference implementation**
    (`BtnOK_Click`/`ProcessCubeSelectionNew`/`ProcessCubeSelectionReload`/
    `LoadCubeLedgers` in `FinalWorkingCode\GLSense\Views\GLCubeDetails.xaml.cs`), per a
    direct request to compare against it. Findings:
    - `LoadCubeLedgers` is structurally identical in both codebases, including the exact
      same `DispatcherPriority.Background` on the `Dispatcher.InvokeAsync` that populates
      the ledger list - so this isn't a priority-difference bug.
    - FinalWorkingCode commits `AppState.Instance.SelectedCube`/`SelectedLedger` only
      once, in `BtnOK_Click` itself, *after* `ProcessCubeSelectionNew`/`Reload` return
      (i.e. after `LoadCubeLedgers` already ran) - AIPowered has that exact same outer
      commit in `BtnOK_Click`'s `if (result.IsSuccess)` block. The fix above adds a
      second, *earlier* commit inside `ProcessCubeSelectionNew`/`Reload`, before
      `LoadCubeLedgers` runs - it's additive, not a deviation from the reference.
    - FinalWorkingCode has the identical `WorkbookActivate` -> `SyncRibbonSelectionWithAppState`
      mechanism (`AddinModule.cs`), also rebuilding `Ribledger.Items` from
      `AppState.Instance.SelectedCube.Ledgers` - so the same theoretical race exists
      there too. It likely hasn't manifested in FinalWorkingCode because its
      `LoadCubeLedgers` writes directly to the real `ADXRibbonComboBox` (`ribbon.Items.Add(...)`),
      while AIPowered's `SetComboItems` call has to cross an AppDomain via .NET Remoting
      first - that marshaling overhead widens the async race window, which is almost
      certainly why this symptom only ever showed up in AIPowered. Conclusion: the
      earlier-commit fix is correct and necessary for AIPowered specifically; no further
      change needed, and no change made to FinalWorkingCode (out of scope per this
      session's AIPowered-only instruction).
  - **Correction - user confirmed with screenshots this was still reproducing**: cube
    with 4 ledgers selected in AIPowered showed only the selected ledger's name as text,
    but clicking the dropdown arrow showed an EMPTY list (0 items) - not a race-condition
    symptom, a genuinely reachable bad state. Root cause found in
    `AddinEntry.SyncRibbonSelectionWithAppState()` (the `WorkbookActivate` handler, fires
    on every workbook/window activation, including - very plausibly - right after
    `GLCubeDetails.Close()` hands focus back to Excel): it called
    `ClearComboItems("Ribledger")` **unconditionally**, then only refilled via
    `SetComboItems` **conditionally** (`if (cube.Ledgers != null)`). Clear and refill
    were NOT atomic - any time the refill condition didn't hold (or `Ledgers` was an
    empty-but-non-null list, which the old `!= null` check didn't catch), Ribledger was
    left cleared with only `SetComboText` still setting the display text afterward -
    text shows a value, dropdown is empty. Same non-atomic pattern also existed for
    RibSegS right below it in the same method.
    - Fixed by making both atomic: check `cube.Ledgers?.Count ?? 0 > 0` up front: if
      there's data, do `SetComboItems` + `SetComboText` together; if not, log a warning
      and leave Ribledger/RibSegS exactly as they were instead of blanking them. Also
      added `LogDebug` of the ledger count in both `SyncRibbonSelectionWithAppState` and
      `GLCubeDetails.LoadCubeLedgers` so if this recurs, the logs pinpoint exactly which
      code path saw zero ledgers instead of requiring more guesswork.
    - Files: `GLSense.Addin.Core\AddinEntry.cs` (`SyncRibbonSelectionWithAppState`),
      `GLSense.Addin.Core\Views\GLCubeDetails.xaml.cs` (`LoadCubeLedgers` - log only, no
      behavior change there, it was already safe: throws before reaching the ribbon call
      if ledgers are missing).
    - **If this still reproduces after a clean rebuild + full Excel restart**, check the
      new debug logs first - `ledgerCount=0` logged from `SyncRibbonSelectionWithAppState`
      would mean `AppState.Instance.SelectedCube.Ledgers` is genuinely empty at that
      moment (a `CubeCache`/data-loading issue upstream, not a ribbon-population issue),
      which would need further investigation into how/when `CubeCache.AllCubes` gets its
      `Ledgers` populated per cube.
  - **Log-verified after a real rebuild + repro** (`GLSense_Logs_20-Jul-2026.log`,
    19:33:19-19:33:28): user selected cube "101 standard view imp" (4 ledgers) and the
    log confirms the fix above IS working end to end - `LoadCubeLedgers:
    cubeId=38141286, ledgerNames.Count=4` immediately followed by `RibbonController.
    SetComboItems: 'Ribledger' <- 4 item(s)`, no errors, and nothing subsequently
    cleared it before the dialog closed. `SyncRibbonSelectionWithAppState` never even
    fired in this session (no `WorkbookActivate` was raised) - so the earlier
    AppState-ordering/race theory wasn't actually exercised here, and the item
    population itself is confirmed correct at the .NET object level.
  - **New, separate symptom - user confirmed FinalWorkingCode does NOT have this, so
    it's an AIPowered-only regression, not a shared AddinExpress/Ribbon limitation**:
    whatever Ribledger shows gets cleared when switching Excel ribbon TABS (Home, Data,
    etc.) and back. Switching ribbon tabs raises no Excel COM event at all (confirmed no
    log line correlates with it), so nothing in our C# code is "reacting" to the tab
    switch - this has to be Windows Ribbon Framework re-querying the control's cached
    display state when its tab regains visibility. Since the log above proves the
    underlying `Ribledger.Items`/`Text` values ARE correct at the moment they're set,
    the most likely gap is that the blanket `_ribbon.Invalidate()` (called from
    `RibbonController.SetState`'s `InvalidateAll()`, fired right after population) is
    reliably refreshing `getEnabled`/`getText`-style state but not necessarily forcing a
    fresh `getItemCount`/`getItemLabel` pull for the dropdown's cached item list - some
    RibbonX hosts only re-pull a control's item list when THAT SPECIFIC control is
    invalidated, not on every whole-ribbon invalidate.
    - `RibbonController.Invalidate(string controlId)` (calls the AddinExpress control's
      own `.Invalidate()` via reflection) already existed but was **never called
      anywhere** in the codebase - only the blanket `InvalidateAll()` was ever used.
    - Fixed by calling `ServiceLocator.RibbonController?.Invalidate("Ribledger")`
      immediately after `SetComboItems`/`SetComboText("Ribledger", ...)` in both
      `GLCubeDetails.LoadCubeLedgers` and `AddinEntry.SyncRibbonSelectionWithAppState`,
      and the equivalent `Invalidate("RibSegS")` after `RibSegS`'s `SetComboItems` in
      `SyncRibbonSelectionWithAppState` and `GLCubeDetails.UpdateRibbonForCube` - forcing
      a per-control refresh right where the data was actually set, instead of relying
      solely on the later blanket invalidate.
    - This is a plausible, low-risk, additive fix, not a confirmed root cause - the
      tab-switch trigger itself couldn't be captured in a log (it raises no Excel event),
      so if it still reproduces after this + a clean rebuild, the next step is a fresh
      repro focused ONLY on switching tabs (nothing else) with a log capture, to see
      whether `Invalidate("Ribledger")` is even being reached by that point, or whether
      the real cause is something else entirely (e.g. AddinExpress-specific tab-
      visibility behavior needing a different hook).
    - **Verified with folder access + a real repro, and corrected**: gained direct
      Read/Grep access to the live deployment folder
      (`%LOCALAPPDATA%\ORBIT\Excel_Logs\GLSense_Logs_New\`) - confirmed both
      `GLSense.dll` (host, loaded straight from
      `AIPowered\GLSense\GLSense\bin\Debug\`, no separate deploy step - COM-registered
      directly via `RegisterForComInterop`) and `GLSense.Addin.Core.dll` (shadow-copied
      into `Versions\v11.1.0\`) were freshly rebuilt (same timestamp, same byte size as
      the project's own bin output) before this repro - ruling out the deployment trap
      for this particular test. Log again showed `LoadCubeLedgers:
      ledgerNames.Count=4` -> `SetComboItems: 'Ribledger' <- 4 item(s)` with zero
      errors - the .NET-side data is confirmed correct for the SECOND time across two
      separate sessions. User still saw literally no dropdown popup open for either
      Ribledger or RibSegS. Root cause of why the `Invalidate("Ribledger")` fix above
      had no effect: `RibbonController.Invalidate(string controlId)` was calling
      `ctrl.GetType().GetMethod("Invalidate")` - i.e. reflecting for an `Invalidate`
      method on the CONTROL object itself. That's the wrong target and unreliable
      (whatever `GetMethod` happens to resolve first isn't guaranteed to be the one
      that actually tells Excel's Ribbon engine to re-pull this control's cached
      item list) - no exception was thrown/logged, so it silently "succeeded" at
      calling *something* that did nothing useful.
    - **Real fix**: `RibbonController._ribbon` is `AddinExpress.MSO.IRibbonUI` - a
      faithful wrapper around Office's standard Ribbon extensibility `IRibbonUI` COM
      interface, which has a well-documented `InvalidateControl(string controlID)`
      member specifically for refreshing one control's cached Ribbon-side state
      (including its item list) without touching the rest of the ribbon - this is the
      correct, standard API for this, as opposed to guessing at a method on the
      control object. `RibbonController.Invalidate(string controlId)` now calls
      `_ribbon?.InvalidateControl(controlId)` instead of the old control-reflection
      approach. Existing call sites (`Invalidate("Ribledger")`/`Invalidate("RibSegS")`
      added in the previous round) are unchanged - only the implementation underneath
      them changed. Needs a fresh rebuild + repro to confirm this actually fixes the
      "no popup opens" symptom; not yet user-confirmed.
    - **`InvalidateControl` fix re-tested, still no visible change**: user rebuilt again
      (DLLs confirmed fresh, 20:08 timestamps), log again shows correct population
      (`ledgerNames.Count=4` -> `SetComboItems: 'Ribledger' <- 4 item(s)`, `RibSegS <- 5
      item(s)`, zero errors, `InvalidateControl` didn't throw) - but the dropdown
      popups still don't open for either Ribledger or RibSegS. Population is now
      confirmed correct across three separate sessions; the gap is entirely on the
      Excel-rendering side and neither invalidate approach tried so far has closed it.
    - **New diagnostic added per user's own suggestion**: RibbonX comboBox controls have
      no "dropdown opened" callback to hook (only `OnChange`, which fires on selection -
      never, if the popup won't open at all), so there's no event to attach a
      read-the-live-Items-back log to directly. Instead, wired a
      `DumpRibbonComboState()` method into the existing `RibDebug_OnClick` handler
      (`GLSense\AddinModule.cs`, host-side, direct field access - no reflection/
      remoting) that logs `Ribledger`/`RibSegS`'s live `Enabled`, `Visible`, `Text`,
      `Items.Count`, and every item's `Caption` at the exact moment Debug is
      clicked. Next repro: reproduce "dropdown won't open", then click the Debug
      ribbon button again (even if just toggling it back on/off) to capture a
      `[RibbonDiagnostic]` log line for both controls at that moment - this tells us
      definitively whether the live control still holds 4/5 items with
      Enabled/Visible=true at the moment the popup fails to open (a genuine Windows-
      Ribbon-Framework rendering mystery needing a different kind of fix entirely) or
      whether something has changed it by then (a code path we haven't found yet).
    - **First attempt produced nothing usable, and why**: user's first dump fired at the
      very start of the session (Debug turned ON before Login), so it just showed the
      expected pre-login empty state (Items.Count=0, Enabled=False - correct for that
      moment). The user then did the real repro (login, cube select, dialog close - 4/5
      items confirmed set again) and clicked Debug a second time to capture the
      post-repro dump - but that second click turned Debug OFF, and NOTHING was
      logged for it at all. Root cause: `RibDebug_OnClick` calls
      `OnRibbonAction("DebugLogsToggled", pressed)` FIRST, which flips `DebugMode` to
      false immediately; `Logger.LogDebug` (`GLSense.Shared\Logger.cs`) starts with
      `if (!DebugMode) return;`, so every `LogDebug` call made afterward in the same
      click - including the entire diagnostic dump - silently vanished. `LogWarn`/
      `LogError` have no such check. Fixed by switching `DumpRibbonComboState()`'s two
      log lines from `LogDebug` to `LogWarn`, so the dump always gets written
      regardless of which direction the Debug toggle is going.
    - **Next repro**: reproduce the bug, then click Debug once (either direction) -
      the `[RibbonDiagnostic]` lines will now show up in the log no matter what.
  - **ACTUAL ROOT CAUSE - found by the user directly stepping through
    `RibbonController.SetComboItems` in a debugger**, correcting a misdiagnosis that
    persisted across every round above: `captionProp` (`itemParamType.GetProperty
    ("Caption")`) was coming back **null**, so the method hit `if (captionProp == null)
    return;` and returned WITHOUT adding a single item to the real collection, every
    single time, in every session logged above.
    - Why the logs never caught this: `_logger?.LogDebug($"RibbonController.
      SetComboItems: '{controlName}' <- {items?.Count() ?? 0} item(s)")` runs at the
      very TOP of the method, before `itemsCollection`/`addMethod`/`itemParamType`/
      `captionProp` are even resolved - it only reports the size of the INPUT list
      (`ledgerNames`/segment names), never whether anything was actually written to the
      control. Every "SetComboItems: 'Ribledger' <- 4 item(s)" log line in every session
      this whole saga was read as "4 items were successfully set" - it actually only
      ever meant "4 items were passed in as the argument." This is why population kept
      looking "confirmed correct" from the logs while the live control was empty the
      entire time - a real gap in my own reasoning, not something the user missed.
    - Why `captionProp` was null: the method resolves which "Add" overload to use by
      filtering `itemsType.GetMethods()` for single-parameter methods named "Add", then
      picking whichever ISN'T `Add(object)` (to avoid the `IList.Add(object)` overload).
      That's insufficient disambiguation - the Items collection apparently also exposes
      an `Add(string)` convenience overload, which also isn't `Add(object)` and can tie
      with (or win over, depending on `GetMethods()`'s enumeration order) the real
      `Add(ADXRibbonItem)` overload. If `Add(string)` got picked, `itemParamType` became
      `System.String`, which has no `Caption` property at all - hence null, hence the
      silent early return, hence zero items ever actually reaching the control despite
      `SetComboItems` never throwing or logging an error.
    - **Fix**: rewrote the overload resolution to pick by capability instead of by
      exclusion - iterate every single-parameter `Add` overload and use the first one
      whose parameter type has a writable `Caption` property. That's unambiguous: only
      the real `ADXRibbonItem`-shaped overload qualifies, regardless of how many other
      `Add` overloads exist or what order reflection returns them in. Also added a
      second, genuine "actually populated" log line AFTER the real `Add` loop runs
      (reading the live collection's `Count` back), so a future log can distinguish
      "N items were passed in" from "N items are actually in the control" - closing the
      exact gap that caused the repeated misdiagnosis.
    - This is the real fix for the "shows 1 item / dropdown never opens / items log
      as 4 but nothing shows" symptom across this entire saga - not the AppState-commit
      ordering, not `InvalidateAll`/`InvalidateControl`, both of which were real,
      legitimate hardening but were never going to fix an Items collection that was
      never actually being written to in the first place. Needs a rebuild + repro to
      get final user confirmation, but this is a concrete, verified (by the user's own
      debugger session, not by log inference) bug with a direct fix.
    - **First attempt at this fix (capability-based: "does the candidate's parameter
      type have a writable Caption property") was ALSO wrong** - confirmed by the new
      error log actually firing: `SetComboItems: could not resolve an Add(x) overload
      with a writable Caption property for 'Ribledger' - no items were set.` Every
      candidate's `GetProperty("Caption")` came back null - meaning the real
      `Add(ADXRibbonItem)`-shaped overload's declared parameter type doesn't expose
      "Caption" via a direct `GetProperty` call the way expected (most likely the Add
      overload's parameter is typed as a base/interface type that doesn't itself
      declare `Caption` - only the concrete `ADXRibbonItem` does).
    - **Real fix**: stopped reflecting for the item type entirely. `RibbonController.cs`
      already has `using AddinExpress.MSO;` at the top (the "we can't reference
      AddinExpress types by name" premise in the original code's doc-comment was
      simply wrong for this file) - so `new ADXRibbonItem { Caption = text }` is
      constructed directly, strongly typed, zero ambiguity. Reflection is now used only
      to find which "Add" overload can ACCEPT an `ADXRibbonItem` - via
      `parameters[0].ParameterType.IsAssignableFrom(typeof(ADXRibbonItem))`, which
      correctly matches whether the parameter type is `ADXRibbonItem` itself or any
      base/interface type of it (unlike checking for a property by name, which only
      works if that exact type declares it directly). This is the third and (hopefully)
      final iteration of this specific bug - not yet rebuilt/retested.
    - **CONFIRMED FIXED - user-verified via the RibbonDiagnostic dump, both symptoms at
      once**: two dumps taken 12 seconds apart (before/after switching Excel ribbon
      tabs) both show `Ribledger: Text='IAS Reporting Vision Ops', Items.Count=4,
      Items=[IAS Reporting Vision Ops, Vision Belgium, Vision Operations (USA), Vision
      UK]` - identical in both. Dropdown popups now show their items, AND the
      tab-switch-clears-text symptom is gone.
    - **Why one fix closed both symptoms**: they were never two separate bugs. Windows
      Ribbon Framework re-validates a comboBox's displayed text against its Items list
      whenever it re-renders the control (e.g. on tab-visibility change) - with Items
      genuinely empty (the `Add`-overload resolution bug), there was nothing for the
      displayed text to match against, so any re-render blanked it. Once Items are
      actually populated, the match succeeds and the text persists correctly across
      tab switches with no other change needed.
    - **STATUS: RESOLVED.** The AppState-commit-ordering fix, `InvalidateAll`, and the
      later `InvalidateControl` calls earlier in this section were all real, reasonable
      hardening at the time, but none of them were the actual fix - this
      `SetComboItems` Add-overload bug (found by the user directly stepping through
      `RibbonController.cs` in a debugger) was the sole root cause of the entire
      "Ribledger/RibSegS dropdown empty / no popup / text clears on tab switch" saga.
      Left the earlier hardening in place (harmless, no evidence it caused any
      problem) rather than churning further without cause.

- **Ribledger ribbon dropdown font/rendering looked worse than FinalWorkingCode's**: the
  user confirmed (via screenshots) that FinalWorkingCode's item population/selection
  behavior for the Ledger ribbon combo is exactly what's expected (populates all N
  ledgers for the selected cube, pre-selects the chosen one) and that the AppState/
  `SetComboItems` fix above already reproduces that correctly - but the combo's dropdown
  list font/visual polish was noticeably worse in AIPowered. Compared
  `Ribledger`/`RibSegS`'s `ADXRibbonComboBox` designer declarations between
  `FinalWorkingCode\GLSense\AddinModule.Designer.cs` and
  `AIPowered\GLSense\GLSense\AddinModule.Designer.cs` - identical in both (same
  `SizeString`, no explicit `Font` set on either). The real difference:
  `FinalWorkingCode\GLSense\GLSense.csproj` wires
  `<ApplicationManifest>GLSense.app.manifest</ApplicationManifest>` (that manifest
  declares a `Microsoft.Windows.Common-Controls` v6.0.0.0 dependency + `dpiAware=true`);
  AIPowered's `GLSense.csproj` had no `ApplicationManifest` at all and no manifest file
  existed in the host project. Without the ComCtl6 dependency, native ribbon/owner-drawn
  combo popups fall back to unthemed classic rendering (smaller default font, flatter
  look) - fixed by adding `AIPowered\GLSense\GLSense\GLSense.app.manifest` (identical
  content to FinalWorkingCode's) and the matching `<ApplicationManifest>` property in
  `GLSense.csproj`. Requires a full rebuild + Excel restart to take effect (manifest is
  embedded as a native resource at build time).

- **Logging hardening pass, directly motivated by how long the Ribledger saga above
  took to pin down**: every reflection-based method in `GLSense\RibbonController.cs`
  used to silently no-op on failure - a missing control, a missing/non-writable
  property, or (the actual root cause of the whole saga) a reflection resolution that
  quietly picked the wrong thing - with zero trace in the log. All of that only showed
  up because the user had source access and a debugger; at a client site, with neither,
  this class of bug would be unfindable. Added `LogWarn` (not `LogDebug` - **always**
  written to the log file regardless of whether Debug mode is toggled on) at every
  point where one of these methods used to fail silently:
  - `GetRibbonControl` (the single choke point every other method below goes through):
    warns once when a control name can't be resolved at all.
  - `SetControlEnabled`/`SetControlVisible`/`SetControlPressed`/`SetControlLabel`: warn
    when the expected property (`Enabled`/`Visible`/`Pressed`+`Checked`/`Caption`)
    isn't found or isn't writable.
  - `SetComboItems`: warns if the `Items` property can't be read, AND (this is the
    important one) does a **self-verifying expected-vs-actual count check** after
    populating - reads the live collection's `Count` back and warns if it doesn't match
    the input list's size, instead of just logging "N items were passed in" and
    assuming that means they were set (exactly the misleading signal that dragged out
    the diagnosis this time).
  - `SetComboText`: warns if `Text` isn't writable, AND reads the value back
    immediately after setting it, warning on any mismatch - catches the control
    silently rejecting/altering a value right where it happens.
  - `ClearComboItems`: warns if `Items` can't be read.
  - Deliberately left `LogDebug` status lines (e.g. "actually populated with N item(s)")
    as debug-only on the success path, so normal operation at a client site doesn't get
    noisy - only genuine anomalies are always-on.
  - Goal: if anything in this family of bugs recurs at a client site with no source
    access, the log alone should point at the exact failing control and property
    instead of requiring a live debugging session to find, as happened here.

## 4. Visual/theme consistency

- **FontAwesome migration**: replaced WPF-UI's `ui:SymbolIcon`/`Symbol=` usage
  project-wide with `MahApps.Metro.IconPacks.FontAwesome`
  (`iconPacks:PackIconFontAwesome`/`Kind=`), since it was already a proven dependency
  (used by FinalWorkingCode) and avoided a class of icon-rendering issues. Every
  `Kind=`/`IconSymbol=` value used was verified to actually exist in the installed DLL.
  Touches `Themes/GlobalStyles.xaml`, `Themes/Generic.xaml`, `Views/BaseWindow.cs`
  (`IconSymbol` default), and ~22 window `.xaml` files.
- **CheckBox `Storyboard.Seek` warning**: WPF's default CheckBox template's
  VisualStateManager/Storyboard-driven "CheckStates" transitions caused a
  `Storyboard.Seek "never applied to this object"` warning on bound CheckBoxes. Fixed
  via a shared `SafeCheckBoxTemplate` (plain property-`Trigger`-based, no VSM/Storyboard)
  in `Themes/GlobalStyles.xaml`, applied through `ModernCheckBox`/`CompactCheckBox` and
  a new implicit (`x:Key`-less) `CheckBox` style so it covers every unstyled CheckBox
  too.
- **Button hover chrome**: WPF's default Button chrome layers its own theme
  hover/pressed overlay on top of a programmatically-toggled `Background`, washing out
  manually-computed hover colors (GLMessageWindow's OK button rendered blue at rest,
  near-transparent on hover - the opposite of the correctly-behaving Close button).
  Fixed via a shared `PlainButtonTemplate` (plain `Border` bound to
  `TemplateBinding Background`, no chrome), applied in `GLMessageWindow.xaml.cs`'s
  `AddDialogButton`.
- **Field-label color standardization**: every field-prompt label is now
  `PrimaryBrush` (blue) instead of a mix of blue (`HeaderTextBlock`/`LabelTextStyle`)
  and near-black (`TextPrimaryBrush`, used by plain `<Label>`/`ConfigLabelStyle`).
  Touched `GlobalStyles.xaml`'s `LabelTextStyle`, `GLBalanceConfigurator.xaml`'s local
  `ConfigLabelStyle`, and per-instance `Foreground=` overrides across ~10 window files.
- `BaseWindow.IconSymbol` default changed from `"Key24"` (WPF-UI naming, no longer
  valid) to `"KeySolid"` (FontAwesome naming).
- **`SuggestAppendComboBox` font size**: this custom control's own `Style`
  (`Themes\Generic.xaml`, `Style TargetType="{x:Type ctrls:SuggestAppendComboBox}"`)
  never set `FontSize` anywhere - not on the style itself, not on `PART_TextBox`, not
  on the dropdown's `ListBoxItem` container style - so every window's combo box AND
  its popup item list rendered at whatever `FontSize` happened to be ambiently
  inherited, inconsistent across windows and larger than intended. Added
  `<Setter Property="FontSize" Value="12"/>` to the control-level `Style` (12 matches
  this codebase's existing "compact control" convention, e.g. `ModernButton` in
  `GlobalStyles.xaml` - a size step down from the `13` used for primary input text
  like `ModernTextBox`/labels). Being inherited, this one change flows into both the
  editable text box and (via the `Popup`'s logical-tree inheritance) the dropdown
  `ListBox`/`ListBoxItem`s, fixing all ~16 windows that use this control without
  touching any of them individually.
  - **Correction**: that "flows into the dropdown via the Popup's logical-tree
    inheritance" claim was wrong. WPF `Popup` content is a separate visual tree root
    and does NOT participate in property-value inheritance from its logical parent -
    so the control-level `FontSize="12"` Setter was reaching `PART_TextBox` (inherits
    normally, same template) but NOT `PART_ListBox` inside `PART_Popup`, which kept
    rendering at the ambient/system default. User caught this directly: "font size is
    set only for the TextBox... the popup ListBox... should match." Fixed by adding
    `FontSize="{TemplateBinding FontSize}"` directly on `PART_ListBox` in
    `Themes\Generic.xaml` - `TemplateBinding` reads straight from the templated
    parent regardless of Popup boundaries, so this bypasses the broken inheritance
    chain. `ListBoxItem`s then inherit correctly from their own immediate parent
    (`PART_ListBox`), which is now set right, so no separate fix needed on the
    `ListBoxItem` style. Not yet rebuilt/retested.

## 5. Other BaseWindow fixes

- `FitToAvailableWorkArea()` used to unconditionally overwrite
  `this.MaxWidth`/`MaxHeight` with the screen work-area size, stomping a window's own
  tighter XAML-declared `MaxWidth`/`MaxHeight` (e.g. GLCubeDetails expanding way beyond
  the screen when a value was selected). Fixed to `Math.Min(this.MaxWidth,
  availableWidth)` / `Math.Min(this.MaxHeight, availableHeight)`.
- Escape-to-close wired for every `BaseWindow`-derived dialog (opt-out via
  `EnableEscapeToClose`, used by `GLWaitWindow` since Cancel should be the only way out)
  - bound on bubbling `KeyDown` (not `PreviewKeyDown`) and gated on `!e.Handled` so a
    DataGridCell/ComboBox that already consumed Escape for its own purpose isn't
    double-handled.

## 6. Structural additions

- `GLSegmentRef` ported from FinalWorkingCode to AIPowered.
- `GLSegmentManager` built as a master-detail redesign of `GLSegmentRef`.
- `GLServerConfiguration`'s status/toast UX reworked (AIPowered only).

## 6.1 Sizing/collapse parity pass across 15 other windows

User asked to bring the same "FinalWorkingCode always renders perfectly" sizing/scroll
behavior established on GLSegmentValues to a batch of other windows: AttachmentsDialog,
GLAbout, GLDailyRates, GLDrilldownCustomization, GLGetPeriod(+ByDate/ByYear/Details/
StartEnd), GLJobsMonitor, GLLOVs, GLRollerGroups, GLSegmentDiscovery,
GLSegmentFunctions, GLUserConfig. Per-file outcome:

- **GLDailyRates, GLGetPeriod, GLGetPeriodByDate, GLGetPeriodByYear,
  GLGetPeriodDetails, GLGetPeriodStartEnd, GLSegmentDiscovery, GLSegmentFunctions**: no
  changes needed - these are the "8 static windows" already fixed in an earlier pass
  (`SizeToContent="Width"` + fixed Min/MaxHeight + Auto-row-holding-a-ScrollViewer
  pattern), confirmed still in place.
- **GLAbout**: brought fully in line with FinalWorkingCode - added the footer's own
  Close button (previously only the title-bar Close existed) and aligned the instances
  DataGrid's `MinHeight` to FinalWorkingCode's value.
- **GLRollerGroups**: wrapped the Segment/Search fields section in a `ScrollViewer`
  (`VerticalScrollBarVisibility="Auto"`) so those fields stay reachable instead of
  collapsing when the window can't fully fit on screen.
- **GLUserConfig**: wrapped the whole tab-control content area in a `ScrollViewer`,
  matching FinalWorkingCode, for the same DPI/resolution reachability reason.
- **AttachmentsDialog**: no changes needed - already uses a deliberate
  `ScrollViewer MinHeight="220"` pattern from an earlier fix pass for its
  variable-length attachment list; reasoning matches the current pattern exactly.
- **GLDrilldownCustomization**: no changes needed - this window is just a full-bleed
  WebView2 host with fixed, narrow Min/Max bounds; no field rows or DataGrids that can
  collapse.
- **GLJobsMonitor**: added `MinHeight="300"` to the Jobs DataGrid's Border (`Grid.Row="2"`,
  a `"*"` row) - same collapse-during-SizeToContent-measurement risk as
  GLSegmentValues' old Dual DataGrids row, now guarded the same way.
- **GLLOVs**: added `MinHeight="250"` to the LOVs DataGrid's Border (`Grid.Row="1"`,
  a `"*"` row) for the identical reason.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 6.2 GLLOVs: missing Comments watermark

User screenshot showed the Comments `TextBox` completely blank when empty - no hint
text at all, unlike FinalWorkingCode which shows italic placeholder text explaining
what the field does and what happens if it's left blank. AIPowered's `TxtComments` was
just plain `Style="{StaticResource ModernTextBox}"` with no watermark mechanism (plain
`TextBox` has no built-in placeholder support). Ported FinalWorkingCode's
`WatermarkTextBox` style (window-scoped resource in `GLLOVs.xaml`, `BasedOn`
`ModernTextBox`) - it overlays a `TextBlock` in the `ControlTemplate` next to
`PART_ContentHost`, toggled visible via triggers on `Text=""`/`Text={x:Null}`/
`IsFocused`. Applied it to `TxtComments` in place of `ModernTextBox`.
- **Status**: implemented, not yet rebuilt/tested by the user.

## 7. GLSegmentValues.xaml (Segment Values Configurator) layout fixes

User supplied a screenshot with color-coded annotations; cross-checked against
FinalWorkingCode's `Views/GLSegmentValues.xaml` for each fix.

- **Left DataGrid unwanted horizontal scrollbar**: `Description` column was
  `Width="Auto"`, which sizes to longest content and forces horizontal scroll once
  content is wider than the grid. Changed to `Width="*"` so Description absorbs all
  remaining space instead (matches FinalWorkingCode). Also widened `Is-Summary` column
  `90->100` and `Value` column `100->90` so both display fully without truncation.
  Added `ToolTip` Setters (bound to `DisplaySegmentValue` / `Description`) on the
  `ElementStyle` of both columns so hovering a cell shows that row's full value -
  FinalWorkingCode already does this per-cell hover tooltip.
- **Paging footer cramped / oversized**: reduced footer `TextBlock` font size from the
  inherited `HeaderTextBlock` 13px down to an explicit `FontSize="11"` (2px down, as
  requested). Added `iconPacks:PackIconFontAwesome` icons (`FileLinesSolid` before "Per
  Page:", `DatabaseSolid` before "Total:") matching FinalWorkingCode. Wrapped "Page X of
  Y" in a bordered/padded box (`BackgroundBrush`, `CornerRadius="4"`, `Padding="8,4"`).
  Increased margins between footer groups so elements aren't crowded on top of each
  other or spaced too far apart.
- **Cell Reference control (`excelRefEdit`) nudge**: added `Margin="2,0,0,0"` to shift
  it 2px right per the annotation.
- **SizeToContent / high-DPI scrollability**: FinalWorkingCode's version of this window
  uses `SizeToContent="Manual"` with fixed `Width`/`Height`/Min/Max - it never needed
  any of AIPowered's `BaseWindow` resettle machinery (those hooks are gated on
  `SizeToContent != Manual`, so they simply don't run for Manual windows). Switched
  AIPowered's `GLSegmentValues` from `SizeToContent="WidthAndHeight"` to `Manual` with
  an explicit starting `Width="740" Height="700"` (within the existing Min/Max bounds).
  Additionally wrapped the whole "Middle Content" `Grid.Row="1"` section in
  `<ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled"
  CanContentScroll="False">`, and added `MaxHeight="450"` to the Dual DataGrids border -
  this is FinalWorkingCode's exact pattern, so that content otherwise clipped at 150%+
  DPI scaling or lower screen resolutions becomes reachable via scrolling instead of
  hidden off-window.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 7.0b User-supplied screenshots exposed 3 real regressions - see 1.4f, 7.1b, and section 3.x below

The user copied rendered PNG screenshots of several windows into the logs folder for
direct visual comparison. These exposed genuine bugs that code review alone had missed:
the "8 static windows" dead-gap regression (now section **1.4f**), GLSegmentValues'
Is-Summary column vanishing (below, folded into 7.1b), and GLLOVs' missing Comments
watermark (section **3.6**). Screenshots-in-a-shared-folder turned out to be a very
effective way to catch layout bugs that are easy to reason past when just reading XAML.

### 7.1 Follow-up round: Is-Summary header clipping + unlabeled page-range

- **Is-Summary header text clipped**: root cause was that AIPowered's
  `DataGridColumnHeader` style had no custom `Template`, so it fell back to the default
  WPF header template, which reserves extra internal space for the sort-arrow glyph
  even when the column isn't sorted - clipping "Is-Summary" at `Width="100"`.
  FinalWorkingCode's header style defines a custom `ControlTemplate` that puts the sort
  arrow in its own `Auto` column so the `ContentPresenter` gets the full remaining
  width. Ported that exact template to both `dgLeft`'s and `dgRight`'s
  `ColumnHeaderStyle` in AIPowered.
- **"1 - 24" page-range text meaningless without context**: `PageRangeText` (bound at
  the bottom-left of the paging footer) was a bare `"{start} - {end}"` string with no
  label, so it wasn't obvious what it represented. Added a "Showing:" label before it
  and a tooltip ("Record range currently displayed in the left grid"). Nudged the
  "Total:" group's left margin `24->32` to keep both groups from crowding each other
  now that "Showing:" adds width.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 7.1b Is-Summary column vanishing entirely (not just clipped) - `DataGridColumnFillHelper` never re-runs after data loads

A user screenshot after the 7.1 fix still showed the left grid with only "Value" and
"Description" visible - no "Is-Summary" header text, no checkboxes, just blank white
space where the column should be (not merely truncated text this time - the whole
column was effectively gone from the visible area).

Root cause: `GLSegmentValues.xaml.cs`'s constructor wires
`DataGridColumnFillHelper.EnableFillColumn(dgLeft, dgLeft.Columns[1])` (Description is
the designated "fill" column - see `Utilities/DataGridColumnFillHelper.cs`), which only
hooks the DataGrid's own `Loaded` and `SizeChanged` events to (re)compute Description's
width as `grid.ActualWidth - (every other visible column's ActualWidth) - scrollbar
allowance`. `Loaded` fires once, early - typically before the user has selected a
segment/hierarchy and before `PagedSegmentValues` has any real rows. Populating
`PagedSegmentValues` later (after the user picks a segment) changes row content but
does **not** raise the grid's own `SizeChanged` event, so the fill column's width, once
computed against that initial near-empty state, never gets recalculated for the real
data - it can end up computed too wide, pushing the fixed-width `Is-Summary` column
(third/rightmost column in `dgLeft`) out past the grid's visible/clipped viewport
entirely. The helper's own doc comment explicitly calls out this exact scenario
("Safe to call manually after code populates or replaces a grid's ItemsSource at
runtime") - that follow-up call was simply never added when `GLSegmentValues` was
built.

**Fix**: `SegmentSelectorViewModel`'s `DataLoadedAction` callback (already wired in the
constructor to fire `ForceSizeToContentResettle()`/`PumpDispatcherFrame()` once real
data has loaded - see CLAUDE.md 1.4b) now also calls
`DataGridColumnFillHelper.Refresh(dgLeft, dgLeft.Columns[1])` and
`DataGridColumnFillHelper.Refresh(dgRight, dgRight.Columns[2])` first, so the fill
column width is recomputed against the real, final data instead of the stale
near-empty-grid measurement. Also added `ScrollViewer.HorizontalScrollBarVisibility="Auto"`
explicitly to `dgLeft` as a defensive fallback, so if this class of bug recurs for any
other reason the overflow content becomes reachable via scrollbar instead of silently
vanishing.
- **Status**: implemented, not yet rebuilt/tested by the user.

## 8. Second round of user-tested screenshot feedback (post section 7)

### 8.1 GLSegmentValues: Is-Summary STILL broken after 7.1b - real fix was to stop using DataGridColumnFillHelper here at all

7.1b's "call Refresh again in DataLoadedAction" patch was not enough - user reported the
column now shows at ~40% width on open and vanishes/shifts right after scrolling. The
actual insight: `DataGridColumnFillHelper` exists specifically to work around
`DataGridColumn Width="*"` reporting a huge desired width when measured with an
**infinite available width** - which only happens for `SizeToContent="WidthAndHeight"`
windows. `GLSegmentValues` is `SizeToContent="Manual"` with a fixed, explicit `Width`
(see section 7's SizeToContent fix) - it is **never** measured with infinite available
width, so the bug this helper works around cannot occur here in the first place. Using
the helper anyway introduced a *different*, timing-fragile bug (one-shot
Loaded/SizeChanged-driven width calculation going stale relative to virtualized/
scrollbar-affected real layout).

**Fix**: removed `DataGridColumnFillHelper.EnableFillColumn`/`.Refresh` entirely for
`dgLeft`/`dgRight` in `GLSegmentValues.xaml.cs`; changed `dgRight`'s "Segment" column
from `Width="Auto"` to native `Width="*"` (Description on `dgLeft` was already `"*"`).
Native WPF star-width columns now handle this correctly and robustly across scroll/
resize/data-reload, since the window's own width is fixed from the very first measure
pass. Also added `ScrollViewer.HorizontalScrollBarVisibility="Auto"` to `dgLeft` as a
defensive fallback.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 8.2 GLRollerGroups / GLLOVs: perfect when empty, grow too tall once populated

Both size correctly with no data but sprawl downward once their DataGrid has real rows
- risky on smaller/lower-resolution screens. Added a `MaxHeight` cap to each window's
DataGrid-hosting `Border` (matching `GLSegmentValues`' Dual DataGrids `MaxHeight="450"`
pattern already established in section 7): `GLRollerGroups.xaml` -> `MaxHeight="450"`,
`GLLOVs.xaml` -> `MaxHeight="400"` (kept its existing `MinHeight="250"`). The DataGrid's
own internal `ScrollViewer.VerticalScrollBarVisibility="Auto"` takes over once content
exceeds the cap, instead of the whole window growing unbounded.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 8.3 GLSegmentFunctions: window sized for the Next/Previous layout regardless of which function is open

User: opening this window for any function OTHER than Next/Previous Segment leaves a
gap before the footer, as if it were sized for the Next/Previous case. Root cause:
`NEXTSEGMENT`/`PREVIOUSSEGMENT` are the only two function types that leave
`ParentChildSection` visible (every other function type - `ENABLEDFLAG`, `SUMMARYFLAG`,
`DESCRIPTION`, `DFF` - collapses it in the constructor's `switch`), so those two show
one more row-border than all the others. The window's `MinHeight="440"` had been
calibrated to comfortably fit that *tallest* (Next/Previous) case - which is exactly
backwards for a `MinHeight`: it become a **floor** that the shorter, far more common
"other options" content can't shrink below, leaving dead space before the footer.
FinalWorkingCode's equivalent window uses `MinHeight="375"` - tuned to the *shortest*
content case instead, letting `SizeToContent` (there, `"Height"`; here,
`"WidthAndHeight"`) grow up to `MaxHeight` for the taller case naturally in both
directions.

**Fix**: lowered `MinHeight` from `440` to `375` (matching FinalWorkingCode exactly);
`MaxHeight="520"` and width bounds left unchanged.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 8.4 Period functions family (GLGetPeriod/ByDate/ByYear/Details/StartEnd) confirmed perfect

No action needed - explicitly confirmed correct by the user after the section 1.4f
revert. Noted here so this doesn't get re-touched without a new, specific report.

### 8.5 DatePicker calendar icon too small/barely visible (GLGetPeriodByDate, GLDailyRates, GLBalanceConfigurator)

Neither codebase has a shared `DatePicker` style - all 3 windows only ever overrode
`DatePickerTextBox`'s template (replacing its internal chrome with a plain `TextBox`),
leaving the separate calendar toggle **button** to WPF's stock Aero2/Fluent-theme
template, which draws a small vector glyph that's hard to see against this app's other,
consistently larger `iconPacks` glyphs used everywhere else in the UI.

**Fix**: added a new shared `ModernDatePicker` style/`ControlTemplate` to
`Themes/GlobalStyles.xaml` - a bordered `Grid` with an explicit `PART_TextBox`
(`DatePickerTextBox`) column and a dedicated 30px `PART_Button` column showing
`iconPacks:PackIconFontAwesome Kind="CalendarDaysSolid"` at a fixed, clearly visible
16x16 size (the same icon already used for this app's period/date windows elsewhere).
`PART_Popup` is left bare - `DatePicker` itself creates and assigns the `Calendar` into
it at runtime, no `Calendar` element needs to be declared. Applied
`Style="{StaticResource ModernDatePicker}"` to `dtpDate` in `GLGetPeriodByDate.xaml`/
`GLDailyRates.xaml` and to `dtpStartDate`/`dtpEndDate` in `GLBalanceConfigurator.xaml`,
removing the now-redundant local `BorderThickness`/`BorderBrush`/`Background` on each
(the shared style's `Border` supplies those). Each window's existing per-window
`DatePickerTextBox` override (which customizes the inner text/binding) is untouched and
still applies, since it targets the `DatePickerTextBox` *type*, which is still present
as `PART_TextBox` inside the new outer template.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 8.6 GLAbout: missing company logo

`Views/GLAbout.xaml.cs`'s own header comment had documented "no Images folder exists in
GLSense.Addin.Core" as the reason the logo was replaced with a generic icon badge back
when this window was first ported - but the actual `orbit_logo.png` asset does exist in
FinalWorkingCode (`GLSense\Images\orbit_logo.png`), it just was never copied over.

**Fix**: copied the real `orbit_logo.png` into
`GLSense.Addin.Core\Images\orbit_logo.png`, added a `<Resource Include="Images\orbit_logo.png" />`
item to `GLSense.Addin.Core.csproj` so it's embedded, and changed `GLAbout.xaml`'s
product-badge `Border` from a `PackIconFontAwesome` placeholder to
`<Image Source="/GLSense.Addin.Core;component/Images/orbit_logo.png" Stretch="Uniform"/>`,
matching FinalWorkingCode's `Border Width="200" Height="100"` + `Image` structure.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 8.7 GLBalanceConfigurator: Start/End Date rows not displaying properly

Beyond the shared calendar-icon fix (8.5, applied here too), this window's own
`DatePickerTextBox` override was missing `VerticalAlignment`/`VerticalContentAlignment`/
`Padding` on its inner `TextBox` (present on the GLGetPeriodByDate/GLDailyRates
equivalents but not here) - at this window's compact `Height="28"` (vs the 32px used
elsewhere), the date text likely sat top-aligned/cramped instead of vertically centered.
Added `VerticalAlignment="Stretch"`, `VerticalContentAlignment="Center"`, and
`Padding="4,0,0,0"` to both `dtpStartDate`'s and `dtpEndDate`'s inner `TextBox`, and
changed `BorderBrush="White"` to `BorderThickness="0" Background="Transparent"` since
the new shared `ModernDatePicker` style's own outer `Border` now supplies the visible
border/background - the old inner white border was redundant.
- **Status**: implemented, not yet rebuilt/tested by the user.

---

## 9. Third round of user-tested screenshot feedback (post section 8)

User confirmed almost all UI issues from section 8 were fixed, and reported 2 remaining items with fresh screenshots.

### 9.1 DatePicker inner textbox border still visible (GLDailyRates, GLGetPeriodByDate)

`Logs/GLDailyRates.png` showed a red-circled small bordered box around the "Currency
Date :" field's text area, distinct from `ModernDatePicker`'s own outer border (added in
8.5). Root cause: when 8.5's shared `ModernDatePicker` style was added, only
`GLBalanceConfigurator.xaml`'s per-window `DatePickerTextBox` override was updated to
drop its own border (see 8.7) - `GLDailyRates.xaml` and `GLGetPeriodByDate.xaml` still had
their original `BorderThickness="1" BorderBrush="{StaticResource SoftControlBorderBrush}"
Background="White"` on the inner `PART_TextBox`, which now rendered as a nested "double
border" once the new outer control border was added around the whole DatePicker.

**Fix**: changed both files' inner `PART_TextBox` to `BorderThickness="0"
Background="Transparent"`, matching the GLBalanceConfigurator pattern from 8.7, so only
`ModernDatePicker`'s outer border is visible.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 9.2 GLSegmentValues: scrolling the grid also scrolled away the Segment/Search rows

User: "we are placing windows contents inside the scroll viewer hence when i scrolled the
segments and next row items are also scrolled up and not visible bring the top 2 rows out
the scroll viewer. So scroll viewer should be only for the DGV's row."

Section 7's original layout wrapped the entire Middle Content (Segment & Hierarchy row +
Search row + Dual DataGrids row) in one outer `ScrollViewer`, matching FinalWorkingCode's
literal structure. That meant scrolling the DataGrid content also scrolled the
Segment/Hierarchy pickers and Search box out of view, since they were siblings inside the
same scrollable area.

**Fix**: removed the outer `ScrollViewer` entirely from `GLSegmentValues.xaml`. The
Segment & Hierarchy Border and Search Border are now direct, non-scrolling children of the
outer `Grid Grid.Row="1"` (their own `Auto` rows), and the Dual DataGrids Border (the "DGV's
row") is the only vertically-growing (`*`) row. It doesn't need its own outer ScrollViewer
either - it already has a `MaxHeight="450"` cap plus each DataGrid's own internal
`ScrollViewer.VerticalScrollBarVisibility="Auto"`, so the grids scroll internally while the
selector/search rows above stay fixed and always visible.
- **Status**: implemented, not yet rebuilt/tested by the user.

---

## 10. GLLOVs: comments-clear resize glitch + Items Count tooltip

### 10.1 Window width jumped the instant comments text was cleared

User: "When the window is launched it is resized perfectly. When i try to enter comments
by clearing then it is immediately resizing its width based on comments text."

Root cause: `GLLOVs.xaml` is `SizeToContent="WidthAndHeight"`, and (per section 1's
"infinite-measure" root cause) WPF re-measures Width using `PositiveInfinity` every time
content invalidates layout - not just once at startup. The `WatermarkTextBox` style's
`WatermarkText` TextBlock (added earlier to show placeholder guidance in the Comments box)
toggles from `Collapsed` to `Visible` the moment the user clears the text. That TextBlock
has `TextWrapping="Wrap"` but no width constraint, so on the infinite-width measure pass it
reported its full unwrapped single-line desired width (the whole sentence on one line),
briefly ballooning the window width toward `MaxWidth` right as the user cleared the field.

**Fix**: added `MaxWidth="480"` to the `WatermarkText` TextBlock in the `WatermarkTextBox`
style's `ControlTemplate` (`GLLOVs.xaml`). A hard `MaxWidth` forces wrapping/a stable
desired size regardless of available measure space, so showing/hiding the watermark no
longer changes the window's width.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 10.2 Items Count column had no tooltip

User: DataGrid has "Available LOVs" and "Items Count" columns; the first has a tooltip,
the second didn't - it should say how many items are available for that row's LOV.

**Fix**: added a `ToolTip` to the "Items Count" column's `ElementStyle`, using a
`MultiBinding` with `StringFormat="{}{0} item(s) available for '{1}'"` over `ItemsCount`
and `Name`, matching the existing tooltip pattern already used on the "Available LOVs"
column.
- **Status**: implemented, not yet rebuilt/tested by the user.

---

## 11. AddinModule.CountFormulaCells logging a normal condition as an exception

Log excerpt:
```
Context: AddinModule.CountFormulaCells
Type: System.Runtime.InteropServices.COMException
Message: No cells were found.
   at ... Microsoft.Office.Interop.Excel.Range.SpecialCells(XlCellType Type, Object Value)
   at GLSense.AddinModule.CountFormulaCells(Worksheet sheet)
```

Excel's `Range.SpecialCells(xlCellTypeFormulas)` throws `COMException` with HRESULT
`0x800A03EC` and message "No cells were found" whenever the target range has zero cells of
the requested type - e.g. a worksheet with no formulas anywhere. This is normal, expected
behavior from that Excel API, not an actual error condition (`CommonFunctions.cs` already
handles the identical case correctly in three other places -
`BalanceFormulaExists`/`GetFormulaCellsWithinArea`/`TryGetFormulaCells` - all specifically
catch `COMException` there and treat it as "no formulas found"). `AddinModule.cs`'s
`CountFormulaCells` was the one place still catching `Exception` generically and routing
every occurrence through `Logger.LogException`, so the exception log filled up with a
"failure" entry every time a user opened/switched to a sheet with no formulas at all.

**Fix**: added a dedicated `catch (COMException ex) when ((uint)ex.ErrorCode ==
0x800A03EC)` before the generic `catch (Exception ex)` in `AddinModule.cs`'s
`CountFormulaCells`, returning `0` silently for that specific, expected HRESULT while still
logging any other, genuinely unexpected exception.
- **Status**: implemented, not yet rebuilt/tested by the user.

---

## 12. New feature: GLSense_GetAccountType (completed in FinalWorkingCode, then ported to AIPowered)

User was mid-way through adding a brand-new Excel UDF, `GLSense_GetAccountType`, to
FinalWorkingCode: request/URL construction was done, parsing/return was reportedly not.
Instructed to finish FinalWorkingCode first, then port to AIPowered. Sample API response
provided: `{"msg":"default","records":"Assets","status":"success"}`.

### 12.1 FinalWorkingCode: investigation showed parsing already worked - the real bug was elsewhere

Read `GLSenseExcelFunctions.cs`'s `GLSense_GetAccountType` end to end: it already called
`ParseSegmentDFFResponse(apiResponse)` and `asyncCallObject.ReturnResult(output)` - parsing
was NOT missing. Traced the parsing pipeline (`ApiResponseHelper.Parse<JsonElement>` ->
`HandleWrappedResponse` -> `TryGetRecordsNode` -> `ExtractStringValue`) against the exact
sample response and confirmed it already correctly returns `"Assets"` (finds the `"records"`
property, which is a plain JSON string, and returns it directly).

Two real bugs were found and fixed instead:
1. A copy-paste leftover log line said `"GLSense_GetSegmentDFF invoked..."` instead of
   `"GLSense_GetAccountType invoked..."` - cosmetic, but fixed for clean diagnostics.
2. **A real, function-blocking bug** in `GetSegmentSequenceIndex`: it did
   `int.TryParse(match.Value, ...)` where `match.Value` is the *whole* regex match (e.g.
   `"SEGMENT3"`), not just the captured digits - `int.TryParse("SEGMENT3", ...)` always
   fails, so this method returned `-1` for every segment, which means
   `GLSense_GetAccountType` would always hit its "Segment sequence not found" check and
   return an error *before ever reaching the API call*, regardless of how correct the
   parsing logic was. Fixed to use `match.Groups[1].Value` (the `"(\d+)"` capture) instead.
- **Status**: both fixed in `FinalWorkingCode\GLSense\GLSenseExcelFunctions.cs`. Not yet
  rebuilt/tested by the user.

### 12.2 AIPowered: full port (function didn't exist there at all yet)

AIPowered's architecture splits every UDF across two projects: the host project
(`GLSense\GLSenseExcelFunctions.cs`, an `ADXXLLModule`) holds only ADX-only/host-only
plumbing ([ExcelParam] validation, async plumbing) and forwards to
`GLSense.Addin.Core.Udf.UdfDispatcher` (hot-reloadable, holds all real business logic) via
`CrossToExecuteUdf`/`AddinEntry.ExecuteUdf`. Ribbon buttons are wired through a third path:
`AddinModule.Designer.cs` (button definition) -> `AddinModule.cs` (`_OnClick` handler calling
`_ribbonController?.ExecuteAction("...")`) -> `AddinEntry.cs`'s `OnRibbonAction` switch ->
`ShowSegmentWindow(string funcName)` (opens the shared `GLSegmentFunctions` WPF window).

Ported piece by piece, mirroring the already-working `GLSense_GetSegmentDFF`/`RibSegmentDFF`
wiring at every step:
- **`GLSense.Addin.Core\Udf\UdfDispatcher.cs`**: added `case "GLSense_GetAccountType"` to
  the `Execute` switch, a new `HandleGetAccountType(args)` method (GET
  `.../account-type?cubeId=...&segmentValue=...&segmentNumber=...&ledgerId=...`, reusing the
  existing `ParseSegmentDFFResponse`/`TryGetRecordsNode`/`ExtractStringValue` string-parsing
  pipeline since the response shape is identical to `GLSense_GetSegmentDFF`'s), and a new
  `GetSegmentSequenceIndex` helper (ported from FinalWorkingCode with the regex bug from 12.1
  pre-fixed, i.e. `match.Groups[1].Value` from the start). Added the missing
  `System.Text.RegularExpressions` using.
- **`GLSense\GLSenseExcelFunctions.cs`** (host): added the async wrapper
  `GLSense_GetAccountType(SegmentValue, SegmentName, Ledger, asyncCallObject)`, identical in
  structure to `GLSense_GetSegmentDFF`'s wrapper (`ValidateInputs` -> `Task.Run` ->
  `CrossToExecuteUdf("GLSense_GetAccountType", parameters)`).
- **`GLSense\AddinModule.Designer.cs`**: added a `RibSegmentAccountType` ribbon button
  (field declaration, `RibFunctionsMenu.Controls.Add`, full control setup block copied from
  FinalWorkingCode's own Designer.cs including the same `Id` GUID/Caption/SuperTip text, and
  the public field declaration).
- **`GLSense\AddinModule.cs`**: added `RibSegmentAccountType_OnClick`, calling
  `_ribbonController?.ExecuteAction("ShowSegmentAccountType")` (same pattern as
  `RibSegmentDFF_OnClick`).
- **`GLSense.Addin.Core\AddinEntry.cs`**: added `case "ShowSegmentAccountType":
  ShowSegmentWindow("ACCOUNTTYPE"); break;` to the `OnRibbonAction` dispatch switch.
- **`GLSense.Addin.Core\ViewModels\GLSegmentFuncsViewModel.cs`**: added `"ACCOUNTTYPE" => 3`
  to `GetLedgerName()`'s expected-arg-count switch, and `case "ACCOUNTTYPE": return
  "GLSense_GetAccountType";` to `BuildFormulaName()`. `FormulaParameters()` needed no new
  case (ACCOUNTTYPE's 2 base args + ledger = 3, matching the default path, same as
  FinalWorkingCode).
- **`GLSense.Addin.Core\Views\GLSegmentFunctions.xaml.cs`**: added an `"ACCOUNTTYPE"` case to
  the constructor's UI-section-visibility switch (title "Get Segment Account Type";
  collapses `ParentChildSection`/`AttributesSection`/`IncludeValuesSection`/`ResultSection`,
  matching FinalWorkingCode exactly), added `"ACCOUNTTYPE" => 3` to this file's own duplicate
  `GetLedgerName()` switch, and added a `GLSense_GetAccountType` string check to
  `IsSegmentFormula()` so re-opening a cell already containing this formula is recognized.
- **`RibbonStateHelper.cs`**: no changes - confirmed neither FinalWorkingCode's nor
  AIPowered's version of this file references individual segment-function ribbon buttons by
  name (it's a generic enable/disable helper keyed by control name string), and
  FinalWorkingCode's `ApplyDrilldownState` control list doesn't include
  `RibSegmentAccountType` either, so AIPowered's equivalent list was left untouched for
  parity.
- **`GLSenseExcelFunctions.Designer.cs`** (Excel Insert-Function-dialog help text): checked
  - FinalWorkingCode hasn't added a descriptor for this function there either, so left
  AIPowered's untouched too, for parity. Purely cosmetic (Insert Function dialog tooltip),
  doesn't affect the formula working.
- **Status**: full port implemented, not yet rebuilt/tested by the user. Once rebuilt,
  `=GLSense_GetAccountType(SegmentValue, SegmentName, Ledger)` should behave identically in
  both codebases, and the "Account Type" ribbon button (Functions menu) should open the
  same `GLSegmentFunctions` dialog FinalWorkingCode does.

---

## 13. GLSense_GetAccountType: segment argument changed from name to 1-based dropdown index

Change request, applied to both codebases: the formula's 2nd argument used to be the
segment NAME (e.g. `=GLSense_GetAccountType("1000", "Account", "Vision Ops")`), resolved
server-side via `ResolveSegmentName` + the `ApplicationColumnName`-regex helper
`GetSegmentSequenceIndex`. It now carries the segment's 1-based position within the
Segment picker's dropdown directly, e.g. `=GLSense_GetAccountType("1000", 3, "Vision Ops")`
- if the dropdown holds `Company, Department, Account` (0-based indices 0/1/2), picking
"Account" (either directly or via a cell reference that resolves to "Account") now bakes in
`3` (index 2 + 1), not the text `"Account"`.

### 13.1 UDF side: index is now used directly, no more name resolution

**Both `FinalWorkingCode\GLSense\GLSenseExcelFunctions.cs`'s `GLSense_GetAccountType` and
AIPowered's `GLSense.Addin.Core\Udf\UdfDispatcher.cs`'s `HandleGetAccountType`**: removed
the `ResolveSegmentName`/`GetSegmentSequenceIndex` calls entirely (per the user's explicit
instruction to drop the added helper, since the index is now supplied directly). Added a
`TryParseSegmentIndex(object value, out int index)` helper (both codebases) that accepts
`double` (Excel passes an un-quoted numeric literal as a boxed double), `int`, or a
numeric string, and parses it defensively - the parsed value is used directly as the API
call's `segmentNumber` query parameter. `GetSegmentSequenceIndex` was deleted from both
files, along with the now-unused `System.Text.RegularExpressions` using in each.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 13.2 ViewModel side: build the index when writing the formula, reverse it when reopening

**Both `FinalWorkingCode\GLSense\ViewModels\GLSegmentFuncsViewModel.cs` and AIPowered's
`GLSense.Addin.Core\ViewModels\GLSegmentFuncsViewModel.cs`** (identical changes in each):

- **`FormulaParameters()`**: added an `_formulaName == "ACCOUNTTYPE"` branch that emits a new
  `GetSelectedSegmentIndex()` helper's result as a bare (unquoted) number instead of
  `FormatFormulaArg(segmentVal)` (the segment name). Every other formula type is unaffected.
- **`GetSelectedSegmentIndex()`** (new): returns `Segments.IndexOf(SegmentField.ComboValue as
  SegmentModel) + 1`, or `-1` if nothing's selected. This works identically whether the
  segment was picked directly from the combo (WPF binds `SelectedItem` to `ComboValue`, so
  it's the same `SegmentModel` instance that's in `Segments`) or resolved from a cell
  reference (`SetSegmentFromLookup` already sets `ComboValue` to the matching `SegmentModel`
  from `Segments` too, confirmed by reading that method) - either way `Segments.IndexOf` finds
  it, so the formula always gets a literal index, never a live cell reference, regardless of
  how the user picked the segment. This matches the user's own description ("if i select a
  reference to 'Account' then the combo box will be populated with account and we can get
  that index").
- **`ProcessSegmentField`** (reopening the picker from an existing formula cell): added an
  `else if (_formulaName == "ACCOUNTTYPE")` branch calling a new `SetSegmentFromIndex(string
  cleanValue)` method instead of the default `SetSegmentFromList` (which matches by name).
  `SetSegmentFromIndex` parses the argument as a 1-based integer and sets `SegmentField.
  ComboValue = Segments[index - 1]` (with bounds/parse validation and a warning message on
  failure), so the combobox shows the right segment name again when the window reopens. The
  existing "raw cell reference" branch (`SetSegmentAsReference`, when the argument is a real
  Excel range) is untouched and still takes priority, same as before.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 13.3 Live cell-reference lookup also needed the same index-based fix

User screenshot: referencing a cell containing `1` (a valid segment index) into the
Segment field while the window is open (not reopening an existing formula - live
interactive use) showed `Value "1" not found in available options.`

Root cause: that live-reference path goes through a DIFFERENT method than 13.2's reopen
path - `ProcessRefEditValue` -> `TrySetFieldFromLookup` -> `SetSegmentFromLookup(cellValue)`,
which unconditionally matched `Segments` by NAME regardless of formula type, so a
referenced cell holding `"1"` never matched any segment named "1".

**Fix (both codebases' `GLSegmentFuncsViewModel.cs`)**: `SetSegmentFromLookup` now branches
on `_formulaName == "ACCOUNTTYPE"`: for ACCOUNTTYPE it parses `cellValue` as a 1-based
integer and resolves `Segments[index - 1]` (matching the user's stated convention - numbers
in referenced cells are 1-based, converted to a 0-based list lookup), instead of the
default name-matching `FirstOrDefault`. Everything else (`IsValueFromRefEdit`,
`ComboValue`, `SelectedSegment`, failure handling via `HandleMatchFailure`) is unchanged.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 13.4 Formula construction also had to respect reference-over-value priority

User clarified an important convention this window already follows for every other field:
the picker lets you choose a direct value OR a cell reference (that's what
`ComboFieldBindings`' `ComboValue`/`RefValue`/`IsComboEnabled`/`IsRefEnabled` exist for), and
whenever a live reference is active, it takes priority over a resolved value both when
*building* the formula and when *parsing* it back open - `GetFieldValue`'s Step 1 already
checks `RefValue` before `ComboValue` for every other argument.

13.2's original `GetSelectedSegmentIndex()`-based construction didn't follow this: it always
resolved and baked in a static index from `ComboValue`, even when the user had an active
cell reference in the Segment field, silently discarding the live reference instead of
embedding it.

**Fix (both codebases' `GLSegmentFuncsViewModel.cs`)**: added `GetAccountTypeSegmentArg()`,
called from `FormulaParameters()`'s ACCOUNTTYPE branch instead of `GetSelectedSegmentIndex()`
directly: if `SegmentField.RefValue` is set (reference mode active), it returns that
reference as-is (unquoted, embedded live in the formula, e.g. `$A$1`); otherwise it falls
back to `GetSelectedSegmentIndex()`'s resolved 1-based number. The parsing side already
handled this correctly by construction - `ProcessSegmentField` checks
`ExcelRangeHelper.IsRealRange` first regardless of formula type, and
`SetSegmentAsReference` setting `RefValue` triggers `OnRefEditTextChanged` ->
`SetSegmentFromLookup` (13.3's fix), so reopening a reference-driven ACCOUNTTYPE formula
already re-resolved the right combo item correctly - only the construction side needed
this fix.
- **Status**: implemented, not yet rebuilt/tested by the user.

### 13.5 What did NOT need to change

The `GLSegmentFunctions.xaml.cs` UI-visibility switch, `IsSegmentFormula()`, and the
duplicate `GetLedgerName()` (arg-count-based, unaffected by whether arg 2 is a name or a
number) all needed no changes - the Segment picker UI itself is untouched; only what gets
written into/read from the formula text changed. The host wrapper's `GLSense_GetAccountType`
parameter was renamed `SegmentName` -> `SegmentIndex` in both `GLSenseExcelFunctions.cs`
files for clarity (purely cosmetic - the host still just forwards the boxed value through).

---

## 14. Update-system folder/file nomenclature: "Version" -> "Manifest"

Preparatory rename for the upcoming production auto-update feature (see the
architecture discussion notes for the three-tier update model: pre-AppDomain-load
silent check/download in `GLSense.Loader.Core`, manual "Select Update Source" picker in
`GLSense.Addin.Core`). Before writing any new update-flow code, the user asked to first
fix the existing nomenclature: the update-tracking JSON file/folder was named
"Version"/`version.json`, which is easy to confuse with the pre-existing, unrelated
"Versions" (plural) folder that holds the actual hot-reloadable DLL payloads
(`VersionsPath` / `V{version}\` subfolders). Renamed the singular concept to
"Manifest"/`manifest.json` everywhere; the plural "Versions" DLL-payload folder was left
completely untouched.

**Changed:**
- `GLSense.Contracts\IPathProvider.cs` - interface members `VersionFile`/`VersionDirectory`
  renamed to `ManifestFile`/`ManifestDirectory`.
- `GLSense.Shared\PathProvider.cs` - property implementations renamed to match
  (`ManifestDirectory => Path.Combine(_root, "Manifest")`, `ManifestFile => Path.Combine
  (ManifestDirectory, "manifest.json")`), plus every internal call site in `Ensure()`,
  `InitializeVersion()`, and the renamed `CreateDefaultManifestFile()` (was
  `CreateDefaultVersionFile()`) updated to use `ManifestFile`.
- `GLSense\UpdateManager.cs` - `_context.Paths.VersionFile` -> `.ManifestFile` in
  `GetLocalVersionInfoAsync()` (this was a compile-breaking reference after the
  `IPathProvider` rename, now fixed). Also renamed every literal `"version.json"` string
  to `"manifest.json"`: the remote URL segment (`$"{domainUrl}/version.json"`, used in
  both `DownloadVersionJsonAsync` and `DownloadAndExtractVersionAsync`) and the local
  per-version-folder copy path (`Path.Combine(versionPath, "version.json")`).
- `GLSense.Shared\VersionParser.cs` - `ParseVersionFromDirectory`'s hardcoded
  `Path.Combine(directoryPath, "version.json")` -> `"manifest.json"`, plus doc-comments
  and debug/error log text updated from "version file"/"version.json" to "manifest
  file"/"manifest.json" for consistency. (Confirmed via grep this method is currently
  unused/dead code, but kept consistent anyway.)
- `GLSense.Addin.Core\post_build.cmd` and `GLSense.Loader.Core\post_build.cmd` - the
  commented-out (`REM`) manifest-seeding lines near the bottom of each file updated from
  `%DEPLOY_ROOT%\Version\version.json` to `%DEPLOY_ROOT%\Manifest\manifest.json`. Still
  commented out in both - this seeding step isn't active yet.

**Deliberately NOT renamed** (represent the version *concept*, not a file/folder path):
`GLSense.Contracts\VersionInfo.cs` (`{Version, ReleaseDate}` DTO),
`IVersionParser`/`VersionParser`/`VersionParseResult` and their method names
(`ParseVersionJson`/`ParseVersionFile`/`ParseVersionFromDirectory`/`GetLatestVersion`),
`IPathProvider.VersionsPath`/`LatestVersion`/`LatestReleaseDate`/`AllVersions`,
`IGLSenseContext.Version`/`ReleaseDate`/`AllVersions`. The plural `Versions` DLL-payload
folder (`VersionsPath`, `V{version}\` subfolders) is a completely separate concept from
this manifest file and was untouched throughout.

**Verified via grep** across all `.cs`/`.cmd` files that no other reference to the old
`VersionFile`/`VersionDirectory`/literal `version.json` remains anywhere in the AIPowered
project - the only surviving `VersionFile`-shaped hits are the intentionally-kept
`ParseVersionFile` method name.

**Not yet done, deliberately out of scope for this rename** (noted for the next
update-system work session, not yet raised with the user): `VersionParser
.GetLatestVersion()` and `UpdateManager.IsUpdateAvailableAsync()` both pick "latest"
via `System.Version` semantic comparison, but the user's stated design freezes the
version number for months and treats `releaseDate` as the sole comparison signal - worth
revisiting once the actual update-check logic is built, since two manifest entries could
share a version number with different release dates.

- **Status**: implemented, not yet rebuilt/tested by the user.

### 14.1 Post-build scripts weren't actually seeding the Manifest folder - they were commented out

User reported: after building, no `Manifest` folder appeared under
`%LOCALAPPDATA%\ORBIT\Excel_Logs\GLSense_Logs_New\`. Root cause: the manifest-seeding
lines in both `post_build.cmd` files (renamed from "Version" to "Manifest" in 14 above)
had been commented out (`REM`) the whole time - they were only a single-line placeholder
(`echo %VERSION% > ...`), never actually enabled. `PathProvider`'s own
`CreateDefaultManifestFile()` (in `GLSense.Shared`) does auto-create a default manifest,
but only lazily, the first time `PathProvider`'s constructor runs (i.e. when Excel
actually loads the add-in) - not at build time, which is why nothing appeared right
after a build with Excel not yet (re)launched.

**Fix**: uncommented and rewrote the manifest-seeding block in both
`GLSense.Addin.Core\post_build.cmd` and `GLSense.Loader.Core\post_build.cmd`
(identical in both). It now:
- Creates `%DEPLOY_ROOT%\Manifest\` if missing.
- Only seeds `manifest.json` if the file doesn't already exist (mirrors
  `CreateDefaultManifestFile()`'s own "don't clobber an existing manifest" behavior -
  a rebuild won't overwrite a manifest a developer is using to test the update flow,
  e.g. a manually-set `downloadUrl`).
- Writes a JSON **array** (`[ { ... } ]`), matching what `PathProvider.InitializeVersion`/
  `VersionParser` currently deserialize (`List<VersionInfo>`) - a flat single object
  (no array wrapper) would fail to parse with the existing code.
- Each object contains the full decided manifest schema: `version`, `releaseDate`,
  `downloadUrl`, `checksum`, `notes`, `mandatory`. `releaseDate` is computed via
  `powershell -Command "[DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ')"` (locale-
  independent, unlike parsing `%DATE%`/`%TIME%`; avoided `wmic` since it's deprecated/
  removed on newer Windows builds). `downloadUrl`/`checksum` are left empty (IT populates
  these at ship time per the agreed design); `notes` defaults to `"Local dev build"`;
  `mandatory` defaults to `false`.

**Naming note, flagged for the user rather than silently decided**: the field is named
`"version"` here, not `"versionNumber"` as originally proposed in the schema discussion -
`"version"` is what actually matches `VersionInfo.Version` (the C# property
`JsonSerializer` binds to, case-insensitively). If `versionNumber` is preferred as the
wire name going forward, `VersionInfo.cs` needs a `[JsonPropertyName("versionNumber")]`
attribute (or the property renamed) to match - not done here since it touches the shared
DTO used by all existing parsing code, and only the field NAME would change, not the
rename task's scope.

**Also worth noting**: `downloadUrl`/`checksum`/`notes`/`mandatory` are written into the
file now but are currently silently ignored by `VersionParser`/`PathProvider` - neither
`VersionInfo.cs` nor any parsing code has been extended to read them yet, since the
actual update-check/download logic hasn't been built. They're present in the seeded
JSON now so the schema is future-ready, but reading/using them is a separate, not-yet-
started piece of work.

- **Status**: implemented, not yet rebuilt/tested by the user.

### 14.2 Codebase adapted to actually model the new manifest fields (not just ignore them)

After 14.1 shipped, `downloadUrl`/`checksum`/`notes`/`mandatory` existed in the seeded
JSON but nothing in the codebase read them - `VersionInfo.cs` only declared
`Version`/`ReleaseDate`, so `System.Text.Json` (both call sites already use
`PropertyNameCaseInsensitive = true`, no `UnmappedMemberHandling.Disallow` set anywhere)
silently dropped the unknown JSON properties rather than throwing - technically "safe"
but the new fields were write-only, dead weight in the file. User asked for the codebase
to actually adapt to the change and confirmed parsing must not fail.

**Fix - extended the model all the way through the existing pipeline, no new pipeline
needed:**
- `GLSense.Contracts\VersionInfo.cs` - added `DownloadUrl`, `Checksum`, `Notes` (string)
  and `Mandatory` (bool). Binds automatically via case-insensitive matching against the
  JSON keys `downloadUrl`/`checksum`/`notes`/`mandatory` - no `JsonPropertyName`
  attributes needed.
- `GLSense.Shared\VersionParser.cs` - `VersionParseResult` gained matching
  `DownloadUrl`/`Checksum`/`Notes`/`Mandatory` properties, populated in
  `ParseVersionJson()` from the resolved `latest` entry right alongside
  `Version`/`ReleaseDate`.
- `GLSense.Contracts\IPathProvider.cs` / `GLSense.Shared\PathProvider.cs` - added
  `LatestDownloadUrl`/`LatestChecksum`/`LatestNotes`/`LatestMandatory`, backed by new
  static fields populated in `InitializeVersion()` alongside `_latestVersion`/
  `_latestReleaseDate` (null-coalesced to empty string for the string fields so a
  manifest entry that omits a field never surfaces a null down the line).
- `PathProvider.CreateDefaultManifestFile()`'s fallback default entry (used when
  `manifest.json` is missing entirely, e.g. a genuinely first-run install with no
  post-build seed and no IT-provided manifest yet) now also sets
  `DownloadUrl`/`Checksum`/`Notes`/`Mandatory` so both fallback paths (C#'s own default
  vs. the batch script's seed) produce the same full shape.
- Confirmed via grep that `PathProvider` is the only class implementing `IPathProvider`
  in the codebase, so adding interface members didn't require touching any other class.

**Why this can't fail parsing**: `System.Version` (used to pick "latest") only ever
reads `.Version` - untouched by the new fields. `ParseReleaseDate()`'s format list
doesn't include ISO-8601, but its final fallback, a bare `DateTime.TryParse(releaseDate,
...)` with no exact format, natively recognizes the `yyyy-MM-ddTHH:mm:ssZ` shape the
post-build script now writes - confirmed this is the actual code path exercised (the
`TryParseExact` formats all miss it, generic `TryParse` catches it), not a
theoretical fallback. Verified the exact JSON string produced by the post-build script's
`echo` block is syntactically valid JSON (parsed cleanly, correct field types
str/str/str/str/str/bool) as a structural check, since a live .NET Framework 4.8.1
runtime wasn't available in this environment to compile-and-run an actual round-trip
test - the binding-safety reasoning above (case-insensitive matching, no
`UnmappedMemberHandling.Disallow`, single `IPathProvider` implementer) is standard,
well-documented `System.Text.Json`/interface-compiler behavior, not a guess.

- **Status**: implemented, not yet rebuilt/tested by the user.

### 14.3 Removed redundant/duplicate steps across the 3 post-build scripts

First step of a broader post-build cleanup (see the deployment-pipeline redesign
discussion for the rest). Full inventory of what the 3 scripts do:
`GLSense.Addin.Core\sqlite_postbuild.cmd` (copies SQLite native interop DLLs from the
NuGet cache into Addin.Core's own `bin\{Config}\{x86,x64}\`, chained first via Addin.Core's
`<PostBuildEvent>`), `GLSense.Addin.Core\post_build.cmd` (deploys Addin.Core's build
output into `%LOCALAPPDATA%\...\GLSense_Logs_New\Versions\v11.1.0\`), and
`GLSense.Loader.Core\post_build.cmd` (deploys Loader.Core's build output into that exact
same shared `Versions\v11.1.0\` folder).

Found and removed:
- **Duplicate Manifest-seed block**: the entire "ensure Manifest folder + manifest.json
  exist" step (added in 14.1) was byte-for-byte identical in both `post_build.cmd`
  files - a genuine duplicate step, not just similarly-shaped code. Removed from
  `GLSense.Loader.Core\post_build.cmd`; kept only in `GLSense.Addin.Core\post_build.cmd`
  (Addin.Core is the project rebuilt on every local dev/hot-reload iteration, so keeping
  it there - rather than in the less-frequently-rebuilt Loader.Core - guarantees the
  manifest gets seeded on the machine's very next relevant build).
- **Duplicate folder-creation block**: both scripts independently created
  `Logs`/`Database`/`TempFiles`/`BrowserLogs`/`Versions\%VERSION%` under `DEPLOY_ROOT`.
  `GLSense.Loader.Core\post_build.cmd` doesn't write into `Logs`/`Database`/`TempFiles`/
  `BrowserLogs` at all - trimmed its folder-creation block down to just
  `DEPLOY_ROOT` + `Versions\%VERSION%` (the only two directories its own `xcopy` actually
  needs), leaving a comment pointing at Addin.Core's script as the owner of the rest.
- **Dead variable**: `GLSense.Loader.Core\post_build.cmd` computed
  `DATA_BIN_DIR=%SOLUTION_DIR%\GLSense.Addin.Core\bin\%CONFIG%` and echoed it, but never
  referenced it anywhere else in the script (no copy/xcopy used it) - misleading
  leftover, removed entirely.

**Deliberately NOT touched in this pass** (would require introducing a genuinely shared
script file, which is a bigger structural change than "remove duplicates" - see the
pipeline-redesign discussion instead): the ~20-line `TARGET_DIR`/`PROJECT_DIR`/
`SOLUTION_DIR`/`CONFIG` parameter-parsing boilerplate is still duplicated verbatim across
both `post_build.cmd` files, since MSBuild's `<PostBuildEvent>` mechanism gives each
project its own independent script with no built-in "include" - and the hardcoded
`VERSION=v11.1.0` literal is still duplicated in both files too (a live, tracked
follow-up, not resolved here).

- **Status**: implemented, not yet rebuilt/tested by the user.

### 14.4 Centralized the version number - one edit, not five (or two)

Second step of the post-build cleanup, ahead of the local-host update simulation (see
that design discussion for the full roadmap). User asked directly whether a value could
flow from "a class" into the build events, and specifically wanted bumping the version
in the future to require touching exactly one place. Confirmed a batch script can't read
a C# class's field (nothing left to read once compiled - a class isn't a build-event
concept), but two real mechanisms achieve the same effect. Checked first: every one of
the 5 projects' `Properties\AssemblyInfo.cs` had the generic Visual Studio default
`AssemblyVersion("1.0.0.0")` - completely disconnected from the "11.1.0" used everywhere
else (batch files, `VersionInfo` defaults) - so there was no existing source of truth to
reuse; this was built from scratch.

**Chosen approach**: a shared, linked assembly-info file - the standard pattern for
classic (pre-SDK-style) .NET Framework solutions, which don't support MSBuild
`<Version>` properties auto-flowing into compiled attributes the way SDK-style projects
do.

- Created `GLSenseSharedVersion.cs` at the **solution root**
  (`D:\SQLLite_Test\AIPowered\GLSense\GLSenseSharedVersion.cs`), containing only
  `[assembly: AssemblyVersion("11.1.0.0")]` / `[assembly: AssemblyFileVersion("11.1.0.0")]`
  plus a header comment explaining the pattern and warning not to re-add these
  attributes elsewhere.
- Removed the `AssemblyVersion`/`AssemblyFileVersion` attribute lines from all 5
  projects' own `Properties\AssemblyInfo.cs` (`GLSense`, `GLSense.Addin.Core`,
  `GLSense.Shared`, `GLSense.Contracts`, `GLSense.Loader.Core`) - left every other
  attribute (Title/Description/GUID/ComVisible/ThemeInfo/etc.) untouched. Note:
  `GLSense`'s (the host project) `AssemblyInfo.cs` only ever had `AssemblyVersion`, no
  `AssemblyFileVersion` at all - meant its compiled file-version metadata would have
  read `0.0.0.0` before this change; now it gets a real file version like every other
  project, for free.
- Linked `..\GLSenseSharedVersion.cs` into all 5 `.csproj` files (`<Compile
  Include="..\GLSenseSharedVersion.cs"><Link>Properties\GLSenseSharedVersion.cs</Link>
  </Compile>`, inserted next to each project's existing `AssemblyInfo.cs` `<Compile>`
  entry) - a *linked* file, not a copy, so all 5 assemblies compile the identical source;
  editing the one solution-root file and rebuilding updates every DLL's version
  simultaneously.
- Verified via grep: exactly one `[assembly: AssemblyVersion(...)]`/
  `[assembly: AssemblyFileVersion(...)]` pair exists in the whole solution (in the shared
  file), and all 5 `.csproj` files reference `GLSenseSharedVersion`.

**Post-build scripts updated to match** (`GLSense.Addin.Core\post_build.cmd` and
`GLSense.Loader.Core\post_build.cmd`): the hardcoded `set VERSION=v11.1.0` literal is
gone from both. Each script now runs
`powershell -NoProfile -Command "$v = (Get-Item '<its own DLL>').VersionInfo; '{0}.{1}.{2}' -f $v.FileMajorPart, $v.FileMinorPart, $v.FileBuildPart"`
against its own just-built DLL (`GLSense.Addin.Core.dll` / `GLSense.Loader.Core.dll`
respectively - each already exists in `$(TargetDir)` by the time a `PostBuildEvent`
fires, so no chicken-and-egg problem), captures the 3-part version via a temp file (same
redirect-to-file pattern as 14.1's `RELEASE_DATE`, avoiding `for /f` quote-nesting
issues), and falls back to `v0.0.0` with a `WARNING` echo if the read ever comes back
empty (DLL missing/PowerShell blocked) rather than silently producing a malformed
`Versions\v\` folder. `%VERSION:v=%` (used to populate `manifest.json`'s `version` field)
needed no changes - it operates on whatever `%VERSION%` holds, hardcoded or derived.

**Result**: to release a new version, edit the two literals in
`GLSenseSharedVersion.cs`, rebuild. Nothing else - not the 5 `AssemblyInfo.cs` files, not
either `post_build.cmd`, not `manifest.json`'s seeded content - needs a manual touch;
they all derive from the one file on the next build.

- **Status**: implemented, not yet rebuilt/tested by the user. Real .NET Framework
  compile/run verification wasn't possible in this environment (no MSBuild/dotnet/mono
  available) - correctness here rests on standard, well-documented MSBuild linked-file
  and Win32 file-version-resource behavior, not an executed test.

### 14.5 Removed all folder creation from both post-build scripts - PathProvider.cs owns it

Third step of the post-build cleanup, before the local-host update simulation. User's
direction: the build should not be responsible for ensuring any deployment folder
exists - that's `PathProvider.cs`'s job (`Ensure()` already creates
`Logs`/`Database`/`Temp`/`LoginBrowserPath`/`DrilldownBrowserPath`/`VersionsPath`/
`Resources`/`ManifestDirectory`, and `CreateDefaultManifestFile()` already creates the
`Manifest` folder specifically and seeds a default `manifest.json` - both already run
automatically the first time `PathProvider` is constructed, i.e. the next time Excel
loads the add-in).

**Removed from both `post_build.cmd` files**: every `if not exist ... mkdir ...` line
(`DEPLOY_ROOT` itself, `Logs`, `Database`, `TempFiles`, `BrowserLogs`,
`Versions\%VERSION%`), plus the entire manifest-seeding block (STEP 2, added in 14.1)
including its own `Manifest` folder `mkdir` - all replaced with comments pointing at
`PathProvider.cs` as the sole owner going forward. Also fixed a comment in
`GLSense.Loader.Core\post_build.cmd` left stale by this change (it previously said
manifest-seeding was "kept in Addin.Core's script only" - no longer true since it was
removed from there too).

**Why this doesn't break the DLL deployment step**: the `xcopy` commands that actually
place the built DLLs (and `x64`/`x86`/`de`/`runtimes` subfolders in Addin.Core's script)
were left untouched, and none of them need a preceding `mkdir` - every destination path
ends in a trailing backslash (`...\Versions\%VERSION%\`), and per `xcopy`'s documented
behavior, a trailing-backslash destination that doesn't exist while copying multiple
files is unambiguously treated as a directory and created automatically (this is the
same reasoning that already justified skipping `/I` on the main DLL `xcopy` in earlier
sections - no interactive "F = file, D = directory?" prompt to worry about). This holds
even on a completely fresh machine where `%LOCALAPPDATA%\...\GLSense_Logs_New\` doesn't
exist at all yet - `xcopy` creates the full missing chain, not just the last segment.

**Real, intentional behavior change worth flagging**: right after a build, on a machine
that has never run Excel with this add-in, the `Manifest` folder (and `manifest.json`)
will **not** exist yet - only appears once Excel actually loads and `PathProvider`'s
constructor runs. This reverses 14.1's original goal (make the manifest appear
immediately after building, without needing to run Excel first) in favor of a cleaner
ownership split ("build only places files; the running app owns its own folder
structure") - a deliberate trade-off the user chose, not an oversight. This also fits
naturally with the upcoming local-host/zip redesign, where manifest generation is
expected to move out of post-build entirely and into the new update-simulation flow.

**Not independently verified in this environment** (no Windows/`xcopy` available in this
sandbox): the claim that `xcopy` creates multi-level missing destination directory
chains from a bare trailing-backslash path with no pre-existing parent folders at all,
on the very first build ever on a brand-new machine. This is long-established, widely-
relied-upon `xcopy` behavior, not a guess, but flagging it as the one part of this change
that should get a real first-build-on-a-clean-machine test rather than just a normal
rebuild.

- **Status**: implemented, not yet rebuilt/tested by the user.

---

## 15. Automated update-bootstrap flow (local-host simulation)

**SUPERSEDED by section 17** - the `GLSense.LocalUpdateHost` project and all
remote/HTTP logic described below were removed after repeated real-world connection
failures during testing (see section 17). Kept here as a historical record of the
design and why it was tried, same as this file does for other superseded approaches
(e.g. section 1's SizeToContent saga) - don't re-derive this from scratch if "online
updates" comes back up; read 17 first for the current, simpler folder-only state, then
this section for what a future real remote-server version should probably still borrow
(the manifest schema, the `UpdateBootstrapper` decision-tree shape, the "silently fall
back on any failure" principle).

Real functional piece of the production update roadmap (not just build-script cleanup
like section 14). Goal: `AddinModule_OnRibbonLoaded` should automatically decide which
version of `GLSense.Addin.Core` to load - and fetch it if it isn't on disk yet - using
`manifest.json` as the readily-available, single source of truth, instead of the
previously hardcoded `GlobalsEx.Context.Version = "11.1.0"` (which had zero connection to
the manifest and meant nothing discussed in sections 9-14 actually influenced which DLLs
got loaded).

**Two decisions confirmed with the user before writing any code** (both affect Excel
startup reliability, too consequential to guess):
1. Nothing was running at `http://localhost/GLSense` yet - user asked for help setting
   one up, rather than pointing at an existing IIS/IIS Express site.
2. If the local host is unreachable during the startup check, the add-in should
   **silently fall back** to whatever's already installed - a network hiccup must never
   block Excel from opening with a working add-in.

### 15.1 UpdateBootstrapper (`GLSense.Loader.Core\UpdateBootstrapper.cs`) - new class

Lives in `GLSense.Loader.Core` (not `GLSense.Addin.Core`) per the architecture agreed
earlier in this engagement: the pre-AppDomain-load check has to live host-side, since
Addin.Core isn't loaded yet at this point and can't be responsible for replacing itself.

`ResolveVersionToLoad(IGLSenseContext context)` implements this decision tree:

1. **Manifest folder missing** -> return `null` (defensive only - `PathProvider.Ensure()`
   already creates this before `OnRibbonLoaded` ever runs, so this should never actually
   trigger in practice).
2. **`manifest.json` + a `.zip` both present** in the Manifest folder -> extract the zip
   into `Versions\V{version}\` (version read from the local `manifest.json`, already
   parsed into `PathProvider.LatestVersion`), delete the zip, adopt that version. Zero
   network calls - this is the "IT/dev dropped a zip here" case from the original
   three-tier design.
3. **Only `manifest.json`, no zip**:
   - If `Versions\V{version}\` already has `.dll` files on disk: try the remote host
     (`http://localhost:8080/GLSense/manifest.json` - see 15.3 for what serves this) for
     something newer, comparing `releaseDate`. **Any exception here (unreachable host,
     timeout, bad JSON, etc.) is caught and this falls back to the local version** - this
     is the "silently fall back" behavior confirmed above, and it's the path exercised
     on every normal Excel launch where nothing new has been published.
   - If that folder is missing/empty (nothing usable installed at all): the remote host
     **must** be reached to get something - there's no local fallback available. If that
     also fails, returns `null` so the caller skips loading the AppDomain instead of
     crashing Excel.

When a remote version is adopted (either branch), `DownloadZipAndAdopt` downloads the
zip to a temp file, extracts it into `Versions\V{version}\` (replacing any existing
folder of that name), calls the new `IPathProvider.WriteManifest(VersionInfo)` (see
15.2) to make the just-downloaded version the new local "installed" record, then deletes
the temp zip in a `finally` block.

HTTP calls use a `Task.Run(...).GetAwaiter().GetResult()` wrapper (`RunSync<T>`) rather
than a bare `.Result`/`.GetAwaiter().GetResult()` on the UI-thread-created task - Excel's
ADX thread has a WinForms message pump (`Application.EnableVisualStyles()` in
`AddinModule`'s constructor), so blocking directly on a task created on that thread risks
the classic "continuation wants to resume on the thread that's blocked waiting for it"
deadlock. Handing the async work to `Task.Run` first removes the captured context, so
blocking on *that* task from the UI thread is safe.

Remote manifest JSON is parsed via the existing `GLSense.Shared.VersionParser` (already
referenced by Loader.Core through the `GLSense.Shared` project reference) - no new JSON
library needed, and it already returns `DownloadUrl`/`Checksum`/`Notes`/`Mandatory`
thanks to the 14.2 model extension.

### 15.2 PathProvider/IPathProvider additions

`InitializeVersion()`'s parsing logic was already private and only ran once, in the
constructor - nothing existed to (a) re-read `manifest.json` after something outside
`PathProvider` changed it, or (b) write a new "currently installed" record after a
download. Added:

- `void Refresh()` - just re-calls the (still-private) `InitializeVersion()`. Public so
  callers outside `GLSense.Shared` can force a re-parse.
- `void WriteManifest(VersionInfo info)` - overwrites `manifest.json` with a single-entry
  array (mirrors `CreateDefaultManifestFile()`'s shape - `manifest.json` is a record of
  "what's currently installed," not a growing history) and immediately calls `Refresh()`
  so `LatestVersion`/`LatestReleaseDate`/etc. reflect the write without needing a new
  `PathProvider` instance.

Both added to `IPathProvider` too. `VersionInfo` (`GLSense.Contracts`) gained
`[Serializable]` - it now crosses the host<->Addin.Core AppDomain boundary not just as
list elements (`IPathProvider.AllVersions`) but as a direct method parameter
(`WriteManifest`), and .NET Remoting requires non-`MarshalByRefObject` types to be
`Serializable` to pass by value across domains - without this, any cross-domain call
touching it would throw `SerializationException` at runtime.

### 15.3 GLSense.LocalUpdateHost - new console project (the "local host")

Since nothing was already serving `http://localhost/GLSense`, built a minimal, dependency
-free static file server: a `HttpListener`-based console app, added to `GLSense.sln`.

- Listens on `http://localhost:8080/` - **not port 80**. Binding `HttpListener` to port
  80 needs either running as Administrator or a one-time
  `netsh http add urlacl url=http://localhost:80/ user=Everyone` reservation, since port
  80 is privileged on Windows; port 8080 needs neither. `UpdateBootstrapper`'s constant
  and the post-build script's `downloadUrl` both point at port 8080 - if a real port-80
  URL is wanted later, both need updating together (or this becomes configuration
  instead of a hardcoded constant, at the same time work moves toward real production).
- Serves `wwwroot\` relative to the **project source folder**, not the `bin\Debug\`
  build-output copy - computed as two directories above
  `AppDomain.CurrentDomain.BaseDirectory` (`Program.cs`'s `Main()`). This is deliberate:
  it means `GLSense.Addin.Core\post_build.cmd` can write straight into
  `GLSense.LocalUpdateHost\wwwroot\GLSense\` and this already-running server picks up
  the new files on the very next request - no rebuild of `GLSense.LocalUpdateHost`
  itself required, and no `CopyToOutputDirectory`/timing dependency to get wrong. Files
  are read fresh via `File.ReadAllBytes` on every request, never cached.
- No dependencies beyond the .NET Framework BCL (`System.Net.HttpListener`) - old-style
  `Exe` csproj, `TargetFrameworkVersion v4.8.1` to match the rest of the solution. Has
  its own `Properties\AssemblyInfo.cs` but deliberately does **not** link
  `GLSenseSharedVersion.cs` (section 14.4) - it isn't part of the shipped product, its
  own version number is irrelevant.
- Basic path-traversal guard (rejects any resolved path that escapes `wwwroot`) and
  content-type mapping for `.json`/`.zip`/`.txt`/`.html`.
- **To test the flow**: run `GLSense.LocalUpdateHost.exe` (or F5 it) *before* opening
  Excel. If it isn't running, `UpdateBootstrapper`'s HTTP calls simply fail and it falls
  back to whatever's already installed locally - by design (15's second confirmed
  decision), not a bug.

### 15.4 Addin.Core post_build.cmd STEP 2 - publish zip + remote manifest

Added after the existing DLL-deploy `xcopy` block (STEP 1). Using the already-resolved
`%FILE_VERSION%`/`%VERSION%` from 14.4's version-centralization work:

- Creates `GLSense.LocalUpdateHost\wwwroot\GLSense\` if missing (computed from
  `%SOLUTION_DIR%`, already resolved earlier in the script). This mkdir is **not** a
  violation of section 14.5's "build shouldn't create deployment folders" rule - that
  rule is specifically about the `%LOCALAPPDATA%\...\GLSense_Logs_New\` tree, which
  `PathProvider.cs` owns. This folder is this project's own pretend-remote-server
  storage, an entirely different concern with no runtime owner of its own.
- Zips `%DEPLOY_ROOT%\Versions\%VERSION%\` (the folder STEP 1 *just* populated) into
  `v{FILE_VERSION}.zip` via PowerShell's `Compress-Archive` - zipping the already-
  deployed folder (rather than re-selecting `*.dll`/`x86`/`x64`/`de`/`runtimes` from
  `CORE_BIN_DIR` with separate logic) guarantees the zip's contents are byte-for-byte
  identical to what a manually-dropped zip in the Manifest folder would extract.
- Computes a SHA256 checksum via `Get-FileHash`.
- Writes `manifest.json` (stable filename, **not** version-suffixed - `UpdateBootstrapper`
  needs one well-known URL to check before it knows what version is even published) with
  `version`/`releaseDate` (fresh UTC timestamp per build)/`downloadUrl`
  (`http://localhost:8080/GLSense/v{version}.zip`)/`checksum`/`notes`/`mandatory: false`.
  This is a **separate file** from the local `Manifest\manifest.json` under
  `GLSense_Logs_New` - that one records "what's installed on this machine," this one
  records "what's currently published," matching a real update server's manifest.
- Guarded with `if not exist "%HOST_ZIP%" goto :SkipHostPublish` so a `Compress-Archive`
  failure (e.g. PowerShell blocked by execution policy) degrades to a `WARNING` rather
  than breaking the rest of the build.

**Known, accepted side-effect worth understanding, not a bug**: because this step reruns
on every single Addin.Core build and always stamps a fresh UTC `releaseDate`, the local
host's manifest is essentially always "newer" than whatever's in the local
`Manifest\manifest.json` (which only updates when `UpdateBootstrapper` actually adopts a
download) - even though the version NUMBER hasn't changed. So the very next Excel launch
after any rebuild will exercise the full download-and-extract path, re-fetching and
re-extracting content that's actually byte-identical to what STEP 1 already xcopy'd
directly. This is redundant but harmless (idempotent end state), and is actually useful
for testing - it means every local rebuild is a fresh opportunity to verify the
download/extract/adopt code path end-to-end. It is **not** meant to replace the existing
`RibReload_OnClick` hot-reload button for day-to-day Addin.Core iteration - that remains
the fast local dev loop; this local-host path exists specifically to exercise the
production-mimicking update mechanism.

### 15.5 Not independently verified in this environment

No Windows machine, MSBuild, IIS, or .NET Framework runtime was available in this
sandbox (Linux-only, confirmed earlier in this engagement) - none of the following could
be compiled or executed here: `UpdateBootstrapper`'s HTTP/zip-extraction logic,
`GLSense.LocalUpdateHost`'s `HttpListener` server, the new `post_build.cmd` PowerShell
`Compress-Archive`/`Get-FileHash` calls, or the full `AddinModule_OnRibbonLoaded` startup
sequence end-to-end. Everything above was written and reasoned through carefully (grep-
verified references, traced call sites, matched existing patterns already proven to work
elsewhere in this codebase) but genuinely needs a real build + a real Excel launch with
`GLSense.LocalUpdateHost.exe` both running and stopped (to test both the "update found"
and "silently fall back" paths) before being trusted in daily use.

- **Status**: implemented, not yet rebuilt/tested by the user.

## 16. Post-build stops touching Versions\ entirely - UpdateBootstrapper is the only writer

User's explicit direction after 15 shipped: even the direct `xcopy` of freshly-built
DLLs into `%LOCALAPPDATA%\...\GLSense_Logs_New\Versions\vX\` (which both post-build
scripts still did, as an inherent side effect of literally copying files there - not a
forgotten `mkdir`, confirmed by grep) should stop. `Versions\` should now be driven
**exclusively** by `UpdateBootstrapper`.

**This has a real, load-bearing consequence, not just a build-script simplification**:
`GLSense.Loader.Core.dll` was only ever ending up in `Versions\vX\` because
`GLSense.Loader.Core\post_build.cmd` directly copied it there - `GLSense.Addin.Core`
never referenced `GLSense.Loader.Core` at all (confirmed via its `ProjectReference`
list), so Addin.Core's own bin output never contained it. But
`AddinDomainLoader.Load()`'s `CreateInstanceAndUnwrap(typeof(RemoteLoader)...)` call
needs `GLSense.Loader.Core.dll` (RemoteLoader's own assembly) resolvable from the new
AppDomain's `ApplicationBase`, which is set to wherever the zip gets extracted. Simply
deleting Loader.Core's xcopy without addressing this would have silently broken AppDomain
creation the next time `Versions\vX\` got populated from a zip missing that DLL.

**Fix**: added a `ProjectReference` from `GLSense.Addin.Core.csproj` to
`GLSense.Loader.Core.csproj` - not because Addin.Core's code actually uses anything from
Loader.Core, but purely so MSBuild (a) always builds Loader.Core first (real dependency
ordering instead of solution-file-order luck) and (b) automatically copies
`GLSense.Loader.Core.dll` into Addin.Core's own bin output. This means Addin.Core's own
`$(TargetDir)` now already contains everything the zip needs, with no staging/merging of
two separate projects' bin folders required.

**Changed:**
- `GLSense.Addin.Core\post_build.cmd` - removed the entire "STEP 1: Copy to deployment
  location" block (all four `xcopy`s into `Versions\%VERSION%\`) and the now-unused
  `DEPLOY_ROOT` variable. The zip step (formerly zipping
  `%DEPLOY_ROOT%\Versions\%VERSION%\`, which no longer gets populated by this script at
  all) now zips `%CORE_BIN_DIR%` directly - Addin.Core's own build output, which
  (thanks to the new `ProjectReference`) already includes `GLSense.Loader.Core.dll`.
  Renamed the old `VERSION`/`v11.1.0`-style variable usage down to just
  `FILE_VERSION` (e.g. `11.1.0`, no `v` prefix) since the `Versions\vX\` folder-naming
  concern this script used to care about doesn't exist here anymore - `v{FILE_VERSION}`
  is still used for the published zip's filename (`v11.1.0.zip`), matching the naming
  convention asked for earlier.
- `GLSense.Loader.Core\post_build.cmd` - reduced to a no-op stub with a comment header
  explaining why (points at Addin.Core's script as where deployment actually happens
  now). Left the `<PostBuildEvent>` wiring in the `.csproj` in place in case a
  Loader.Core-specific post-build step is needed again later, rather than removing the
  mechanism entirely.

### 16.1 The Reload button also had to change

`RibReload_OnClick` -> `ReloadAddinCore()` (`GLSense\AddinModule.cs`) previously just
called `loader.Load(GlobalsEx.Context)` again, reusing whatever `GlobalsEx.Context
.Version` was set to from the last successful load. Since post-build no longer deposits
fresh DLLs into `Versions\vX\` directly, leaving this unchanged would have made Reload
silently keep reloading stale code forever after a rebuild - the whole point of the
button (test your Addin.Core changes without restarting Excel) would have quietly
stopped working.

**Fix**: `ReloadAddinCore()` now calls `new UpdateBootstrapper().ResolveVersionToLoad
(GlobalsEx.Context)` again, between step 3 (unload the old AppDomain) and step 4 (load
the new one) - same call `AddinModule_OnRibbonLoaded` makes at Excel startup (15.1). If
it resolves `null` (no usable local install and the host unreachable), Reload now shows
an error and aborts rather than proceeding with a stale/missing version.

**Real operational requirement this creates, not a bug**: because `GLSense
.LocalUpdateHost`'s published manifest gets a fresh UTC `releaseDate` on every build
(14.4's "known accepted side effect", still true), `UpdateBootstrapper` will see a
"newer" remote release almost every time Reload or Excel-startup runs after a rebuild -
meaning **`GLSense.LocalUpdateHost.exe` must be running** for a rebuild to actually reach
either Excel startup or the Reload button now. If it isn't running, both paths silently
fall back to whatever's already extracted in `Versions\vX\` (by design - `Update
Bootstrapper`'s own "never block on a network hiccup" behavior from 15.1) - which will
look exactly like "my code changes aren't showing up" if the host is forgotten. This is
the single most important new habit for local dev iteration going forward: **start
`GLSense.LocalUpdateHost.exe` before opening Excel, and leave it running.**

**UPDATE - superseded by section 17**: the paragraph above describing
`GLSense.LocalUpdateHost.exe` as a required running process is no longer accurate -
that project and the whole remote-check step were removed (real connection failures
during testing, logged in 17). The rest of this subsection (`ReloadAddinCore()` now
re-running `UpdateBootstrapper` before reloading) is still exactly correct and
unaffected - `UpdateBootstrapper.ResolveVersionToLoad` just no longer has a network
branch to fail, so Reload now works purely off whatever's in the Manifest folder.

### 16.2 Zip excludes *.pdb - they're dead weight in the download

User asked why `*.pdb` (debug symbol) files were being zipped and published at all -
they aren't needed to run the add-in, just unnecessary size in the download. The
original one-line `Compress-Archive -Path '%CORE_BIN_DIR%\*'` zipped the whole bin
output indiscriminately.

**Fix**: `GLSense.Addin.Core\post_build.cmd` now mirrors `%CORE_BIN_DIR%` into a small
temp staging folder first (`xcopy /Y /E /I /EXCLUDE:<generated exclude-list file
containing ".pdb">`), preserving the `x86\`/`x64\`/`de\`/`runtimes\` subfolder structure,
then zips the staging folder instead of `%CORE_BIN_DIR%` directly - `Compress-Archive`
has no clean built-in way to exclude a pattern while zipping a whole folder without
either flattening the subfolder structure (piping filtered `FileInfo` objects into it
does this) or hand-rolling per-file compression, so a filtered copy first was the
reliable option. Both the exclude-list file and the staging folder are deleted after the
zip is created.

**Not a two-project merge** (that concern - `GLSense.Loader.Core.dll` needing to be in
the zip - was already solved in 16 via the `ProjectReference` addition, so `%CORE_BIN_DIR
%` alone already has everything needed). This staging step is single-source and exists
solely for the `.pdb` filter.

**Local debugging is unaffected**: this only changes what's inside the *published* zip.
The original `.pdb` files in `%CORE_BIN_DIR%` (i.e. `GLSense.Addin.Core\bin\%CONFIG%\`)
are untouched, so attaching a debugger / breakpoints in Visual Studio during local
development still works exactly as before.

### 16.3 Not independently verified in this environment

Same caveat as 15.5 - no Windows/MSBuild/.NET Framework runtime available here. The
`ProjectReference` addition, the rewritten `post_build.cmd` (particularly zipping
`%CORE_BIN_DIR%` directly and confirming `GLSense.Loader.Core.dll` actually lands there
via the new reference), and the `ReloadAddinCore()` change all need a real clean rebuild
+ a real Reload-button click to confirm before being trusted.

- **Status**: implemented, not yet rebuilt/tested by the user.

## 17. Local-host removed - back to a folder-only test flow

User hit `UpdateBootstrapper`'s "no local install and remote unreachable" error in a real
run (`WebException: Unable to connect to the remote server` - i.e. `GLSense
.LocalUpdateHost.exe` wasn't running). Rather than keep debugging the "remember to start
a separate console app" workflow, the user's call: **remove the local-host/HTTP path
entirely** and go back to the simplest possible mechanism - post-build drops a zip +
manifest.json directly into the real, local `Manifest` folder; `UpdateBootstrapper` sees
both and extracts. This is explicitly a **temporary simplification for testing** ("once
testing is completed we will come back to real-time development") - the online/remote
tier from section 15 is expected to return later, informed by whatever's learned here.

**Removed entirely:**
- `GLSense.LocalUpdateHost` project - deleted (`Program.cs`, its `.csproj`, `App.config`,
  `Properties\AssemblyInfo.cs`, `wwwroot\`) and removed from `GLSense.sln` (the `Project`
  entry and its 4 `ProjectConfigurationPlatforms` lines). Deleting the physical files
  required `mcp__cowork__allow_cowork_file_delete` (a plain `rm -rf` failed with
  "Operation not permitted" on this mounted folder) - granted once, then the delete
  succeeded.
- `UpdateBootstrapper.cs`'s entire remote branch: the `RemoteManifestUrl` constant,
  `CheckRemoteAndUpdateIfNewer`, `DownloadAndAdopt`, `DownloadZipAndAdopt`, the
  `RunSync<T>` deadlock-safe-HTTP helper, and the `System.Net.Http`/`System.Threading
  .Tasks`/`GLSense.Shared` (for `VersionParser`) usings that only existed to support them.

**`UpdateBootstrapper.ResolveVersionToLoad` is now a strictly 3-branch, folder-only
decision tree** (no network branch at all):
1. Manifest folder missing -> `null` (defensive, same as always).
2. Manifest folder has both `manifest.json` and a `.zip` -> extract into
   `Versions\V{version}\`, delete the zip, adopt. **This is now the only way a version
   ever gets installed or updated.**
3. Manifest folder has only `manifest.json` -> if `Versions\V{version}\` already has
   DLLs, use them; otherwise `null` - there's no remote fallback left to try.

**`GLSense.Addin.Core\post_build.cmd` rewritten again**: STEP 2 no longer publishes to
`GLSense.LocalUpdateHost\wwwroot\GLSense\` (that path no longer exists) - it now writes
directly into the REAL, local `%LOCALAPPDATA%\...\GLSense_Logs_New\Manifest\` folder:
`v{FILE_VERSION}.zip` (same staged, `.pdb`-excluded zip as before - the zip-building
mechanics from 16.2 are unchanged, only the destination moved) and an overwritten
`manifest.json` (`downloadUrl` is now always empty - nothing downloads this locally, the
zip sits right next to it). The `if not exist "%MANIFEST_DIR%" mkdir` here is a
**deliberate, explicitly-temporary override** of section 14.5's "build shouldn't create
`GLSense_Logs_New` folders, `PathProvider.cs` owns that" rule - scoped only to this
folder, only for this local testing setup, called out in the script's own header
comment so it doesn't get mistaken for a regression of 14.5 later.

**What did NOT need to change**: `AddinModule_OnRibbonLoaded` and `ReloadAddinCore`
(`GLSense\AddinModule.cs`) - both already just call `UpdateBootstrapper
().ResolveVersionToLoad(...)` and check for `null`, with no awareness of *how* that
method resolves a version. `PathProvider.Refresh()`/`WriteManifest()` (15.2) - left in
place as generically useful primitives even though nothing currently calls
`WriteManifest` (tier 2's already-correct local `manifest.json` never needs rewriting
after an extraction - it was already describing the version that just got installed).
`GLSense.Loader.Core\post_build.cmd` - already a no-op stub from section 16, still
accurate, no change needed.

**Net effect on the local dev loop**: rebuild `GLSense.Addin.Core` -> a fresh zip +
manifest.json land in the Manifest folder automatically -> restart Excel (or click
"Reload Add-in") -> `UpdateBootstrapper` extracts and loads it. No separate process to
remember to start, no network call, no port to worry about.

- **Status**: implemented, not yet rebuilt/tested by the user.

---

## 18. Journal drilldown (`DD_JL.cs`): "Multi Select" broken by parsing only the last row (fixed in **both** AIPowered and FinalWorkingCode)

User-reported bug, found in both codebases: `DrilldownJl.Journal_DrillDown`
(`Drilldowns\DD_JL.cs`) builds the actual drilldown payload correctly (`BuildDrilldownList`
iterates every selected row and adds one `JournalsQuerySubmit` per row to the list sent to
the server - that part was never broken), but the separate `consolidated`/`jobName` string
sent alongside the payload was built like this, unconditionally:

```csharp
string consolidated = BuildConsolidatedObject(worksheetName, journalsAddress, _ddType,
    BuildMultiStringSafe(lastValue, lastJournalValues));
```

`lastValue`/`lastJournalValues` are `BuildDrilldownList`'s `out` parameters - they hold
only the LAST cell processed in its `foreach (Range loopCell in journalsRange.Cells)`
loop, overwritten every iteration. So whenever more than one row was selected ("Multi
Select"), the jobName string was built entirely from one arbitrary row's field values
(period/ledger/currency/etc.) as if it were the only row - misleading at best, and exactly
the "parsing the last value... breaks the existing functionality" symptom the user
described.

The correct pattern already existed twice elsewhere in this same subsystem, just never
applied here:
- `DrilldownBl.GetDrilldownTitle` (`DD_BL.cs`): `if (totalCount >= 2) return "Multi
  Select.";` - skips per-value parsing entirely once more than one cell is selected.
- `DrilldownSl.Subledger_DrillDown` (`DD_SL.cs`, **already correct, no fix needed
  there**): `string? multiString = strBuilder.Count >= 2 ? "Multi Select" :
  strBuilder.ElementAtOrDefault(0);` - same idea, one line.

**Fix** (`DD_JL.cs`, `Journal_DrillDown`): compute `multiString` conditionally instead of
unconditionally calling `BuildMultiStringSafe` on the last row's values:

```csharp
string multiString = selectedCount >= 2
    ? "Multi Select."
    : BuildMultiStringSafe(lastValue, lastJournalValues);

string consolidated = BuildConsolidatedObject(worksheetName, journalsAddress, _ddType, multiString);
```

Also cleaned up `BuildWorksheetName` (same file): it took `lastValue`/`lastJournalValues`
params and called `BuildMultiStringSafe` on them in its `else` branch purely to assign the
result to a local that was then discarded (`_ = multiString;`) - dead code, likely a
leftover from an earlier refactor. Simplified its signature to just
`BuildWorksheetName(Excel.Worksheet sheet, int selectedCount)`, dropping the unused
params/dead computation; its actual logic (append `" +"` to the worksheet name suffix when
`selectedCount >= 2`, otherwise don't) was already correct and unchanged.

Applied identically to `GLSense.Addin.Core\Drilldowns\DD_JL.cs` (AIPowered) and
`GLSense\Drilldowns\DD_JL.cs` (FinalWorkingCode) - user explicitly reported this as a bug
in both codebases. `DD_SL.cs` was checked in both codebases per the user's request
("Also same is applicable for DD_SL.cs if needed update here also") - it already has the
correct `Count >= 2 ? "Multi Select" : ...` pattern in both, so **no change was needed
there**.

- **Status**: implemented in both codebases, not yet rebuilt/tested by the user.

---

## 19. GLAbout: version/build date wired to manifest.json, always-local timestamps, clearer instance-compatibility logging (AIPowered-only)

Three related requests in one pass, all scoped to AIPowered - GLAbout is a manifest-
driven feature that doesn't exist in FinalWorkingCode (which hardcodes
`AppConstants.DefaultVersion`/`DefaultCommitDate` instead).

### 19.1 Build Date was always blank - `Context.ReleaseDate` was never actually set

`GLAbout.SetVersionAndBuildDateText()` has always read `ServiceLocator.Version` /
`ServiceLocator.ReleaseDate` (`IGLSenseContext.ReleaseDate` has existed since section 14),
but nothing anywhere in the codebase ever assigned `Context.ReleaseDate` - only
`Context.Version = resolvedVersion` was ever set (`GLSense\AddinModule.cs`,
`AddinModule_OnRibbonLoaded` and `ReloadAddinCore`). So the About window's "Build Date"
line was always blank/`"Unknown"` in every session across this whole engagement.

**Fix**: right after each `GlobalsEx.Context.Version = resolvedVersion;` line in both
methods, added `GlobalsEx.Context.ReleaseDate = GlobalsEx.Context.Paths?.LatestReleaseDate;`
(+ a debug log of both values). `Paths.LatestReleaseDate` is the exact manifest.json entry
`UpdateBootstrapper` just used to resolve `resolvedVersion` (same object, see 19.3 below
for why that's now guaranteed fresh), so Version and ReleaseDate are always describing the
same manifest entry.

### 19.2 manifest.json's `releaseDate` is now always local time, never UTC

`GLSense.Addin.Core\post_build.cmd` wrote `releaseDate` via
`[DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ')` - UTC, with a trailing `Z` (Zulu/UTC
marker). Per request, changed to `[DateTime]::Now.ToString('yyyy-MM-ddTHH:mm:ss')` - local
time, and the misleading `Z` suffix dropped (keeping it while writing local time would
have been actively wrong, not just imprecise). `PathProvider.CreateDefaultManifestFile()`
(the seed manifest written the very first time no `manifest.json` exists yet) was already
using `DateTime.Now` (local, correct), but a different format (`"dd-MMM-yyyy"`, date-only)
- aligned it to the same `"yyyy-MM-ddTHH:mm:ss"` shape so every manifest.json writer in the
codebase now produces one consistent, parseable, always-local format.

### 19.3 `UpdateBootstrapper` now refreshes the manifest cache before reading it

Discovered while wiring 19.1: `PathProvider.LatestVersion`/`LatestReleaseDate` are cached
`static` fields, only re-parsed from disk when `Refresh()`/`InitializeVersion()` runs (the
constructor calls it once). The `PathProvider` instance behind `GlobalsEx.Context.Paths` is
created exactly once, in `GLSenseContext`'s constructor, at `AddinModule_OnRibbonLoaded`
time. On a manual Reload (`RibReload_OnClick` -> `ReloadAddinCore`), if the user rebuilt
`GLSense.Addin.Core` in between (a very normal thing to do - that's the whole point of the
Reload button), a fresh `manifest.json` with a new version/releaseDate would already be
sitting on disk, but `ExtractLocalZipAndAdopt`'s `paths.LatestVersion` read would still
return the STALE value cached at Excel startup - meaning Reload could adopt/report the
wrong version and (now) the wrong build date too.

**Fix**: `UpdateBootstrapper.ResolveVersionToLoad` now calls `paths.Refresh()` as the very
first thing in its `try` block, before any `Directory.Exists`/`File.Exists`/`Latest*` reads
- guarantees every subsequent read in that method (and, transitively, whatever
`AddinModule.cs` copies into `Context.Version`/`Context.ReleaseDate` right after) reflects
whatever is actually on disk at that exact moment, not a startup-time snapshot. Cheap and
idempotent (`Refresh()` just re-parses the JSON), no behavior change for the common case
where nothing changed between checks.

### 19.4 GLAbout displays the build date in a friendly, parsed format

`SetVersionAndBuildDateText()` now runs `ServiceLocator.ReleaseDate` through a new
`FormatBuildDate()` helper: parses the local `"yyyy-MM-ddTHH:mm:ss"` string with
`DateTimeStyles.None` (deliberately NOT `AssumeUniversal`/`AdjustToUniversal` - it's
already local, parsing should not shift it again) and re-formats as
`"dd-MMM-yyyy hh:mm tt"` (matches FinalWorkingCode's `AppConstants.DefaultCommitDate`
date style, `dd-MMM-yyyy`, with an added time component since build times matter for this
hot-reload dev loop). Falls back to showing the raw string as-is (not "Unknown") if it
doesn't parse, so a legacy/unexpected manifest value is still visible rather than hidden.

### 19.5 Clearer, categorized logging in `CheckInstanceCompatibility`/`CheckUrlCompatibility`

Per request: logs should clearly say *why* an instance check failed - not reachable,
generic error, security issue, or certificate error - instead of one generic bucket.
Previously, `CheckUrlCompatibility`'s `HttpRequestException` catch logged everything as
`"Network error for {url}: ..."` regardless of whether the real cause was a DNS/connection
failure or a TLS/certificate rejection (`StrictCertificateValidator.Validate` already logs
detailed chain-status lines when it rejects a cert, but the outer exception handler here
never connected its own log line to that same category).

**Fix**: added `LogInstanceCheckFailure(url, HttpRequestException ex)` - walks the
exception's `InnerException` chain to the root cause and logs one clearly-labeled line:
- `AuthenticationException`/`CryptographicException`, or a message mentioning
  certificate/SSL/TLS/trust/authentication -> `"Certificate/security error connecting to
  {url}: ..."` (points back at `StrictCertificateValidator`'s own detailed log lines).
- `SocketException` -> `"Instance not reachable at {url}: {SocketErrorCode} - ..."`.
- anything else -> `"Network error connecting to {url}: ..."` (previous generic message,
  kept as the final fallback).

Also split the existing `TaskCanceledException` catch: a genuine timeout now logs
`LogError("Instance not reachable (request timed out) for {url}...")`, while an explicit
`CancellationToken`-driven cancellation (`ex.CancellationToken.IsCancellationRequested`)
logs `LogWarn("...was cancelled...")` instead - a user-cancelled check isn't the same thing
as an unreachable instance. The final catch-all now includes `ex.GetType().Name` in its
message (`"Unexpected error checking instance {url}: {TypeName}: ..."`) so even a truly
unanticipated exception type is identifiable at a glance in the log.

- **Status**: implemented, not yet rebuilt/tested by the user.

---

## 20. Regression: GLConfiguratorViewModel was baking resolved values into formulas instead of preserving References (fixed in **both** AIPowered and FinalWorkingCode)

User-reported regression, explicitly against FinalWorkingCode (and applicable to both, per
"this needs to be applicable for both code bases"): "when building any formula, the top
priority is for the references, but in GLConfiguratorViewModel it is replacing the
references with the [resolved] values."

### Root cause

`GetFieldValue(FieldBinding field)` has two very different jobs pulling in opposite
directions, and section 2.2's fix (Journal Source/Category always disabled) made it always
do the second one:
1. **Business-logic/validation** call sites (`IsJournalValidationSatisfied`, enable-state
   checks, `IsBtJournalsType`, etc.) need the field's actual CURRENT value - if
   Activity/BalanceType/CurrencyType is bound via Reference, code comparing it against
   literal tokens like `"PTD"`/`"Actual"` needs the resolved value, not a raw cell address.
   This is exactly what 2.2 fixed, and that fix is correct and still needed.
2. **Formula-building** call sites (`BuildFormulaArguments`, `GetFinalPeriodValue`,
   `GetBudgetEncumbranceValue`, `GetAccountSegments` - everything that ultimately feeds
   `WriteFormulaToCell`) need the RAW, unresolved reference when one is set, so
   `FormatFormulaArg` (which deliberately leaves a value unquoted when it contains `"!"` or
   `"$"`) writes a live cell reference into the formula instead of a hardcoded literal.
   Baking in today's resolved value here means the formula stops recalculating the moment
   the referenced cell's value changes later - silently defeating the entire point of
   letting a field be bound via Reference instead of the ComboBox.

2.2's fix made `GetFieldValue`'s "Step 1: Highest priority — RefValue" branch always resolve
through `GetRangeValueSafe()` and return the resolved value (falling back to the raw ref
text only if resolution fails) - correct for job #1, but every formula-building call site
in the same file also calls `GetFieldValue()`, so job #2 silently broke at the same time:
every Reference-bound field's formula argument became a quoted, hardcoded snapshot instead
of a live reference.

### Fix

Added a new method, `GetFormulaFieldValue(FieldBinding field)`, used ONLY by the formula-
argument builders: returns the raw, unresolved `field.RefValue` outright when set (Reference
wins, unresolved), and only falls through to `GetFieldValue()`'s ComboValue/multi-select/
model-property handling when `RefValue` is blank. `GetFieldValue()` itself is untouched -
every validation/business-logic call site keeps resolving references, which is still
correct there.

Switched to `GetFormulaFieldValue` at every formula-building call site in
`GLConfiguratorViewModel.cs`:
- `BuildFormulaArguments()`: Ledger, Activity, BalanceType, Currency, CurrencyType,
  ActualFlag, JournalSource, JournalCategory.
- `GetFinalPeriodValue()`: StartDate, EndDate, EndPeriod, Period (all feed
  `CombinePeriod`/the formula directly).
- `GetBudgetEncumbranceValue()`: Budget, Encumbrance.
- `GetAccountSegments()`: AccountAssignment.

Also fixed the "Periods" token inside `CollectAllFieldValues()` (the read-only Parameter
Summary panel, not the formula itself) - it already had its own explicit "prefer
references, then values" comment and calls `FormatSummaryToken` (which has the identical
"prefer Excel references (unquoted) otherwise quote literal values" contract), but was
feeding it `GetFieldValue`'s already-resolved value, so `FormatSummaryToken`'s own
`IsRealRange` check could never see a reference to prefer. Switched
StartDate/EndDate/Period/EndPeriod to `GetFormulaFieldValue` there too so the summary
actually honors its own stated contract. Every OTHER field in that same summary
(`Ledger`/`Activity`/`BalanceType`/etc.) intentionally keeps `GetFieldValue`'s resolved
value - that panel is a preview of current values for everything except Periods, which was
the one place explicitly designed to show a reference instead.

### Audit of every other "reference vs. value" formula-builder (per "check all other areas
where we are writing the format of the Excel cell")

Every other `WriteFormulaToCell`-owning ViewModel with its own `RefValue`-aware
`GetFieldValue` was checked for the same bug pattern in both codebases:
`GLGetPeriodModel.cs`, `GLGetPeriodByYearModel.cs`, `GLDailyRatesViewModel.cs`,
`GLPeriodByDateModel.cs`, `GLPeriodDetails.cs`, `GLSegmentFuncsViewModel.cs` (the last one
also has its own explicit comment block confirming the correct reference-first intent, from
the ACCOUNTTYPE work in section 13). All six already return the raw, unresolved
`refVal.Trim()` directly - none of them were ever changed to resolve-through-Excel the way
`GLConfiguratorViewModel.GetFieldValue` was in section 2.2, so **no code change was needed
in any of them** - `GLConfiguratorViewModel.cs` was the only place this regression existed,
in both codebases.

- **Status**: implemented in both codebases, not yet rebuilt/tested by the user.

---

## 21. Balance Configurator pane: focus stealing, double-click crash, and segment-window resize-on-add (all AIPowered-only)

User report (paraphrased from garbled speech-to-text): with the Balance Configurator task
pane open, (a) typing into an Excel cell types into the pane's own controls instead, (b)
double-clicking a balance-formula cell throws an exception and clears the pane's data
instead of refreshing it, and (c) opening GLSegmentManager and adding values to the right
grid visibly resizes the window on every add, when it should only size once at load. Root
causes and fixes below - all three are independent bugs discovered together.

### 21.1 Keyboard focus stealing from Excel cells

**Architecture**: the Balance Configurator pane is not a normal WPF-hosted-in-WinForms
control. `GLSense.Addin.Core.Views.ConfiguratorPaneHost` creates a real, borderless,
top-level WPF `Window` on its own dedicated WPF thread
(`Utilities.WpfAppManager.InvokeOnWpfThread`), and only hands back its native HWND to
`GLSense\GLConfiguratorPane.cs` (a WinForms `ADXExcelTaskPane`), which then Win32
`SetParent`s that HWND into itself, rewrites its window style bits
(`WS_POPUP`->`WS_CHILD`), and keeps it sized via `MoveWindow`. To make Tab/keyboard
navigation flow into this reparented content at all, `GLConfiguratorPane.EmbedContent()`
calls `AttachThreadInput` between Excel's own main UI thread and Addin.Core's dedicated
WPF thread.

**Root cause**: `AttachThreadInput` merges which window is considered "focused" across the
two attached threads, but does nothing to hand focus back to Excel when the user clicks a
worksheet cell - once the WPF pane content takes Win32 keyboard focus, it simply stays
there, so keystrokes meant for the Excel cell go to whichever pane control last had focus.

**Fix** (`D:\SQLLite_Test\AIPowered\GLSense\GLSense\AddinModule.cs`): added a `SetFocus`
P/Invoke declaration, and inside the existing `adxExcelAppEvents1_SheetSelectionChange`
handler's `if (blpane != null && blpane.Visible)` block (the same block that already calls
`RelaunchPane()`/`ResetPaneReference()` to keep the pane synced to the active cell), added
an unconditional `SetFocus(excelHwnd)` call using `GlobalsEx.Context?.ExcelHandle`. This
runs on the exact same thread `EmbedContent()` originally attached via `AttachThreadInput`,
so it reliably wins the focus hand-back.

- **Status**: implemented (AIPowered only). Reasoned fix grounded in well-documented Win32
  `AttachThreadInput` behavior, but not yet empirically verified against a live repro (no
  live Excel session available in this environment) - flag for the user to specifically
  confirm typing into cells works correctly with the pane open.

### 21.2 Double-click / selection-change cross-thread crash while pane is open

**Repro path from the log** (`GLSense_Logs_22-Jul-2026.log`): selecting a cell while the
Configurator pane is already visible re-invokes `GLBalanceConfigurator.ReLoadConfigurator`
via `adxExcelAppEvents1_SheetSelectionChange`'s "keep pane synced to active cell" logic (the
same block touched in 21.1). Unlike the pane's *initial* open, this re-entry path's `await`
chain is not guaranteed to resume back on the WPF UI thread - this project's WPF host does
not reliably install a `DispatcherSynchronizationContext` (documented in sections 2.4/2.5),
so continuations can land on an arbitrary ThreadPool thread.

**Crash**: `GLConfiguratorViewModel.ProcessSingleLedger` (and structurally identical
methods) mutate `GenericLedgerModel.IsSelected` via reflection
(`GetType().GetProperty("IsSelected").SetValue(...)`) to drive multi-select Ledger state.
This synchronously fires `PropertyChanged` -> `Ledger_PropertyChanged` ->
`UpdateParameterSummary()` -> a WPF `DependencyObject.SetValue` call. When that chain runs
off the UI thread (i.e. during this re-entrant reload), it throws
`InvalidOperationException: The calling thread cannot access this object because a
different thread owns it` inside `Dispatcher.VerifyAccess()` - confirmed by the exact stack
trace in the log (`ProcessSingleLedger` -> `HandleLedgerValue` -> `ProcessLedgerFieldAsync`
-> `ApplyFormulaParamsAsync` -> `LoadConfiguratorAsync` -> `ReLoadConfigurator`). The
unhandled exception is what aborts the reload and leaves the pane's data cleared.

**Fix** (`GLSense.Addin.Core\ViewModels\GLConfiguratorViewModel.cs`): wrapped every
previously-unguarded reflection-based `IsSelected` mutation block in
`await _dispatcher.InvokeAsync(...)`, matching the pattern already established (and
documented in sections 2.4/2.5) for `SetLedgerField`:
- `ProcessEmptyValue()` - the "reset all Ledgers' IsSelected to false" loop.
- `ProcessMultipleLedgers(string value)` - the reset + name-matching + multi-select block.
- `ProcessSingleLedger(string value)` - the reset + name-matching + single-select block
  (captures the matched ledger name in an outer local so the follow-up `SetLedgerField`
  call can branch on it after the dispatched block completes).
- `ProcessEncumbranceField(...)` - the same `EncumbranceModel.IsSelected` reflection
  pattern, in both its multi-select (`;`-delimited) and single-select branches (its
  pre-existing "reset to false" loop was already correctly wrapped; only the
  match-and-select part was missing the wrap).

Audited (via grep for `isSelectedProp`/`GetProperty("IsSelected")`) for any other
unwrapped call site: `SetLedgerField` was already fully wrapped, and the generic
`ApplyRefHelper<T>` static helper is only ever invoked directly from WPF UI events (a
different, always-on-UI-thread code path), so it was deliberately left untouched.

- **Status**: implemented, AIPowered only (per the bug report's explicit scope). Not yet
  ported to FinalWorkingCode - not requested.

### 21.3 GLSegmentManager (and GLSegmentRef/GLSegmentValues) resizing on every grid item add

**Root cause**: all three master-detail segment picker windows
(`GLSegmentManager.xaml.cs`, `GLSegmentRef.xaml.cs`, `GLSegmentValues.xaml.cs`) construct a
shared `SegmentSelectorViewModel` and wire an identical
`DataLoadedAction = () => { ForceSizeToContentResettle(); PumpDispatcherFrame(); }` lambda,
originally meant to fire once after the initial async load populates the (otherwise empty)
grids - see sections 1.4b/1.4c. But `DataLoadedAction` is invoked unconditionally from
`SegmentSelectorViewModel.UpdatePagingAndGrid()`, which is ALSO the shared choke point that
`SelectedItemsRight`'s property setter funnels through on every interactive add/remove to
the right-hand grid - not just the initial load. `SegmentSelectorViewModel`'s own comment
assumes this is a "cheap no-op" on later invocations, but for these windows the right grid's
row count genuinely changes the window's `SizeToContent`-measured size, so every add/remove
was triggering a real, visible resize.

**Fix**: rather than changing the shared ViewModel (which all three windows depend on),
added a `private bool _hasResettledAfterInitialLoad;` guard field to each of the three
Views, and changed each one's `DataLoadedAction` lambda to check-and-set that guard before
calling `ForceSizeToContentResettle()`/`PumpDispatcherFrame()`, so the resettle now only
ever fires once, on the first population after load:

```csharp
DataLoadedAction = () =>
{
    if (_hasResettledAfterInitialLoad) return;
    _hasResettledAfterInitialLoad = true;

    ForceSizeToContentResettle();
    PumpDispatcherFrame();
}
```

Applied identically to all three: `GLSegmentManager.xaml.cs`, `GLSegmentRef.xaml.cs`, and
`GLSegmentValues.xaml.cs` (the latter is `SizeToContent="Manual"` with a fixed width, so the
bug was less visible there, but the same guard was added for consistency since it shares
the exact same ViewModel/lambda pattern).

- **Status**: implemented, AIPowered only (these windows don't exist in FinalWorkingCode in
  this form). Not yet rebuilt/tested by the user.

---

## 22. Three usability/messaging bugs: Insert wording, masked Segment-Function validation messages, missing no-balance-formula guard on Reset (all fixed in **both** AIPowered and FinalWorkingCode)

### 22.1 "Please add values before clicking OK" on screens with no OK button

`GLSegmentValues.xaml.cs` and `GLRollerGroups.xaml.cs` (both codebases) validate that at
least one item was added to the right-hand grid before writing to Excel, but the warning
text said "...before clicking OK." - these windows only have an **Insert** button
(`btnOK`'s `Style="{StaticResource InsertButtonStyle}"` - the field/handler names are
legacy, the visible button says "Insert"), so the message was actively misleading. Changed
the wording to "No items added. Please add values before clicking Insert." in all 4 files
(`GLSegmentValues.xaml.cs`/`GLRollerGroups.xaml.cs` x 2 codebases).

- **Status**: implemented in both codebases, not yet rebuilt/tested by the user.

### 22.2 Segment Functions: specific mandatory-field messages were being overwritten by a generic "Failed to write formula to cell."

**Root cause**: `GLSegmentFuncsViewModel.WriteFormulaToCell` (shared by all formula modes
on the single `GLSegmentFunctions` view - ENABLEDFLAG/SUMMARYFLAG/DESCRIPTION/NEXTSEGMENT/
PREVIOUSSEGMENT/DFF/ACCOUNTTYPE) already had a `ValidateMandatoryFields()` check that raises
a specific message via `ShowWarningAction` for each missing required field ("Segment name is
mandatory.", "Segment value is mandatory.", "Attribute is mandatory for DFF formula.") and
returns `false`. But `GLSegmentFunctions.xaml.cs`'s `FormatAndWriteCell` had an
unconditional `else` branch that ran immediately afterward on any `false` return: it called
`AppOverlayControl.ShowWarning("Failed to write formula to cell.")` regardless of what
`WriteFormulaToCell` had already shown - overwriting the specific, correct message in the
shared toast control with a useless generic one. The user only ever saw the generic message
no matter which field was actually missing.

**Fix**: removed the redundant generic `ShowWarning` call from the `else` branch in both
codebases' `GLSegmentFunctions.xaml.cs` (kept the debug log line) - `WriteFormulaToCell`
already raises the correct, specific message on every one of its failure paths (both
`ValidateMandatoryFields`'s missing-field messages and the catch block's actual-exception
message), so the View no longer needs to (and must not) show a second one.

**Also added**: `ValidateMandatoryFields()` never checked `LedgerField` even though
`FormulaParameters()` always appends the ledger value as a formula argument - so leaving
Ledger unselected silently wrote a formula with an empty ledger argument instead of
warning. Added a `"Ledger is mandatory."` check (both codebases), ordered first to match
the UI's top-to-bottom field order (Ledger, Segment Name, Segment Values, Attributes).

Confirmed the "booleans are not mandatory" part of the request needs no code change: the
Next/Previous Parent/Child checkboxes and the Description "parent value" checkbox
(`IsParentChecked`/`IsChildChecked`/`IsParentValueChecked`) were never validated as
required and still aren't - they're optional flags, not mandatory selections.

- **Status**: implemented in both codebases, not yet rebuilt/tested by the user.

### 22.3 Reset Worksheet/Workbook silently "succeeds" on a sheet/workbook with no balance formulas

**Root cause**: `AddinEntry.ResetBalances` (AIPowered) / `AddinModule.ResetBalances`
(FinalWorkingCode) - backing `RibClearSheet`/`RibClear` - only ever checked for broken
workbook links before proceeding straight to `BalancesReset(...)` for the target sheet(s).
Unlike `BalanceRefresh.ExistsBalanceFormulasAsync` (AIPowered, already guards both Sheet and
Book Refresh/Snapshot) and `ValidateHighlightPreconditions` (FinalWorkingCode, guards the
Highlight feature), Reset never called `CommonFunctions.BalanceFormulaExists` at all, for
either Sheet or Book scope - so resetting a sheet/workbook with no balance formulas just
silently did nothing, with no feedback to the user.

**Fix**: added the identical guard to `ResetBalances` in both codebases, right after the
broken-links check and before the actual reset loop - for `resetType == "Sheet"`, checks
`CommonFunctions.BalanceFormulaExists` on the active sheet only; for `"Book"`, checks it
across every worksheet in the active workbook (matching `ExistsBalanceFormulasAsync`'s own
Sheet-vs-Book branching). If none exist, shows `"No balance formulas found in worksheet
\"{name}\"."` / `"...workbook \"{name}\"."` and returns without touching
`BalancesReset` at all.

- **Status**: implemented in both codebases, not yet rebuilt/tested by the user.

---

## 23. Refresh/Reset: move precondition checks before the progress/wait window appears (both codebases)

Follow-up to section 22.3. The precondition checks were correct in what they checked, but
ran in the wrong place relative to the progress/wait window - the user would see a window
flash up only to be immediately dismissed by an error/warning message. Reordered so the
window only ever appears once every precondition has already passed.

### 23.1 Sheet/Book Refresh (and Snapshot, which shares the same code path)

`BalanceRefresh.RefreshBalancesInternalAsync` (both codebases) used to run in this order:
`InitializeAsync` -> `CreateAndShowProgressWindow` -> `InitializeProgressWindowAsync` ->
`ValidateWorkbookIsSavedAsync` -> `ValidateNoBrokenLinksAsync` -> (snapshot path prompt) ->
`ValidateBalanceFormulasExistAsync` -> proceed. Moved `ValidateWorkbookIsSavedAsync` and
`ValidateBalanceFormulasExistAsync` to run immediately after `InitializeAsync`, BEFORE
`CreateAndShowProgressWindow` - so the window is only created once both "is the workbook
saved" and "do balance formulas exist" have already passed. `ValidateNoBrokenLinksAsync` and
the snapshot-path prompt were left exactly where they were (after the window appears) -
only the workbook-saved and balance-formulas-exist checks were explicitly called out for
reordering. Both validators internally call `MessageProgressWindowAsync`, which is already a
safe no-op when `Win` is still null (its own null-check), so no other change was needed to
make them safe to call pre-window.

Since `RefreshingBalancesAsync("Snapshot", "Sheet"/"Book")` (RibSnapWorksheet/RibSnapWorkbook)
routes through this same `RefreshBalancesInternalAsync` method (only the separate, still-
unwired `SubmitSnapAsync`/`SubmitSnapshotInternalAsync` "submit to server" path does not),
this reorder applies to Snapshot as well as plain Refresh, for both Sheet and Book scope.

### 23.2 Sheet/Book Reset

`AddinEntry.ResetBalances` (AIPowered) / `AddinModule.ResetBalances` (FinalWorkingCode) -
which already gained a balance-formulas-exist guard in section 22.3 - had that guard placed
AFTER `CommonMethods.DisableExcelSettings()` and the wait window's creation, so a
"Reset Balance Formulas" window still flashed up right before the "no balance formulas
found" warning. Moved the balance-formulas-exist check to the very first thing in the
method (before `AppState.Instance.ResetFormulas = true`/`DisableExcelSettings()`/window
creation), showing the warning directly via `CommonFunctions.GLSenseMessage` (no wait window
exists yet to close first) and returning immediately if formulas don't exist. The
broken-links check remains exactly where it was (after the window appears), matching how
23.1 left `ValidateNoBrokenLinksAsync` alone for Refresh.

- **Status**: implemented in both codebases (23.1 and 23.2), not yet rebuilt/tested by the
  user.

---

## 24. Four more user-reported bugs: GLSegmentManager resize (real fix this time), double-click drilldown crash, popup mouse-wheel scrolling, Currency default (all AIPowered-only)

### 24.1 GLSegmentManager still resizing on every left-to-right grid move (section 21.3's fix was incomplete)

Section 21.3's `_hasResettledAfterInitialLoad` guard on `DataLoadedAction` was a real fix for
its own narrow problem (an extra manual `ForceSizeToContentResettle()`/`PumpDispatcherFrame()`
call firing on every grid mutation) but it could never have fixed the user-visible symptom,
because it doesn't touch the actual root cause: this window's `SizeToContent="WidthAndHeight"`
re-measures itself automatically on every layout pass regardless of any manual resettle call.
The real cause: `GLSegmentManager.xaml`'s "Dual DataGrids" `Border` (`Grid.Row="3"`, which sits
in a `Height="*"` row that collapses to Auto-like behavior under `SizeToContent`) never had a
`MaxHeight`, unlike the exact same "Dual DataGrids" `Border` on `GLSegmentValues.xaml` and
`GLRollerGroups.xaml`, which both already use `MaxHeight="450"` (section 52's fix, from an
earlier session) specifically so `dgLeft`/`dgRight`'s own internal `ScrollViewer`s take over
once content exceeds that cap instead of letting the DataGrid (and therefore the window) keep
growing/shrinking with every row added or removed. `GLSegmentManager` was simply missed when
that convention was established (task #9 built it after task #52's pass, and the two were never
reconciled). Fixed by adding the identical `MaxHeight="450"` to `GLSegmentManager.xaml`'s Dual
DataGrids Border - now dgRight's row count no longer affects the window's measured size at all.

- **Status**: implemented (AIPowered only - `GLSegmentManager` doesn't exist in
  FinalWorkingCode), not yet rebuilt/tested by the user.

### 24.2 Double-click drilldown on a balance formula cell throws InvalidCastException

Log evidence (`GLSense_Logs_22-Jul-2026.log`, Context: `DrilldownBl.Balance_Drilldown`):

```
Type: System.InvalidCastException
Message: Unable to cast object of type 'System.__ComObject' to type 'Microsoft.Office.Interop.Excel.WorkbookClass'.
   at Microsoft.Office.Interop.Excel._Application.get_ActiveWorkbook()
   at GLSense.Addin.Core.Utilities.CommonFunctions.SanitizeSheetName(String raw, Workbook wb)
   at GLSense.Addin.Core.Drilldowns.DrilldownBl.BuildDrilldownInfo(Range balanceRange, String ddType)
   at GLSense.Addin.Core.Drilldowns.DrilldownBl.<Balance_Drilldown>d__48.MoveNext()
```

**Root cause**: `CommonFunctions.SanitizeSheetName(string raw, Excel.Workbook? wb = null)`
unconditionally ran `wb ??= ServiceLocator.ExcelApp?.ActiveWorkbook;` at the top of the method,
even though `wb` is only ever actually used in the empty-`raw` branch immediately below it.
Every real caller (`DrilldownBl.BuildDrilldownInfo`, reached from the `SheetBeforeDoubleClick`
chain) always passes a non-empty, already-built `raw` name, so that fetch ran for no reason on
every single call - and in this specific call path (deep in the double-click drilldown's async
chain, itself already several `await`s removed from the original Excel event), fetching
`ActiveWorkbook` fresh crosses the host<->Addin.Core AppDomain boundary via .NET Remoting
(`CrossAppDomainSink.SyncProcessMessage` in the stack trace) and threw the cast exception,
aborting the whole drilldown.

**Fix**: moved the `wb ??= ServiceLocator.ExcelApp?.ActiveWorkbook;` fetch inside the
`if (string.IsNullOrWhiteSpace(raw))` branch that actually needs it, eliminating the
unnecessary (and in this call path, crash-prone) cross-domain COM fetch entirely for the
common non-empty-name case.

- **Status**: implemented (AIPowered only - the crash is specific to the AppDomain-crossing
  architecture; FinalWorkingCode has the identical eager-fetch code in its own
  `SanitizeSheetName`, same file/line, but can't reproduce this crash since it's a monolith
  with no AppDomain boundary to cross - left untouched there, not requested this round).

### 24.3 SuggestAppendComboBox popup: mouse wheel doesn't scroll the item list

**First attempt (real bug, but NOT the actual reported symptom's cause)**: `Themes/Generic.xaml`'s
`SuggestAppendComboBox` template wrapped `PART_ListBox` in its own separate
`<ScrollViewer VerticalScrollBarVisibility="Auto">`, ON TOP OF the `ListBox`'s own internal
`ScrollViewer`. Nesting a `ScrollViewer` around a control that already hosts its own is a
well-known WPF trap (outer `ScrollViewer` sees `PreviewMouseWheel` first and swallows it). This
was fixed by removing the redundant outer `ScrollViewer` (moving the themed `ScrollBar` style
onto `ListBox.Resources`), and ported to FinalWorkingCode's `Themes\Generic.xaml` too (which had
the identical nested-`ScrollViewer` bug, `MaxHeight="300"`/`"250"` instead of AIPowered's
`"240"`/`"200"`). **User then confirmed this did NOT fix the actual issue** - the real bug only
reproduces on comboboxes hosted inside the Balance Configurator's `ADXExcelTaskPane`, never on
regular windows (`GLSegmentValues`' `cmbHierarchy`, an identical control instance, scrolled
correctly the whole time) - proving the nested-`ScrollViewer` template bug, while real, was never
the (sole) cause of the user's actual symptom. See 24.3.1 below for the real root cause and fix.
The nested-`ScrollViewer` removal is still a legitimate, worthwhile fix in its own right (it
would have caused problems eventually) and was left in place in both codebases.

#### 24.3.1 Second attempt (also did not work): WPF class handler for PreviewMouseWheel

Theorized that `WM_MOUSEWHEEL` was being misdelivered to the reparented/hosting parent window
instead of the open `Popup`'s own HWND, and registered one WPF class handler for
`PreviewMouseWheel` on every `Window` via `EventManager.RegisterClassHandler`, forwarding the
wheel delta into the open popup's `ScrollViewer` whenever the event reached a `Window` unhandled.

**User confirmed this also did not fix it.** That result is itself informative: it means the
wheel message isn't reaching *any* WPF `Window`'s routed-event tunnel at all in this hosting
context - not "reaching the wrong window" as first theorized, but not entering WPF's routed-event
system anywhere. No WPF-level event handler, placed anywhere in any window, can catch a message
that never becomes a WPF routed event to begin with. This second attempt was removed rather than
left in place, since it provably does nothing.

#### 24.3.2 Third attempt (fixed the scroll bug, but caused a new regression): global low-level mouse hook

**Root cause identified**: this matches a separately, independently documented Office Add-in/VSTO
bug (WPF ComboBox popup hosted via `ElementHost` inside an Office task pane - see the Microsoft
Q&A thread "Cant select items in a WPF combobox(VSTO Addin) if they are outside the parent
window"). A WPF `Popup` normally captures the mouse (`Mouse.Capture`) while open so that
clicking/scrolling anywhere is correctly attributed to it. That capture/hit-testing mechanism is
Win32-backed and scoped to the *owning top-level window* (Excel's own main window, once the
content is embedded into its window tree) - once the popup's on-screen position extends outside
that owning window's screen rectangle, which is routine for a narrow, docked task pane's
dropdowns, capture/hit-testing for the portion outside those bounds silently breaks.
`GLSegmentValues` and every other non-task-pane window are their own independent top-level
windows, so their popups' bounds are always inside their own owning window - never affected. The
Balance Configurator's content is embedded inside Excel's window tree in both codebases
(AIPowered's HWND-reparenting bridge in `GLConfiguratorPane.cs`; FinalWorkingCode's plain
`ElementHost` in its own `GLConfiguratorPane.cs`) - exactly the case that breaks.

**Fix tried**: bypass the broken pipeline with a low-level, system-wide mouse hook
(`SetWindowsHookEx(WH_MOUSE_LL, ...)`), installed only while a popup from this control was open,
comparing the hook's raw screen coordinates against the open popup's actual on-screen rectangle
and scrolling its `ScrollViewer` directly when the cursor was over it.

**User confirmed this fixed the scroll issue, but introduced a new regression**: opening
`GLSegmentRef` (segment-value picker launched from the Balance Configurator) and clicking OK no
longer closed the window immediately - it stayed open/unresponsive until another window was
clicked - and general responsiveness felt slower. Cause: `WH_MOUSE_LL` hooks always invoke their
callback **on the thread that installed them**, and because the hook itself is global/system-wide
by Win32 design (thread-scoped installation isn't supported for the `_LL` hook types), *every*
mouse-move message on the entire desktop - not just within Excel, not just over this control - had
to round-trip through that one callback on the shared Addin.Core WPF Dispatcher thread before
Windows could continue processing it. Whenever that thread was even briefly busy (closing
`GLSegmentRef`, populating `GLAccountsRef`), mouse and redraw processing backed up system-wide -
exactly the reported symptom. Removed entirely (both codebases) - see 24.3.3 for the replacement.

#### 24.3.3 Real fix: intercept WM_MOUSEWHEEL at the WinForms task-pane host's own WndProc

The wheel message *is* being delivered natively somewhere - just not to any WPF `Window` (ruling
out attempt 24.3.1) and not in a way that requires a global hook to see (ruling out 24.3.2's
justification for going system-wide). The actual delivery point is the WinForms
`ADXExcelTaskPane` host control itself - `GLConfiguratorPane.cs` - a plain WinForms `Control`,
entirely invisible to WPF's routed-event system, which is exactly why the WPF Window class
handler (24.3.1) could never have worked no matter where it was attached.

**Fix** (`GLConfiguratorPane.cs`, both codebases): this control already overrides `WndProc` for
`WM_SIZING`/`WM_WINDOWPOSCHANGING` (the DPI-aware minimum-size enforcement). It now also catches
`WM_MOUSEWHEEL` there, decodes the screen coordinates (`lParam`) and signed wheel delta (high word
of `wParam`), and forwards them:
- **FinalWorkingCode** (monolith, no AppDomain boundary): directly into a new public static method,
  `Controls.SuggestAppendComboBox.TryScrollOpenPopupAtScreenPoint(screenX, screenY, wheelDelta)`.
- **AIPowered** (Addin.Core lives in a separate AppDomain): via a new `IGLSenseAddin` method,
  `TryScrollOpenComboBoxPopup(screenX, screenY, wheelDelta)`, implemented in `AddinEntry.cs` as a
  thin delegation to a new `ConfiguratorPaneHost.TryScrollOpenComboBoxPopup(...)`, which itself
  delegates to the same `SuggestAppendComboBox.TryScrollOpenPopupAtScreenPoint(...)`.

Both call the exact same logic previously used inside the (now-removed) hook callback - checking
whichever `SuggestAppendComboBox` instance currently has `_openInstance` set, testing the raw
screen point against that popup's actual on-screen rectangle (`FrameworkElement.PointToScreen`),
and scrolling its `ListBox`'s internal `ScrollViewer` directly if it's a hit. If something was
scrolled, `WndProc` returns without calling `base.WndProc`, swallowing the message; otherwise it
falls through exactly as before, completely unaffected.

This is a fundamentally narrower fix than the global hook: it only ever intercepts messages
already being delivered to this one specific, already-owned WinForms control, on the thread that
was already going to process them (Excel's own UI thread) - zero impact on any other window,
thread, or application, and zero risk of the input-lag regression from 24.3.2. It's also
independent of whichever window happens to be shown *inside* the task pane at any given time
(currently `GLSegmentManager` as a stand-in for `GLSegmentRef` in AIPowered - see 24.3.4) since the
fix lives at the task-pane-hosting layer, not in any specific hosted window.

- **Status**: **superseded - proven ineffective.** User confirmed the real symptom: fixing
  GLSegmentRef's focus/slow-close regression (by disabling the 24.3.2 hook and relying solely on
  this WndProc interception) caused the combobox scroll issue to resurface. That result proves
  `GLConfiguratorPane.WndProc` never actually received `WM_MOUSEWHEEL` for the popup at all - with
  the 24.3.2 hook disabled, nothing caught the message, meaning this "fix" was silently dead code
  the whole time it looked like it was working (it wasn't; the 24.3.2 hook, briefly left running
  alongside it during testing, was doing all the actual work). Removed entirely from both
  codebases (the `WM_MOUSEWHEEL` `WndProc` branch, the `IGLSenseAddin.TryScrollOpenComboBoxPopup`
  method, and its `ConfiguratorPaneHost`/`AddinEntry` plumbing). See 24.3.5 for the real fix.

#### 24.3.4 (superseded) Note on GLSegmentManager vs. GLSegmentRef (AIPowered)

This note (originally about 24.3.3 living at the task-pane-hosting layer) is superseded along with
24.3.3 itself. Its conclusion still holds under 24.3.5, and more strongly: the real fix now lives
entirely inside `Controls\SuggestAppendComboBox.cs` in both codebases, with **no** changes to
`GLConfiguratorPane.cs`/`ConfiguratorPaneHost.cs` at all - so it is automatically independent of
which window (`GLSegmentManager`, `GLSegmentRef`, or any future replacement) is shown inside the
Balance Configurator's task pane at any given time.

#### 24.3.5 Real fix: keep the low-level hook, but run it on its own dedicated, non-blocking thread

**Diagnosis**: 24.3.2 (global `WH_MOUSE_LL` hook on the shared WPF Dispatcher thread) was the only
attempt that ever actually saw the wheel message - proven by the fact that disabling it (to test
24.3.3's WndProc interception in isolation) made scrolling stop working again entirely. So the
defect in 24.3.2 was never "hooking is the wrong approach" - it was *which thread* the hook ran
on. `WH_MOUSE_LL` hooks always invoke their callback **on the thread that installed them**, and
since low-level hooks are inherently global/system-wide by Win32 design (thread-scoped
installation isn't supported for the `_LL` hook types), *every* mouse-move message on the entire
desktop had to round-trip through that one callback on the busy, shared Addin.Core WPF Dispatcher
thread before Windows could continue - hence the GLSegmentRef slow-close/focus regression whenever
that thread was doing anything else.

**Fix** (`Controls\SuggestAppendComboBox.cs`, both codebases): install the exact same `WH_MOUSE_LL`
hook, but on its own small, dedicated, otherwise-idle background thread (`EnsureMouseHookThreadRunning`
/ `MouseHookThreadProc`) with its own native Win32 message loop (`GetMessage`/`TranslateMessage`/
`DispatchMessage` - required for any low-level hook to receive callbacks at all). This thread does
nothing else for the lifetime of the process, so Windows always finds it responsive regardless of
how busy the main WPF UI thread is - eliminating 24.3.2's regression while keeping its only
proven-effective mechanism.

Since the hook thread is *not* the WPF Dispatcher thread, it must never touch WPF
`DispatcherObject`s directly (`FrameworkElement.PointToScreen`, `ScrollViewer.ScrollToVerticalOffset`,
etc. all enforce thread affinity and would throw `InvalidOperationException` from a foreign
thread). Three-part design to work around this:
1. The open popup's on-screen rectangle is computed **on the WPF thread**, once, when the popup
   opens (`UpdateOpenPopupScreenRect`, called from `Popup.Opened` alongside the existing
   `_openInstance` tracking), and cached in a `volatile` field as a plain-data `ScreenRect`
   (primitive doubles only, not a WPF type) - safe for the hook thread to read without any
   thread-affinity concern, and without needing a lock (reference assignment is atomic).
2. The hook callback (`LowLevelMouseHookCallback`, running on the dedicated thread) does a pure
   numeric point-in-rect test (`ScreenRect.Contains`) against that cached rect - no WPF calls
   anywhere in the hit-test path.
3. Only on an actual hit does it touch WPF at all, and even then only by marshaling the scroll
   itself onto the WPF thread **asynchronously** via `Dispatcher.BeginInvoke` (`ScrollOpenPopup`) -
   the hook thread never blocks waiting for the (possibly busy) UI thread to catch up, which is
   the whole point of decoupling it onto its own thread in the first place.

`ShutdownMouseHook()` unhooks and signals the dedicated thread to exit (`PostThreadMessage` +
`WM_QUIT`, then a bounded `Thread.Join`) - wired into `AddinEntry.Shutdown()` in AIPowered (called
both at real shutdown and before every hot-reload AppDomain swap, so a stale hook pointing at an
unloaded AppDomain's delegate can never linger) and into `AddinModule_AddinBeginShutdown` in
FinalWorkingCode (a monolith with no hot-reload concept, but still good practice if the add-in is
ever disabled/unloaded without Excel closing).

- **Status**: implemented in **both** codebases, **user-confirmed resolved** - both the
  ADXTaskPane combobox scroll issue and the GLSegmentRef focus/slow-close regression are fixed
  together, with no further side effects reported. This closes out the section 24.3 saga.
  Supersedes 24.3.2, 24.3.3, and 24.3.4 (all three removed/superseded - two proven either inert or
  actively harmful, one narrowed to a note). The original nested-`ScrollViewer` template fix
  (24.3) remains in place in both codebases as a legitimate, independent fix in its own right.

#### 24.3.6 Summary (quick reference)

**Issue**: `SuggestAppendComboBox` popups (the custom autosuggest/multi-select dropdown control
used throughout the app) didn't respond to mouse wheel scrolling, but *only* when hosted inside
the Balance Configurator's `ADXExcelTaskPane` - identical instances in ordinary top-level windows
(`GLSegmentValues`, `GLRollerGroups`, etc.) always scrolled correctly.

**Root cause**: a WPF `Popup` opens as its own top-level HWND; Win32 mouse capture/hit-testing for
that HWND depends on the *owning* top-level window's screen bounds, and silently breaks once the
popup renders outside those bounds - routine for a narrow, docked task pane's dropdowns (a
separately, independently documented Office Add-in/VSTO bug: WPF ComboBox popups hosted via
`ElementHost` inside a task pane). As a result, `WM_MOUSEWHEEL` for the popup is never delivered
through any normal Win32/WPF/WinForms routing path - not to any WPF `Window`, not even to the
hosting WinForms control's own `WndProc` - and is only observable via a raw, pre-routing low-level
mouse hook (`SetWindowsHookEx(WH_MOUSE_LL, ...)`).

**Fix** (`Controls\SuggestAppendComboBox.cs`, both codebases): install that low-level hook, but on
its own small, dedicated, permanently-idle background thread (with its own native Win32 message
loop), instead of the shared WPF Dispatcher thread every other UI operation also runs on. The open
popup's on-screen rectangle is precomputed on the WPF thread and cached as plain primitives so the
hook thread's hit-test never touches WPF objects (which would throw due to thread affinity); a hit
is scrolled by marshaling onto the WPF thread asynchronously (`Dispatcher.BeginInvoke`), so the
hook thread itself never blocks. This is what avoids the earlier regression: a naive hook on the
*shared* UI thread makes every mouse-move message on the entire desktop round-trip through that
one thread before Windows can continue, which stalls input/redraw system-wide the moment that
thread is even briefly busy (e.g. closing `GLSegmentRef`) - the classic symptom being a window that
doesn't visibly close until another window is clicked. Three earlier attempts (removing a nested
`ScrollViewer` in `Generic.xaml`, a WPF `Window` class handler, and intercepting in
`GLConfiguratorPane.WndProc`) were all tried and ruled out first; see 24.3-24.3.5 above for the
full diagnostic trail.

### 24.4 Balance Configurator: Currency doesn't default to the ledger's currency

User confirmed (via clarifying question) this is a genuine bug in the existing default-currency
logic, not a request for a different concept. `ApplyDefaultSelections()` already had
`CurrencyField.ComboValue = Currencies.FirstOrDefault(c => c.CurrencyCode ==
AppState.Instance.SelectedLedger.CurrencyCode);` - but `Currencies` is loaded by
`LoadDataAsync(LedgerRecord ledger)` via `repo.GetCurrencies(cubeId, ledger.LedgerId)`, scoped
to the `ledger` PARAMETER passed into `LoadConfiguratorAsync` - a different reference than the
globally-tracked `AppState.Instance.SelectedLedger` (the ribbon's "currently active ledger",
which is not guaranteed to be the same ledger a given formula/cell's Configurator session is
actually working with). Whenever they diverged, the `FirstOrDefault` matched nothing and
`CurrencyField` was silently left blank instead of defaulting.

**Fix**: added a private field `_activeLedger` (`LedgerRecord?`), set from
`LoadConfiguratorAsync`'s own `ledger` parameter right at entry - i.e. captured from the exact
same reference `LoadDataAsync` uses to populate `Currencies` - and changed
`ApplyDefaultSelections` to match `Currencies` against `_activeLedger?.CurrencyCode` instead of
`AppState.Instance.SelectedLedger.CurrencyCode`. This guarantees the currency lookup is always
against the same ledger the `Currencies` collection was actually populated for.

- **Status**: implemented (AIPowered only). FinalWorkingCode's `GLConfiguratorViewModel.cs` has
  the exact same code (same `LoadConfiguratorAsync(bool, LedgerRecord, ...)` signature, same
  `AppState.Instance.SelectedLedger.CurrencyCode` line) and is very likely affected by the same
  latent bug, but was left untouched since not requested for both codebases this round - worth
  porting this same `_activeLedger` fix there if the same symptom is confirmed on that side too.

---

## 25. Audit: other places that could hit the same cross-AppDomain COM marshaling crash as SanitizeSheetName (AIPowered only)

Following section 24.2's fix, searched the rest of `GLSense.Addin.Core` for the same risk
shape: a COM-object-returning property (`ActiveWorkbook`/`ActiveSheet`, NOT a primitive like
`.Address`/`.Name`) fetched fresh via `ServiceLocator.ExcelApp`/an instance's own cached
`Application` reference, from code reached several `await`s deep in an async chain that
originated from an Excel event (double-click drilldown, background HTTP response handling) -
exactly the shape that threw `InvalidCastException: Unable to cast object of type
'System.__ComObject' to type 'WorkbookClass'` crossing the host<->Addin.Core AppDomain
boundary (`CrossAppDomainSink.SyncProcessMessage`) in `SanitizeSheetName`. Six confirmed
instances fixed; a handful of other `ActiveWorkbook`/`ActiveSheet` call sites were reviewed
and deliberately left alone (see "Not changed" below) because they're reached synchronously,
at the very start of a ribbon-click handler, before any `await` has happened yet - the same
risk profile as every other working call site in this codebase, not the crash-prone one.

### 25.1 DD_BL.cs / DD_JL.cs / DD_SL.cs: `HandleBackgroundProcessingAsync`'s `Names.Add`

All three drilldown classes (`DrilldownBl`/`DrilldownJl`/`DrilldownSl`) have a
`HandleBackgroundProcessingAsync(string msg)` method, reached after the drilldown's HTTP
response has already been awaited, that adds a hidden named range as a job-tracking marker
for the "launch process window to check status" follow-up. All three did
`ExcelApp.ActiveWorkbook.Names.Add(...)` - a fresh fetch, this deep in the chain, of exactly
the kind that crashed in `SanitizeSheetName`. Each of these three classes already caches a
`Workbook` reference at construction time, before any async work begins
(`BlWorbook`/`JlWorbook` via `ExcelExternalRef.ResolveRangeWithContext` in the constructor;
`DrilldownSl` has no dedicated field but keeps the same `ExternalResolveResult.Workbook`).
Switched all three to reuse that already-resolved reference instead of re-fetching, wrapped
in a try/catch that logs a warning (non-fatal) on failure, since this only adds a
supplementary tracking range - not the drilldown itself.

### 25.2 CustomDrilldown.cs: `ProcessCustomDrilldownAsync`

Fetched `ServiceLocator.ExcelApp.ActiveWorkbook` fresh to look up `CustomXMLParts` and find
the drilldown metadata "for this sheet" (`ws`, already passed in as a parameter). Switched to
`ws?.Parent as Excel.Workbook` - this both avoids the risky re-fetch AND is more correct: it
needs the workbook that actually owns `ws`, not whatever happens to be "active" by the time
this continuation runs (which can differ if focus moved to a different window during the
preceding awaits).

### 25.3 BalanceHighlighter.cs: `SelectAdaptiveBalanceRange`

Reached after two awaits from the original ribbon click (`FindAdaptiveMemoryCellsFast`, then
`SafelyCloseWaitWindowAsync` in the `finally` block). Used to fetch
`ServiceLocator.ExcelApp.ActiveWorkbook`/`.ActiveSheet` fresh just to `.Activate()` them (a
no-op if focus never moved) before selecting the found range. Switched to
`adaptiveBalanceRange.Worksheet`/`.Worksheet.Parent` - activates the sheet/workbook that
actually owns the found range instead of blindly re-fetching "whatever is active now", fixing
both the crash risk and a latent correctness gap (the old code did nothing useful if focus
*had* actually moved elsewhere, since it activated the wrong sheet/workbook before selecting).

### 25.4 DDDatatoWorksheet.cs: two independent `ActiveWorkbook` fetches per run

`DD_DatetoWorksheet()` fetched `DD_ExcelApp.ActiveWorkbook` near its start, and
`CreateCustomDrilldownXMLPart` (called later in the same run, from `ApplyFormatting`)
independently fetched it AGAIN - two separate risky cross-domain fetches for what should be
the same workbook within one drilldown-to-worksheet operation. Added a cached `_ddWorkbook`
field and changed both call sites to `_ddWorkbook ??= DD_ExcelApp.ActiveWorkbook` so the second
one reuses whatever the first one already fetched, halving the exposure per run. Left the
constructor's public contract (`DDDatatoWorksheet(Excel.Application, object, string, string,
CancellationToken, GLWaitWindow)`) untouched - it's explicitly documented in this file's own
header as preserved exactly across all 3 call sites (DD_BL/DD_JL/DD_SL), and this class
genuinely does need the currently-active workbook here (the destination for the new
drilldown sheet), not a value that could safely be swapped for a differently-scoped cached
reference the way the other fixes above could.

### Not changed (reviewed, low risk)

- `BalanceHighlighter.RibHighlight_OnClick`'s own `ServiceLocator.ExcelApp.ActiveSheet` fetch
  (line 68) - the very first Excel-touching statement of a method invoked directly and
  synchronously from a ribbon click, before any `await`. Same risk profile as
  `ResetBalances`/`DrillCellHighlighter.RibDrillCells_OnClick` and other working call sites.
- `DrillCellHighlighter.cs`'s `ActiveCell`/`ActiveSheet` fetch - same "first statement of a
  ribbon-click-triggered method" shape.
- `GLLOVs.xaml.cs`'s `ActiveWorkbook.Names.*` calls (`CreateNamedRangeAsync`/
  `DeleteNamedRangeAsync`/`NameRangeExists`) - triggered from this WPF window's own button
  clicks (already on the UI thread, not a continuation resumed from an Excel COM event
  callback), and already wrapped in try/catch with logging, matching this codebase's existing
  defensive-non-fatal convention for this kind of call.

- **Status**: all four fixes (25.1-25.4) implemented, AIPowered only (this is an
  AIPowered-architecture-specific crash class - FinalWorkingCode has no AppDomain boundary to
  cross), not yet rebuilt/tested by the user.

---

## 26. Segment Manager (`GLSegmentManager.xaml`/`.xaml.cs` + `SegmentSelectorViewModel.cs`): six layout/UX polish items from user screenshot feedback (AIPowered only - `GLSegmentManager` doesn't exist in FinalWorkingCode, only its older sibling `GLSegmentRef` does)

User sent four annotated screenshots of the Segment Manager window (opened from the Balance
Configurator's `AcctsRef_EditRequested`) with six specific complaints. All six fixed in one
pass; none required touching `GLConfiguratorPane.cs`/`GLBalanceConfigurator`/anything outside
`GLSegmentManager.xaml(.cs)`, `SegmentSelectorViewModel.cs`, and the shared
`DataGridColumnFillHelper.cs`.

### 26.1 Left DataGrid resized/re-squeezed "Is-Summary" column while scrolling

**Symptom**: window opened fine, but scrolling the left segment-values grid (`dgLeft`) made
the window resize and cut off the "Is-Summary" checkbox column.

**Root cause**: `DataGridColumnFillHelper.Refresh()` (shared by every window that uses it -
see its own header comment) computes the "Description" column's fill width, but its old
fallback - "if available space is less than the column's natural content width, leave it at
`DataGridLength.Auto`" - was the bug. Once left in `Auto` mode, a *virtualizing* `DataGrid`
column keeps re-measuring against whichever rows are currently realized in the viewport. As
the user scrolled to rows with longer `Description` text, the column silently re-grew itself
(no `SizeChanged`/`Loaded` event needed - it's a live remeasure), and since this window uses
`SizeToContent="WidthAndHeight"`, the whole window resized to match, squeezing the
fixed-width "Is-Summary" column (which sits after "Description") out of view.

**Fix**: `Refresh()` now always resolves the fill column to a concrete pixel
`DataGridLength` - clamped to a `MinFillColumnWidth` (80px) floor instead of ever falling back
to `DataGridLength.Auto`. A pinned numeric width doesn't re-measure against scrolled-in rows,
so the column (and the window) stays stable regardless of what's scrolled into view; if
content is genuinely wider than the floor, the grid scrolls horizontally instead (matching the
original fallback's intent, just bounded). This is a shared-helper fix, so it also hardens
every other window using `DataGridColumnFillHelper` (GLSegmentValues, GLRollerGroups, GLLOVs,
etc.) against the same latent failure mode, not just GLSegmentManager.

### 26.2 Is-Summary + Value columns should always be fully visible, Description gets the rest

Already effectively true structurally ("Value" and "Is-Summary" are fixed-pixel columns, 100px
and 90px) - the visible symptom was entirely explained by 26.1 above (Description silently
growing past its fair share). No separate change needed once 26.1 landed.

### 26.3 Left "Segments" panel didn't reach down to the footer (dead gap below the list) - three attempts, see 26.3.3 for the one that stuck

**Symptom** (screenshot annotated in red/green): the docked `lstSegments` panel (`Grid.Column
="0"` in the main content area) stopped a good distance above the paging footer, leaving a
visible blank gap, while the detail panel on the right (`Grid.Column="1"`) correctly stretched
all the way down to the footer's top edge. Both columns were direct children of the same
single-row `Grid` and both defaulted to `VerticalAlignment="Stretch"`, so in theory they
should already match - but visibly didn't under this window's `SizeToContent="WidthAndHeight"`.

#### 26.3.1 First attempt (REVERTED - hung and crashed Excel): `ElementName` Height binding

Bound the segments `Border`'s `Height` directly to the detail panel Grid's own `ActualHeight`
(`Height="{Binding ActualHeight, ElementName=DetailPanelGrid}"`, `VerticalAlignment="Top"`).
This looked like a clean, deterministic fix, but the user reported the window now hangs on
open and takes Excel down with it. The app's log file showed nothing thrown at all
(`Logs\GLSense_Logs_<date>.log` recorded only a `WARN Window load cancelled by user` - i.e. the
user force-closing it, not an exception) - consistent with a genuine UI-thread layout hang
rather than a caught .NET error. Root cause: an `ElementName` binding to a sibling's
`ActualHeight`, combined with this window's `SizeToContent="WidthAndHeight"`, creates a
measure/arrange feedback loop - the Border's height depends on the detail Grid's
`ActualHeight`, but that Grid's own resolved height depends on its row's share of the window's
total size, which `SizeToContent` can only compute by first measuring every child *including
this Border* - a genuine layout cycle that never converges (WPF doesn't always throw a "cycle
detected" exception for this shape; it can just spin). Reverted.

#### 26.3.2 Second attempt (REVERTED - still crashed): `"*"` to `"Auto"` row-type change

Changed `RootGrid`'s main-content row and the detail panel's dual-DataGrid row from `Height
="*"` to `Height="Auto"`, reasoning that a `"*"` row absorbs 100% of any leftover height once
`MinHeight="750"` forces the window taller than its natural content, and that switching to
`Auto` would let both columns' default `Stretch` genuinely share the same, correctly-measured
row height with zero bindings. This was a real, safe structural change on its own (no cycle
risk, unlike 26.3.1) - but the user reported the window **still** hung and crashed, and had to
kill Excel again. Whatever combination of factors is actually causing this - possibly something
in this window's multi-layer nested-Grid structure interacting with `SizeToContent`
independently of the specific row-type choice - re-deriving it further wasn't worth the risk of
a fourth failed attempt. This row-type change was superseded by 26.3.3's full structural
rewrite below, not layered on top of it.

#### 26.3.3 Actual fix (user-provided wireframe, full structural rewrite): `Grid.RowSpan` sidebar, no nested Grids, no bindings

The user provided a simple block-diagram wireframe of the intended layout: a single flat
`Segments | (header / DataGrids / Pagination stack)` two-column area, with the Segments column
visually spanning the full height of everything to its right, and one full-width `Buttons
Section` below both columns (Pagination is *not* full-width in this design - it sits directly
under the DataGrids, matching their width).

Rewrote `GLSegmentManager.xaml`'s body from scratch around this: `RootGrid` now has just 3 rows
(title bar, one `Auto` main-content row, one `Auto` buttons row) instead of the previous 4. The
main-content row holds a single flat `Grid` (no more separate nested "detail panel" `Grid` -
that extra nesting layer is gone entirely) with 2 columns (`220` / `*`) and 5 rows (Value/
Reference, Hierarchy, Search, dual DataGrids, Pagination - all `Auto`). The Segments `Border`
is placed at `Grid.Column="0" Grid.Row="0" Grid.RowSpan="5"`, so it spans exactly the combined
height of all 5 rows on the right - this is a plain, hard Grid-arrange guarantee (a `RowSpan`
cell's height is always exactly the sum of its spanned rows' resolved heights), not a binding,
not dependent on `SizeToContent`/`Auto`-vs-`Star` measure-pass quirks, and not layered nested
Grids interacting with each other - the single most standard, lowest-risk WPF technique for
"make a sidebar match a multi-row content column's height," and the one that should have been
reached for from the start instead of the two riskier attempts above. Pagination moved from
being its own full-width root-level footer into row 4 of this same grid (`Grid.Column="1"`
only) so it sits under the DataGrids' width, not under Segments too - matching the wireframe.
The single remaining full-width footer (`Buttons Section` - Clear Defaults/Ok/Close) stays a
separate `RootGrid` row below everything, spanning the whole window width as before.

Width was already fixed (`ColumnDefinition Width="220"`, a literal pixel value immune to
content overflow) and the subtitle text under each segment name already has `TextTrimming
="CharacterEllipsis"` - so "should not expand, show ... if it needs to" was already satisfied
structurally; nothing further changed there.

**If this still hangs/crashes**: do not reach for another `ElementName`/`RelativeSource`
`Height`/`Width` binding against a sibling in this window (26.3.1), and don't assume a plain
`"*"`-to-`"Auto"` row-type swap alone is sufficient (26.3.2 wasn't) - the working design is the
flat single-Grid-with-`RowSpan` structure in 26.3.3. Re-check whether the crash is even layout-
related at all before retrying a layout change - rebuild cleanly, fully close and relaunch
Excel per the Deployment Note below (a stale AppDomain-loaded copy would make ANY fix look like
it "didn't work"), and check `Logs\GLSense_Logs_<date>.log` for anything thrown before assuming
it's the same class of bug again.

#### 26.3.4 The actual likely root cause (found after 26.3.3 also crashed): `DataGridColumnFillHelper`'s `SizeChanged`->`Refresh` loop, not the Grid row structure at all

The user reported 26.3.3 **still** hung and crashed - with a crucial new detail: the window
opens fine, and only starts resizing/hanging *after* that, not immediately. That timing, and the
fact that three completely unrelated row/layout structures (26.3.1's binding, 26.3.2's
`Auto` rows, 26.3.3's `RowSpan`) all failed identically, means the Grid row structure was very
likely never the actual cause - something common to all three attempts is. The two candidates
that stayed constant across all three: this section's own `DataGridColumnFillHelper.cs` change
(26.1's floor-clamp) and the `IsEnabled`/reference-validation additions (26.5). The `IsEnabled`
bindings and `ValidateAndApplyReferenceValue` only fire in response to user interaction with the
Reference field or a pre-existing `PropertyChanged` subscription wired *after* initial load (see
26.5's own text) - neither explains a hang that starts right after open, before the user has
touched anything. `DataGridColumnFillHelper` was the remaining suspect, and a real bug turned up
in it: `EnableFillColumn` wires `grid.SizeChanged += Refresh`, and `Refresh()` itself sets
`fillColumn.Width` twice (once to `Auto` to re-measure, once to a resolved concrete value) with a
`grid.UpdateLayout()` in between - each of those writes can itself provoke another `SizeChanged`
on the same grid (a column width change nudging the grid's own rendered size, especially with
this window's `dgLeft`/`dgRight` sitting in a `"*"`-sized row under `SizeToContent`). Nothing in
the method stopped that from re-entering `Refresh()` before the first call had finished - a
plausible mechanism for exactly the reported symptom (opens fine, then a resize loop that never
settles) regardless of which Grid row-type experiment was active at the time.

**Fix** (in `DataGridColumnFillHelper.cs`, benefits every window using this helper, not just
GLSegmentManager):
- Added a per-grid re-entrancy guard (`static readonly HashSet<DataGrid> _refreshing`) -
  `Refresh()` now returns immediately if it's already running for that same grid, turning any
  potential re-entrant storm into "skip one redundant pass" instead of a runaway loop.
  `finally { _refreshing.Remove(grid); }` always clears the guard even if `Refresh()` throws.
- Added an idempotency check: capture the column's width *before* the `Auto` re-measure
  (`previousWidth`), and only actually reassign `fillColumn.Width` if the newly resolved width
  differs from `previousWidth` by more than half a pixel - otherwise restore `previousWidth`
  unchanged. This avoids a genuinely no-op `DependencyProperty` write that could still ripple
  into another layout pass for zero visual benefit. (First version of this check compared
  against `fillColumn.Width` directly, which is a bug - by that point in the method it had
  *already* been set to `Auto` a few lines earlier, so the check would always see `IsAuto=true`
  and never actually skip anything; fixed to compare against the captured `previousWidth`.)

**Also reverted 26.3.2's rationale but not its symptom**: with 26.3.4's guard in place as the
primary suspected fix, `RootGrid`'s main-content row and the dual-DataGrid row were switched
back from `Auto` to `"*"` - not because `Auto` was wrong on its own, but because `"*"` is this
codebase's own established, already-proven convention for a `BaseWindow` whose content includes
a real `DataGrid` (see CLAUDE.md section 1.5's "legitimate uses of a star row" list -
`GLCubeDetails`, `GLUserConfig`, `GLServerConfiguration`, `GLLOVs`, `GLRollerGroups` all do
exactly this), relying on `BaseWindow`'s own `Window.ContentRendered`-based resettle (section
1.4e) to handle the "collapse until manual resize" symptom generically, window-agnostically -
exactly what the user asked about directly ("why not 32, `*`, 40 or some height to fill the last
row") and the answer is: yes, `"*"` is correct here, matching every sibling DataGrid window; the
buttons-footer row stays `Auto` (not a hardcoded pixel value like "40") because `Auto` already
sizes correctly to whatever the button style's height/padding needs, matching the convention
used everywhere else in this codebase (no window hardcodes a footer row's pixel height).

**Status**: superseded by 26.3.5 below - the user reported this attempt *also* still hung/
crashed, but supplied the crucial missing detail that finally pinned it down.

#### 26.3.5 The actual root cause, confirmed: `DataGridColumnFillHelper.Refresh()` running re-entrantly inside `BaseWindow`'s own resettle/pump sequence

The user's exact words pinned this down precisely: *"after i launched the window it wait for a
milli second (gap issue after close button was noticed here) and adjusted the width to close the
gap and got hanged and excel crashed."* That is a frame-by-frame description of
`BaseWindow.OnLoaded`/`OnContentRendered` (`BaseWindow.cs`) doing exactly what they're designed to
do (CLAUDE.md section 1, 1.4d/1.4e): the window opens with the classic stale `SizeToContent`
first-measurement gap near the title bar, then `ForceSizeToContentResettle()` runs (toggles
`SizeToContent` off/on, nudges `Width`/`Height`, three `UpdateLayout()` calls) followed
immediately by `PumpDispatcherFrame()` - which explicitly pushes a nested `DispatcherFrame` and
pumps **every pending operation at `Background` priority and above** until told to stop. The
crash coincides exactly with that sequence, not with any particular Grid row-type choice - which
finally explains why 26.3.1/26.3.2/26.3.3 (three unrelated layout structures) all failed
identically: none of them touched the actual problem.

`DataGridColumnFillHelper.EnableFillColumn` wires `grid.SizeChanged += (s,e) => Refresh(...)` at
default (`DataBind`/`Normal`-ish, effectively "whenever WPF gets to it") priority - well within
what `PumpDispatcherFrame`'s `Background`-and-above pump will process. `Refresh()` itself calls
`grid.UpdateLayout()` (a forced, synchronous re-measure) and reassigns `fillColumn.Width` twice -
either of which can itself provoke another `SizeChanged` on the same grid. Combined with
`ForceSizeToContentResettle()`'s own three `UpdateLayout()` calls on the *Window* happening
around the same moment, this created a realistic path for `Refresh()` to run synchronously
re-entrant, nested inside the outer window's own in-progress layout pass and/or repeatedly inside
the `PumpDispatcherFrame` pump - a known-fragile combination with `DataGrid`'s layout
implementation, and consistent with "resizing and hanging" rather than an immediate crash on
open. 26.3.4's re-entrancy guard (same-call self-protection) was real and worth keeping, but
didn't stop `Refresh()` from being *invoked* during that dangerous window - it only stopped it
from calling itself recursively once already running.

**Fix** (in `DataGridColumnFillHelper.cs`, benefits every window using this helper): both the
`Loaded` and `SizeChanged` hooks in `EnableFillColumn` now defer the actual `Refresh()` call via
`grid.Dispatcher.BeginInvoke(..., DispatcherPriority.ContextIdle)` instead of invoking it
directly from the event handler. `ContextIdle` is strictly *below* `Background`, so
`PumpDispatcherFrame`'s pump - which only processes `Background` and above - will never execute a
deferred `Refresh()` call; it waits until the dispatcher is genuinely idle, guaranteed to be after
`ForceSizeToContentResettle()`/`PumpDispatcherFrame()` have both fully returned. This matches the
priority `GLSegmentManager.xaml.cs`'s own `Window_Loaded` already uses for its manual `Refresh()`
calls, so every call site into this helper now defers consistently the same way.

### 26.4 Footer area should start higher up / match the user's wireframe

Direct consequence of 26.3.3's rewrite - Segments now spans exactly the same height as the
Value/Hierarchy/Search/DataGrids/Pagination stack via `RowSpan`, Pagination sits under the
DataGrids' width (not full window width), and only the Buttons Section spans the full width,
below both columns - matching the wireframe exactly. No separate fix needed beyond 26.3.3.

### 26.5 Reference mode should disable Hierarchies/Search/both grids, and validate the referenced cell's value

**Before**: selecting a cell Reference for a segment already correctly disabled that
segment's Value textbox (`IsTextEnabled`/`IsRefEditEnabled` via
`SegmentSelectorViewModel.ApplyEnableState`), but the Hierarchy combo, Search controls, and
both DataGrids stayed fully interactive even though none of them apply once a Reference is
driving the segment - and nothing validated what the referenced cell actually contained.

**Fix**:
- `GLSegmentManager.xaml`: the Hierarchy `Border` (`Grid.Row="1"`), Search `Border`
  (`Grid.Row="2"`), and the dual-grid `Border` (`Grid.Row="3"`) all now bind `IsEnabled` to
  the same `SelectedSegment.IsTextEnabled` flag already driving the Value textbox - `false`
  exactly when a Reference is active. WPF's `IsEnabled` cascades to every descendant control,
  so this greys out/disables the Hierarchy combo, Search combo+textbox, both `DataGrid`s, and
  all five transfer buttons with one binding each, no new ViewModel property needed.
- `SegmentSelectorViewModel.cs`, `HandleReferenceChange`: when a segment's `Reference` becomes
  non-blank, added a call to a new `ValidateAndApplyReferenceValue(seg)` method (only acts on
  the currently-selected segment, matching the existing "active segment" guard pattern used
  elsewhere in this class). It resolves the cell via `ExcelApp.Range[seg.Reference].Value2`
  (same pattern as the existing `ResolveSegmentValueText`), then:
  - empty cell -> `ShowWarningAction` toast: "No data in the referenced cell for '{segment}'."
  - non-empty -> parsed via a new `ParseReferenceCellValues` helper, which strips a matching
    leading/trailing `--`/`-` wrapper (some upstream sheets prefix/suffix a value list that
    way) and splits on `,` - then each token is checked against the segment's currently loaded
    valid values (`_allSegmentValues`, case-insensitive). Any token not found -> a toast naming
    which one(s) weren't found. All valid -> mirrored into `seg.Value` (shown in the now-
    disabled Value box, and - via the existing `HandleValueChange`/`SyncActiveSegmentGrid`
    chain - the right-hand "selected values" grid too, exactly as if picked manually).
- **Regression guard**: mirroring the resolved value into `seg.Value` re-triggers
  `HandleValueChange`, which repopulates the right-grid selection (`_selectedRight`), and that
  in turn feeds `UpdateRefWindowState()` (invoked at the end of `HandleReferenceChange` via
  `UpdateMultiRowState()`). `UpdateRefWindowState` used to check `_selectedRight.Any()`
  *before* checking whether a Reference was active, so it would flip `IsTextEnabled` back to
  `true`/`IsRefEditEnabled` back to `false` the instant the right grid got repopulated - silently
  re-enabling the Value box even though the Reference was still driving it. Fixed by checking
  `SelectedSegment.Reference` first in `UpdateRefWindowState`, so Reference always wins
  regardless of what's in the right grid.

### 26.6 Footer visual tidy-up (reduce gaps, consistent order) + pagination wording matched to GLSegmentValues

Originally a cosmetic pass on the two separate root-level footer `Border`s (Paging + Actions):
standardized padding, tightened margins, reduced inter-button gaps. Superseded structurally by
26.3.3's rewrite, which folded the paging/pagination footer into row 4 of the main content grid
(under the DataGrids only, per the user's wireframe) - only the Buttons Section remains a
separate, full-width root-level footer now. Its `Padding="10,8"` and the `Clear Defaults`/`Ok`/
`Close` button gaps (6px each) from this original pass are preserved in the 26.3.3 rewrite.

Follow-up request: make the pagination footer's labels match `GLSegmentValues.xaml`'s own Paging
Footer, not just functionally but verbatim - wording, icons, and layout. Copied that footer's
content into `GLSegmentManager.xaml`'s pagination `Border` exactly: a `FileLinesSolid` icon
before "Per Page:", the "Page X of Y" indicator wrapped in a pill-style `Border`
(`Background="{StaticResource BackgroundBrush}"`, `CornerRadius="4"`), a "Showing:" label before
`PageRangeText` (bold, with a tooltip - "Record range currently displayed in the left grid"), and
a `DatabaseSolid` icon before "Total:". Both `FileLinesSolid`/`DatabaseSolid` come from the same
`iconPacks:PackIconFontAwesome` namespace already imported in this file (used elsewhere for the
title-bar icon), and `BackgroundBrush`/`PrimaryBrush` already exist in `GlobalStyles.xaml` - no
new resources needed.

**Status**: all six items (26.1-26.6) implemented, AIPowered only. 26.3 went through five
attempts before the actual root cause was found and fixed - see 26.3.5 for the real fix
(deferring `DataGridColumnFillHelper.Refresh()` off the `BaseWindow` resettle/pump's priority
band entirely). **User confirmed after rebuild: the hang/crash is fixed** ("Now that issue fixed
here are the observations") - 26.3.5's `ContextIdle`-deferral is the real, verified fix; no
further crash reports as of section 26.7 below.

### 26.7 Post-crash-fix testing feedback: four follow-up items

Raised by the user in the same message confirming the crash was fixed, after actually exercising
the rebuilt window. Items 1 (window loads with all 3 left-DGV columns visible) and the general
"scrolling" case from 26.1 needed no further action - only the four below did.

**Item 2 - switching to a segment with longer Account descriptions re-triggered the resize/
Is-Summary-disappearing symptom, now on segment switch rather than scroll.** Root cause:
`DataGridColumnFillHelper.Refresh()`'s existing "set fill column to `Auto`, measure its natural
width, then resolve back to a concrete pixel width" technique (see 26.1) is only safe as a
*transient* measurement trick - but on a window using `SizeToContent="WidthAndHeight"` (every
`BaseWindow`-derived window here), WPF's `SizeToContent` engine re-measures the window on
**every** layout pass, including the one instant `Refresh()` flips the Description column to
`Auto`. A `DataGridColumn` at `Auto` reports its full natural/unclamped width - for a long
Account description that can be hundreds of pixels wider than the column's eventual resolved
width - so for that one pass the window's desired size balloons and the window visibly grows to
fit it, before `Refresh()` sets the column back to its resolved (smaller) pixel width a moment
later. That growth-then-shrink is exactly what the user described ("made the grid resize which
made the window resize... Is-Summary is gone and horizontal scroll bar appeared") - once the
window had already grown, the subsequent shrink evidently didn't fully re-settle the Description
column's resolved width against the still-larger `grid.ActualWidth`, leaving Is-Summary squeezed
out and a horizontal scrollbar appearing instead.

Two-part fix:

1. `DataGridColumnFillHelper.Refresh()` now freezes the window's `SizeToContent` for its own
   duration: before doing the Auto-measure-then-fix dance, it finds the ancestor `Window`
   (`Window.GetWindow(grid)`) and, if its `SizeToContent` isn't already `Manual`, temporarily
   sets it to `Manual` (freezing the window at its current size); the original `SizeToContent`
   is restored in the `finally` block, **after** the fill column has already been set to its
   final resolved width - so the one re-measure that restoring `SizeToContent` triggers sees
   only the correctly-clamped layout, never the transient `Auto` width. This mirrors
   `BaseWindow.ForceSizeToContentResettle()`'s own established toggle-Manual-then-restore
   pattern (section 1.4), just applied around `Refresh()`'s own Auto-remeasure instead of
   around a window-level resettle. This also means the same fix automatically protects every
   other window/grid `DataGridColumnFillHelper` is wired to, not just `GLSegmentManager`.
2. That freeze only helps if `Refresh()` actually *runs* after a segment switch - but
   `EnableFillColumn` only wires `Refresh()` to `grid.Loaded`/`grid.SizeChanged`, and a segment
   switch reloads `PagedSegmentValues` (`SelectedSegment`'s setter -> `LoadSegmentValuesAsync`
   -> `UpdatePagingAndGrid`) without necessarily changing either grid's `ActualWidth`, so
   `SizeChanged` may never fire for a pure data reload. `UpdatePagingAndGrid()` already invokes
   `DataLoadedAction` on every call (not just the first), and `GLSegmentManager.xaml.cs`'s
   constructor already wires that action - previously *only* to run
   `ForceSizeToContentResettle()`/`PumpDispatcherFrame()`, gated to fire once
   (`_hasResettledAfterInitialLoad`). Added an *ungated* `DataGridColumnFillHelper.Refresh()`
   call (for both `dgLeft`/`dgRight`, deferred at `DispatcherPriority.ContextIdle` like every
   other call site) to the front of that same action, so both grids' fill columns are
   explicitly re-resolved on every segment switch, not just on load/manual resize - with the
   freeze from part 1 guaranteeing this can't reintroduce a resize-then-shrink flash.

**Item 3 - clearing the RefEdit box didn't clear the Value box/grid.**
`SegmentSelectorViewModel.HandleReferenceChange`'s "Reference cleared" branch used to check `if
(!string.IsNullOrWhiteSpace(seg.Value)) { seg.SelectedValues = ParseValueToSelections(seg.Value,
...); }` - i.e. it *restored* `SelectedValues` from whatever `seg.Value` still held, rather than
clearing it. That restore made sense before `ValidateAndApplyReferenceValue` existed (26.5, when
`Value` could only ever get populated by something the user typed directly), but since
`ValidateAndApplyReferenceValue` now mirrors the reference's resolved value **into** `seg.Value`
while a Reference is active, clearing the Reference and then "restoring" from that mirrored,
now-stale `Value` silently repopulated the Value box and right grid with data tied to a reference
that no longer exists. Fixed by making the branch unconditionally clear both: `seg.Value =
string.Empty; seg.SelectedValues.Clear();` before calling `ApplyEnableState(seg)` - clearing
`Value` also fires `HandleValueChange` -> `ClearActiveSegmentGrid`, which empties the visible
right-grid selection for the active segment.

**Item 4 - Segments-list subtitle wording: "Direct value: X" should read "Default: X".**
`Converters.cs`'s `SegmentSummaryConverter` (builds each segment's one-line subtitle in the left
list from `Value`/`Reference`/`SelectedValues.Count`) had a hardcoded `$"Direct value: {value}"`
branch. Changed to `$"Default: {value}"`; the `Reference: ...` / `N value(s) selected` / `No
value set` branches were already correct per the user ("good what we have but not direct") and
were left untouched.

**Item 5 - add a hover tooltip on grid rows showing the hovered row's item/value.** Added a
`ToolTip` `Setter` (via `MultiBinding`/`StringFormat`, since a row's tooltip needs more than one
bound field) to both `dgLeft`'s and `dgRight`'s existing `DataGrid.RowStyle` in
`GLSegmentManager.xaml`: `dgLeft` shows `"{DisplaySegmentValue} - {Description}"`, `dgRight` shows
`"{Value1} / {Value2} - {Segment}"`. Also set `ToolTipService.InitialShowDelay="300"` on both row
styles so the tooltip appears promptly on hover rather than after WPF's default ~1s delay.

**Status (superseded - see 26.8 below)**: the `DataGridColumnFillHelper` SizeToContent-freeze fix
described above was implemented but turned out to be a patch on the wrong layer - it didn't fully
fix item 2, and item 5's row-level `MultiBinding` tooltip didn't render at all. Left in place
(harmless, and still protects every OTHER `DataGridColumnFillHelper`-wired window), but
`GLSegmentManager` itself no longer uses `DataGridColumnFillHelper` at all - see 26.8.

### 26.8 Root cause found by comparison to a proven-working sibling window; architectural fix

After 26.7's fix, the user re-tested and reported the symptom was still there, but with a
critical new data point: **`GLSegmentValues.xaml`** - this window's non-master-detail sibling,
built around the same dual-DataGrid/pagination shape - **never has this problem**. Switching
segments there never resizes the window and "Is-Summary" never disappears. Comparing the two
files line-for-line surfaced the actual root cause, which every attempt in 26.3/26.7 had been
dancing around without naming directly:

- `GLSegmentValues.xaml` is `SizeToContent="Manual"` with an explicit fixed `Width="740"
  Height="700"` (`MinWidth`/`MaxWidth`/`MinHeight`/`MaxHeight` only bound how far the user can
  resize it manually) - the window's size is **never** derived from its content. Its dual
  DataGrid's "Description" and "Segment" columns are plain `Width="*"` - ordinary, native WPF
  star-sizing, with no helper class involved at all.
- `GLSegmentManager.xaml` was `SizeToContent="WidthAndHeight"` - a genuinely content-driven
  window, matching the convention most other DataGrid-containing `BaseWindow`s use (section 1.5).
  That convention is exactly what kept causing trouble here: a content-driven window re-measures
  on **every** layout pass, so anything that transiently changes a `DataGridColumn`'s natural
  width - `DataGridColumnFillHelper`'s own Auto-remeasure trick, a segment switch loading longer
  Account descriptions, even WPF's own internal column layout during an `ItemsSource` swap - can
  transiently balloon the *whole window* before settling back down, and that settle-back-down
  step doesn't reliably leave the DataGrid's columns/scrollbar back in the state they started in.
  26.3's five attempts and 26.7's `SizeToContent`-freeze-inside-`Refresh()` patch were all trying
  to out-maneuver this same underlying instability from inside the content-driven model instead
  of removing the instability's precondition.

**Fix**: converted `GLSegmentManager` to match `GLSegmentValues`' proven approach exactly, rather
than continuing to patch around the content-driven model:

- `SizeToContent="WidthAndHeight"` -> `SizeToContent="Manual"` with explicit `Width="1040"
  Height="820"` added (same `MinWidth="940"`/`MaxWidth="1100"`/`MinHeight="750"`/`MaxHeight="900"`
  bounds kept, now just governing manual resize instead of content-driven sizing).
- `dgLeft`'s "Description" column and `dgRight`'s "Segment" column: `Width="Auto"` ->
  `Width="*"`, matching `GLSegmentValues` exactly. No more `DataGridColumnFillHelper` involved.
- Removed `DataGridColumnFillHelper.EnableFillColumn(...)` calls from the constructor, the
  `DataGridColumnFillHelper.Refresh(...)` calls from `Window_Loaded` and from `DataLoadedAction`
  (added in 26.7, now removed again), and the now-pointless `_hasResettledAfterInitialLoad`
  guard field plus its `ForceSizeToContentResettle()`/`PumpDispatcherFrame()` calls -
  `BaseWindow.OnLoaded`/`OnContentRendered` already skip that machinery entirely whenever
  `SizeToContent == Manual` (its whole purpose is fixing `SizeToContent`-driven windows), so none
  of it does anything for a `Manual` window anyway. This also means the crash-prone
  resettle/pump-dispatcher-frame interaction that caused the ENTIRE hang/crash saga in 26.3 no
  longer applies to this window at all - not patched around, structurally absent.
- `RootGrid`'s main-content row and the dual-DataGrid row stay `Height="*"` - under a *fixed*
  window `Height`, a `"*"` row is completely ordinary WPF star-sizing with no measure risk
  whatsoever (this is the exact same `32 / * / Auto / Auto` `RootGrid` row shape
  `GLSegmentValues.xaml` already uses).

**Item 5 tooltips not appearing, fixed by using a proven pattern instead of debugging the broken
one**: the 26.7 attempt set a `DataGridRow`-level `ToolTip` via a `Style` `Setter` bound through a
`MultiBinding` - this did not render at all. Rather than debug why, switched to the pattern
`GLSegmentValues.xaml` already uses successfully for its own Value/Description columns: a
`Setter` on the per-column `TextBlock`'s `ElementStyle` (`DataGridTextColumn.ElementStyle`),
binding the `ToolTip`'s content to that column's own single field (not a `MultiBinding`). Applied
to `dgLeft`'s Value/Description columns and `dgRight`'s Value1/Value2/Segment columns (dgRight's
tooltips are new - `GLSegmentValues` doesn't have a comparable right-grid tooltip need, but the
same proven mechanism applies).

**Item 5 also asked for tooltips on hovering Segments (the master list, not just the grids)**:
added a `ToolTip` (via `SimpleBrowserToolTip`, the same style already used elsewhere in this
window for the Search box/Is-Summary checkbox/pagination "Showing:") on the `StackPanel` inside
`lstSegments`' `ItemTemplate`, showing the segment's full name plus its current
status/value/reference (reusing `SegmentSummaryConverter`, the same converter that already builds
the visible (and sometimes ellipsis-truncated) subtitle line).

**Status**: implemented, AIPowered only. **User confirmed after rebuild: this fixed the
resize/Is-Summary problem completely** - "that fixed the problem and its showing perfect" - and
also confirmed the per-cell tooltips now render correctly. 26.8 is the standing architecture for
this window going forward; do not reintroduce `SizeToContent="WidthAndHeight"` or
`DataGridColumnFillHelper` here without a strong reason, since this exact combination is what
caused the entire 26.3/26.7 saga.

### 26.9 Two refinements after 26.8's fix confirmed working

**Item 1 - hide the redundant "Segment" column in the right grid, give that width to the left
grid.** The right grid only ever shows values for whichever segment is currently selected (its
`ItemsSource` is scoped to the active segment already), so repeating that segment's name on every
row added nothing. Removed `dgRight`'s "Segment" `DataGridTextColumn` entirely; `Value2` changed
from a fixed `Width="90"` to `Width="*"` so it absorbs the freed-up space instead of leaving a
blank gap. Rebalanced the dual-grid area's outer `Grid.ColumnDefinitions` from `1.2*/54/1.0*` to
`1.8*/54/0.6*` (`MinWidth` `220`->`260` on the left, `220`->`160` on the right, since the right
grid now only needs to fit two ~90px columns) so the left grid (Value/Description/Is-Summary)
gets noticeably more of the freed-up width, per the user's request.

**Item 2 - distinguish "this is still the untouched factory default" from "the user actively
selected this."** Previously `SegmentSummaryConverter` showed `"Default: X"` any time a segment
had a non-empty `Value`, regardless of whether that value was the original default the segment
loaded with or something the user had since changed via the dual-grid. Added `SegmentModel.
IsUserSelected` (bool, default `false`) - set to `true` in exactly one place:
`SegmentSelectorViewModel.UpdateRefWindowState()`'s `_selectedRight.Any()` branch. That branch is
reached *only* from a genuine runtime mutation of the right-hand grid - the `AddSelection`/
`RemoveSelection`/`AddBetweenSelection`/`AddNotBetweenSelection`/`AddExcludeSelection` button
handlers, or a direct edit of the Value textbox (`HandleValueChange` -> `SyncActiveSegmentGrid` ->
`UpdateMultiRowState` -> here) - never from the initial default-value parse
(`InitializeSegment`/`ParseAndSetSegmentValues`, which run before this model's `PropertyChanged`
handler is even subscribed) or from a plain segment switch (`SelectedSegment`'s setter restores
`SelectedValues` directly into `_selectedRight` without going through `UpdateRefWindowState` at
all). `SegmentSummaryConverter` now takes an optional 4th `MultiBinding` value (`IsUserSelected`,
defaults to `false`/"Default" if omitted so the converter still works with only 3 bindings) and
shows `"Selected: X"` instead of `"Default: X"` once it's `true`. Updated both `MultiBinding`s in
`GLSegmentManager.xaml` (the visible subtitle and the 26.8 tooltip) to pass this 4th binding.

**Status**: implemented, AIPowered only. Not yet rebuilt/tested by the user - verified by XML
well-formedness check on the XAML instead, per the Deployment note below.

---

## 27. Three unrelated fixes: GLSegmentManager width tweak, GLSegmentDiscovery busy toast, GLWaitWindow Cancel button restyle (AIPowered only)

### 27.1 GLSegmentManager: reduce total window width by 50px, shift 25px from the left grid to the right grid

Follow-up sizing tweak on top of section 26.8/26.9's fixed-size conversion. `Window` `Width`
`1040` -> `990` (-50px; `MinWidth`/`MaxWidth` left at `940`/`1100` - still within range).
Separately, within the dual-grid area's `Grid.ColumnDefinitions`, moved ~25px of width from the
left grid to the right grid on top of that: `1.8*/54/0.6*` -> `1.71*/54/0.69*`, and `MinWidth`
`260/160` -> `235/185`. The star-ratio arithmetic: at the new `990` width, the dual-grid area has
roughly 696px to split across 2.4 star units (~290px/unit under the old 1.8/0.6 ratio) - shifting
25px each way works out to roughly 1.71\*/0.69\* to preserve the same total. Since this is a fixed
`Width` window now (section 26.8), these are one-time, deterministic numbers, not something that
re-derives itself at different window sizes - if the user asks for another pixel-level nudge
later, redo this same arithmetic rather than guessing at new star values.

### 27.2 GLSegmentDiscovery: show a busy toast while writing/inserting values

`BtnSubmit_Click` (the "Insert" action button, `Style="{StaticResource InsertButtonStyle}"`) does
its actual work - `WriteValuesToExcel()` / `PerformInsertIfNeeded()` - entirely synchronously on
the UI thread via direct Excel Interop calls, and depending on `ValueArray.Length` and whether
cells need to shift (Insert mode vs Overwrite), this can take anywhere from a few milliseconds to
a few seconds with no feedback that anything is happening. Changed `BtnSubmit_Click` to `async
void` and, right after validations pass (`ValidatePrerequisites()`/`ValidateOperationSelected()`),
added `AppOverlayControl.ShowBusyasyn("Writing segment values...")` followed by `await
Dispatcher.Yield(DispatcherPriority.Render)` before calling `WriteValuesToExcel()` - the `Yield`
is what actually lets WPF paint the busy overlay before the (still-synchronous, still
UI-thread-bound) Excel writes start; without it, the overlay's `Visibility` change and the Excel
writes would happen within the same synchronous call stack and the overlay would never actually
render on screen until after the writes had already finished. `await
AppOverlayControl.HideBusyAsync()` added to the `finally` block (guarded by a `busyShown` flag so
it's only called if the overlay was actually shown - e.g. not if validation failed and the method
returned early). `WriteValuesToExcel`/`PerformInsertIfNeeded` and all the Excel Interop code below
them are completely unchanged - this is purely a show/hide bracket around the existing call, using
the same `AppOverlay.ShowBusyasyn`/`HideBusyAsync` API already used by every ViewModel-driven
window's `ShowBusyAction`/`HideBusyAsyncAction` (this window has no ViewModel, so it calls
`AppOverlayControl` directly instead).

**Follow-up (27.2b) - the busy overlay showed but its spinner animation looked frozen**: for a
long enough `ValueArray`, the busy toast appeared (the fix above worked) but visibly stopped
animating once the Excel writes started. Root cause: Excel Interop here is in-process COM (the
add-in runs inside Excel's own process), so `WriteCellValue` calls are genuine synchronous,
blocking function calls with no message pump in between - they can't be moved to `Task.Run`
without breaking COM apartment affinity. Blocking the UI thread in a tight loop for more than a
frame or two starves WPF's composition engine of the periodic hand-off it needs to keep painting
the `AppOverlay`'s busy `Storyboard`, even though that kind of animation is normally
composition-thread-driven - a known WPF gotcha when the UI thread doesn't yield at all for an
extended stretch. Fix (`GLSegmentDiscovery.xaml.cs`): converted the whole write chain to `async
Task` - `WriteValuesToExcel()` -> `WriteValuesToExcelAsync()`, `WriteValuesByDirection()` ->
`WriteValuesByDirectionAsync()`, and all four direction-specific loop methods
(`WriteVerticalForward`/`WriteHorizontalForward`/`WriteVerticalBackward`/`WriteHorizontalBackward`)
- each loop now calls a small `YieldEveryBatch(i)` helper after every cell, which does `await
Dispatcher.Yield(DispatcherPriority.Render)` every `YieldBatchSize` (10) iterations. This is a
pure control-flow change - `WriteCellValue`/`PerformInsertIfNeeded` and every actual Excel COM
call are byte-for-byte unchanged, only the calling methods became `async` and periodically hand
control back to the dispatcher between batches of cells so pending render frames (including the
busy overlay's spinner) get a chance to run.

### 27.3 GLWaitWindow: Cancel button should look like a Close button, not a Cancel button

`BtnCancel` (`Views/GLWaitWindow.xaml`) is functionally a Cancel button (`Click="BtnCancel_Click"`,
cancels the in-progress operation) but was styled with `CancelButtonStyle`. Both
`CancelButtonStyle` and `CloseButtonStyle` (`Themes/GlobalStyles.xaml`) share the same
`DynamicContentButton` base template (light gray `#F8F9FA` background/black text at rest,
`PrimaryBrush` blue background/white text on hover - see that style's own comment), so switching
between them is not itself a strong visual change - `DynamicContentButton`'s own `Content`/
`ToolTip` Setters are irrelevant here too, since this Button already supplies its own local
`Content` (an icon + "Cancel" `TextBlock` in a `StackPanel`) and local `ToolTip`, both of which
override whichever style is applied. The actual bug: that local `StackPanel`'s icon and
`TextBlock` had `Foreground="White"` hardcoded, which rendered as white-on-near-white (invisible
or very low contrast) at rest, only becoming legible once hovered (when the template's `IsMouseOver`
trigger flips the Background to blue) - this is what visually read as "not styled like the other
Close buttons in the app" (which never hardcode Foreground, so their text/icons correctly show
black-at-rest/white-on-hover via the template's own triggers). Fixed by: (1) switching
`Style="{StaticResource CancelButtonStyle}"` -> `Style="{StaticResource CloseButtonStyle}"` so
this button is visually identical to every other Close button in the app, and (2) replacing the
hardcoded `Foreground="White"` on both the icon and the "Cancel" `TextBlock` with `Foreground=
"{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"` - the same
explicit-Foreground-propagation pattern already used elsewhere in this codebase (e.g.
`GLSegmentManager.xaml`'s `DataGridCell` -> `DataGridRow` Foreground binding) instead of relying on
implicit WPF property inheritance, so the icon/text always track whatever the Button's own
(template-driven, hover-reactive) Foreground currently is. The button's actual behavior/wording
(`Content` stays "Cancel", `Click` handler unchanged) is untouched - only its visual styling
changed.

**Status**: all three implemented, AIPowered only. Not yet rebuilt/tested by the user - verified
by XML well-formedness check on the XAML instead, per the Deployment note below.

---

## 28. GLRollerGroups doesn't sync to the ribbon's RibSegS segment picker like GLSegmentValues/GLSegmentManager do (AIPowered only)

**Symptom**: picking a segment in the ribbon's `RibSegS` combo makes `GLSegmentValues` and
`GLSegmentManager` open with that same segment already selected/highlighted in their own
segment list/combo. `GLRollerGroups` (`Views/GLRollerGroups.xaml`/`.xaml.cs`) does not - it
always opens with the first segment selected, regardless of what was picked in `RibSegS`.

**How the other two windows do it**: none of these three windows have a live event
subscription to ribbon changes - they're all opened modally (`AddinEntry.ShowGroupCWindow`
+ `win.ShowDialog()`), so "sync" really just means "read the ribbon's last-picked segment once
at `Window_Loaded`, since the window is reconstructed fresh every time it's opened." The
ribbon side of this: `AddinEntry.SegmentChanged` (wired to the host's `RibSegS_OnChange`) sets
two properties on the `AppState` singleton every time the user picks a `RibSegS` item -
`AppState.Instance.DefaultSegment` (the segment name) and `AppState.Instance.SegmentPickedIndex`
(that segment's index within the same `DataRepository.GetSegments(cubeId, ledgerId)` ordering
used everywhere else, `-1` if nothing valid is picked). `GLSegmentValues`/`GLSegmentManager`
share `SegmentSelectorViewModel`, whose `ProcessSegments` (called from `LoadSegmentsAsync`,
itself called from each window's `Window_Loaded`) ends with `SelectInitialSegment()`:

```csharp
private void SelectInitialSegment()
{
    if (Segments.Count > 0)
    {
        if (AppState.Instance.SegmentPickedIndex >= 0 &&
            AppState.Instance.SegmentPickedIndex < Segments.Count)
        {
            SelectedSegment = Segments[AppState.Instance.SegmentPickedIndex];
        }
        else
        {
            SelectedSegment = Segments[0];
        }
    }
}
```

i.e. it reads `AppState.Instance.SegmentPickedIndex` directly, at the moment the segment list
finishes loading.

**Root cause in `GLRollerGroups`**: its own `ViewModels/SimpleSegmentViewModel.cs` already has
the *identical* selection logic inside `LoadSegmentsAsync` -

```csharp
if (Segments?.Count > 0)
{
    if (SegmentPickedIndex >= 0)
    {
        SelectedSegment = Segments[SegmentPickedIndex];
    }
    else
    {
        SelectedSegment = Segments[0];
    }
}
```

- but here `SegmentPickedIndex` is the ViewModel's **own** `public int SegmentPickedIndex { get;
set; } = -1;` property, not a read of `AppState.Instance.SegmentPickedIndex`. Nothing anywhere
in `GLRollerGroups.xaml.cs` (constructor or `Window_Loaded`) ever assigned
`AppState.Instance.SegmentPickedIndex` into it, so it was permanently stuck at its `-1` default
and the `else` branch (`Segments[0]`) always ran. Checked `FinalWorkingCode\GLSense\
Views\GLRollerGroups.xaml.cs`/`ViewModels\SimpleSegmentViewModel.cs` for comparison - this is
not a porting regression, the original monolith has the exact same dead `SegmentPickedIndex`
property and the exact same missing assignment. Since the task scope is AIPowered-only, only
this project's copy was fixed; `FinalWorkingCode` was left untouched as instructed.

**Fix** (`GLSense.Addin.Core\Views\GLRollerGroups.xaml.cs`, `Window_Loaded`): inside the
existing `if (AppState.Instance.SelectedCube != null && AppState.Instance.SelectedLedger !=
null)` block, immediately before the `await vm.LoadSegmentsAsync(...)` call, added:

```csharp
ServiceLocator.Logger?.LogDebug($"GLRollerGroups.Window_Loaded: syncing vm.SegmentPickedIndex from AppState.Instance.SegmentPickedIndex={AppState.Instance.SegmentPickedIndex} (RibSegS selection).");
vm.SegmentPickedIndex = AppState.Instance.SegmentPickedIndex;
```

This is a one-line logical fix plus a matching `ServiceLocator.Logger?.LogDebug` line (same
style as every other debug line in this file/the other two windows). No changes were needed to
`GLRollerGroups.xaml` (the `cmbSegments` combo is already `SelectedItem="{Binding
SelectedSegment, Mode=TwoWay}"` bound to the same `SelectedSegment` this now correctly
initializes, and `Window_Loaded` already sets `cmbSegments.Text = vm.SelectedSegment.SegmentName`
right after loading). Also updated this file's header comment to note the change (it previously
said "No logic changes vs. the original").

**Follow-up hardening** (`ViewModels\SimpleSegmentViewModel.cs`, `LoadSegmentsAsync`): the
`if (SegmentPickedIndex >= 0)` branch quoted above was, before this fix, permanently dead code
(since nothing ever set `SegmentPickedIndex` above `-1`) - activating it exposed a real gap
versus `SegmentSelectorViewModel.SelectInitialSegment`'s otherwise-identical logic: this branch
was missing the upper-bound half of the check (`&& SegmentPickedIndex < Segments.Count`). Without
it, picking a segment in `RibSegS` while a cube/ledger with a *longer* segment list is active,
then opening `GLRollerGroups` against a *different* cube/ledger with a *shorter* segment list,
could leave `SegmentPickedIndex` pointing past the end of `Segments` and throw an
`IndexOutOfRangeException` instead of gracefully falling back to `Segments[0]`. Added the same
`&& SegmentPickedIndex < Segments.Count` guard `SelectInitialSegment` already uses, so the two
now match exactly.

**Status**: implemented, AIPowered only. There is no Windows/MSBuild toolchain available in
this environment to actually compile or run the add-in, so this was verified by careful manual
review of the edited `Window_Loaded` method (control flow, existing variable/property names,
null-conditional logging pattern) rather than a build - `GLRollerGroups.xaml` itself was not
touched, but was re-checked for XML well-formedness anyway via `python3 -c "import
xml.etree.ElementTree as ET; ET.parse(...)"`, per the Deployment note below. Not yet
rebuilt/tested by the user.

---

## 29. Excel.exe left running as an orphaned background process after closing, then the add-in doesn't show up on the next launch (AIPowered only)

**Symptom reported by the user**: "when i perform some excel related operations and close
the excel the excel application is stuck in background running process and if i open
excel then my addin will not be displayed."

**Investigation**: started from `AddinModule.cs` (`GLSense` host project) and its
lifecycle - the same file section 11 already touched (`CountFormulaCells`). Confirmed via
`AddinModule.Designer.cs` (`grep` for every `+=` event wire-up in `InitializeComponent()`)
that only ribbon `OnClick`/`OnChange` handlers and the seven `adxExcelAppEvents1.*`
Excel-event handlers are subscribed there - **no shutdown/disconnect lifecycle event of any
kind was ever subscribed**, not in the Designer file and not by hand in the constructor.
Cross-checked against `FinalWorkingCode\GLSense\AddinModule.cs` (the proven-working old
monolith, same `AddinExpress.MSO.ADXAddinModule` base class) - it explicitly subscribes
`this.AddinBeginShutdown += AddinModule_AddinBeginShutdown;` in its own constructor, and
that handler unsubscribes every Excel event, stops the `SuggestAppendComboBox` mouse-hook
thread, disposes `FormulaCacheManager`, closes the SQLite connection, and force-releases
every Excel COM RCW it holds (`Marshal.FinalReleaseComObject` + double `GC.Collect()`/
`GC.WaitForPendingFinalizers()`) - i.e. the monolith already had to solve this exact class
of bug once, and `AddinBeginShutdown` is the real, existing `ADXAddinModule` event it uses
to do it (not a guessed/invented API - confirmed by its actual, working usage in that
sibling codebase).

This AIPowered port never carried that subscription over. Checked what that meant in
practice for everything this architecture adds on top of the monolith:

- **`GlobalsEx.Loader` (`AddinDomainLoader`, `GLSense.Loader.Core`)**: `Unload()` (`AppDomain.
  Unload(_domain)`) exists and is fully implemented, but the only caller anywhere in the
  codebase is `AddinModule.ReloadAddinCore` - the manual "Reload" ribbon button's hot-reload
  path. Nothing called it on a genuine Excel close, so the entire `GLSense.Addin.Core` child
  AppDomain - every WPF window it ever created, every cached Excel `Range`/`Worksheet`/
  `Workbook` RCW, `HttpClient` instances, the `SuggestAppendComboBox` mouse-hook background
  thread, the open SQLite connection - was simply abandoned in memory instead of being torn
  down, every single time the user closed Excel normally.
- **`IGLSenseAddin.Shutdown()` (`AddinEntry.cs`)**: already closes the reparented Balance
  Configurator WPF window (`ConfiguratorPaneHost.Close()`), calls `SuggestAppendComboBox.
  ShutdownMouseHook()`, and flushes/disposes `FormulaCacheManager` - its own doc comment
  literally says "would equally apply to a genuine Excel shutdown" - but, like `Unload()`,
  its only caller anywhere was `ReloadAddinCore`.
- **`ServiceLocator.Reset()` (`GLSense.Addin.Core\Infrastructure\ServiceLocator.cs`)**: doc
  comment says "Reset the ServiceLocator (useful for shutdown)" - `grep`'d the whole codebase
  for callers: none. Dead code, clearly intended for exactly this scenario.
- **`ServiceLocator.ExcelApp`**: just forwards `IGLSenseContext.ExcelApp`
  (`GLSenseContext.cs`), which is Excel's own `HostApplication` object handed to the add-in
  by Add-in Express - not something this code created, so (per `PORTING_GUIDE.md` section
  4's own rule: "don't release something you didn't create yourself") it should not be
  force-released the way the monolith's `ReleaseAllComObjectsProperly` releases
  `AppState.Instance.ExcelApp`. Almost every `Range`/`Worksheet`/`Workbook` RCW this codebase
  actually creates lives inside the `GLSense.Addin.Core` AppDomain instead (per section 25's
  audit) - unloading that AppDomain already reclaims all of those, which is a strictly safer
  way to get the same result than manually walking and releasing COM objects by hand across
  an AppDomain boundary.

**Root cause**: `AddinBeginShutdown` was never subscribed, so none of the teardown code
above ever ran on a real Excel close - only via the manual Reload button. This is entirely
consistent with the reported symptom: (1) an abandoned AppDomain with a live background
thread (the mouse hook) and open WPF windows/COM references is exactly what leaves `Excel.
exe` as an orphaned background process with no visible window after the user closes it, and
(2) that orphaned process can still be holding file locks on the shadow-copied DLLs under
`Versions\vX\` (`AddinDomainLoader`'s `ShadowCopyFiles`/`CachePath`), which is exactly the
folder the *next* Excel launch's `UpdateBootstrapper`/`AddinDomainLoader.Load()` needs to
read from - a plausible, though not separately proven in this pass, explanation for why the
add-in then fails to show up on that next launch.

**Fix**:

- `GLSense\AddinModule.cs` (constructor): added `this.AddinBeginShutdown +=
  AddinModule_AddinBeginShutdown;`, matching `FinalWorkingCode`'s proven pattern (same real
  `ADXAddinModule` event, not a new/guessed API).
- `GLSense\AddinModule.cs` (new `AddinModule_AddinBeginShutdown` method, placed right after
  `ReloadAddinCore`): unsubscribes all seven `adxExcelAppEvents1.*` handlers (defensive -
  matches `FinalWorkingCode`'s `UnsubscribeFromAllExcelEvents`, guards against a late Excel
  event firing mid-teardown), then calls the exact same two steps `ReloadAddinCore` already
  uses on its outgoing instance, in the same order and for the same documented reason: `GlobalsEx.Addin?.Shutdown()` (closes the Configurator window, stops the
  mouse-hook thread, flushes/disposes the SQLite cache) followed by `GlobalsEx.Loader?.
  Unload(GlobalsEx.Context)` (unloads the whole child AppDomain). Every step is individually
  try/caught and logged, matching this file's existing style - deliberately reused rather
  than duplicated, since `ReloadAddinCore`'s version of this exact sequence is the only
  already-exercised code path for it in this project.
- `GLSense.Addin.Core\AddinEntry.cs` (`Shutdown()`, appended as the last step): added a
  `ServiceLocator.Reset()` call in its own try/catch, since the method already existed
  "for shutdown" but had no caller. Mostly belt-and-braces (the AppDomain unload that follows
  discards these statics anyway), but costs nothing and finally gives that method a reason to
  exist.
- Deliberately **not changed**: no `Marshal.ReleaseComObject`/`FinalReleaseComObject` calls
  were added anywhere in this pass, and `ServiceLocator.ExcelApp`/`GLSenseContext.ExcelApp`
  are never explicitly released. Per the reasoning above, that object is Excel-owned, not
  add-in-created, and the AppDomain unload already reclaims the RCWs this codebase actually
  creates - manually walking/releasing Excel's own `Application`/`Workbooks` COM objects
  (the way `FinalWorkingCode`'s `ReleaseAllComObjectsProperly` does) was judged higher-risk
  than helpful here (COM release ordering mistakes can hang/crash Excel rather than fix
  anything), so it was deliberately left alone rather than guessed at.

**Residual, honestly-stated risk**: `AppDomain.Unload` "forcibly aborts any thread still
executing inside the domain being unloaded" - this is the same documented, accepted
limitation `ReloadAddinCore`'s own comment already calls out for the manual Reload button,
now also reached on every real Excel close. If a background drilldown/refresh/UDF call is
genuinely still mid-flight at the exact moment Excel starts shutting down, it could be
aborted mid-operation. This was judged an acceptable, much smaller risk than the confirmed,
reproducible-every-time bug of never tearing anything down at all, but it is a real,
non-zero trade-off worth knowing about if a rarer "aborted mid-save" style report shows up
after this fix.

**FinalWorkingCode**: not touched. `FinalWorkingCode\GLSense\AddinModule.cs` already
subscribes `AddinBeginShutdown` correctly (see the investigation above) - this bug is
specific to the AIPowered port simply never having carried that subscription over, not a
pattern that also needs mirroring back into `FinalWorkingCode`.

**Status**: implemented, AIPowered only. There is no Windows/MSBuild toolchain available in
this environment to actually compile or run the add-in - verified by careful manual reading
of `AddinModule.cs`/`AddinModule.Designer.cs`/`AddinEntry.cs`/`ServiceLocator.cs`/
`AddinDomainLoader.cs`/`GLSenseContext.cs`/`WpfAppManager.cs`, and by direct comparison
against `FinalWorkingCode`'s own working `AddinBeginShutdown` usage to confirm the event
name/signature are real rather than guessed. No XAML was touched in this pass, so no
`ET.parse` check was needed. Not yet rebuilt/tested by the user - in particular, the
"add-in doesn't show up on next launch" half of the symptom is a plausible consequence of
the orphaned-process file-lock theory above, but wasn't independently reproduced/confirmed
in this pass; if it persists after this fix, the next thing to check would be whether
`UpdateBootstrapper`/`AddinDomainLoader.Load()` can tolerate a still-locked `Versions\vX\`
folder from a not-yet-fully-exited prior `excel.exe` process.

---

## 30. SuggestAppendComboBox: multi-select popup text sits right against the checkbox (AIPowered only)

**Symptom** (screenshot feedback): in the multi-select variant of `SuggestAppendComboBox`'s
dropdown (checkbox-per-item list, used by `RibSegS` and elsewhere), the item text renders almost
touching the checkbox glyph - no visible gap.

**First attempt (ineffective - corrected below)**: `Controls\SuggestAppendComboBox.cs`'s
`UpdateListBoxTemplate()` has a fallback branch that builds the per-item `CheckBox` in code
(`FrameworkElementFactory`) and runs only `if (TryFindResource(key) is not DataTemplate template)`
- i.e. only when no resource matching `ComponentResourceKey(typeof(SuggestAppendComboBox),
"SuggestMultiSelectItemTemplate")` can be found. Padding was added to that fallback `CheckBox`
first, but the user reported zero visible effect even at `Thickness(40,0,0,0)`, and asked whether
`Themes/Generic.xaml` also needed updating.

**Real cause**: `GLSense.Addin.Core\Themes\Generic.xaml` (merged in via `GlobalStyles.xaml`)
already defines a `DataTemplate` keyed with that exact `ComponentResourceKey` (line 12). WPF's
`TryFindResource(key)` finds THIS template every time, so the `.cs` fallback branch never
executes - the earlier fix was dead code. Generic.xaml's `CheckBox` (inside the `DataTemplate`,
~line 14) had no `Padding` set and no explicit `Style`, so it picks up `GlobalStyles.xaml`'s
implicit (no `x:Key`) `CheckBox` style -> `SafeCheckBoxTemplate`, whose `ContentPresenter` has
`Margin="{TemplateBinding Padding}"`.

**Fix**: added `Padding="6,0,0,0"` directly to the `CheckBox` in
`Themes\Generic.xaml`'s `SuggestMultiSelectItemTemplate` `DataTemplate` - this is the template
that actually renders, and `Padding` flows through `SafeCheckBoxTemplate` correctly. Also updated
the `.cs` fallback's comment to explain it's dead code in practice (kept only as a defensive
default matching the same `6,0,0,0` value, in case the Generic.xaml resource is ever unavailable).

**Status**: RESOLVED - confirmed working by user after rebuild.

---

## 31. Expand All / Expand 1 Level: replaced ribbon menu with GLExpandOptions dialog + added By Columns fill (both codebases)

**Request**: `RibExpandAll`/`RibbonExpand1Level` were two `ADXRibbonButton`s hosted inside
`RibSegmentExpand`, an `ADXRibbonMenu` captioned "Hierarchy" - clicking either dispatched
straight to `SegmentDiscoverer.SegmentAction("HierarchyAll"/"Hierarchy1Level")`, which expands a
selected summary/parent segment value into its children by inserting new rows below it and
bulk-filling column 1 of the selection top-to-bottom (`InsertRowsAndFillData`, hard-coded to
`xlShiftDown` + a single-column `Value2` array write). The ask: collapse the menu down to a
single ribbon button that opens a small options window, where the user picks Expand All vs
Expand 1 Level AND, new, whether to fill By Rows (existing behavior) or By Columns (new -
previously unimplemented).

**New window** - `Views\GLExpandOptions.xaml`/`.xaml.cs` (both codebases): a small
`BaseWindow`/`DpiAwareWindow`-derived dialog (styled like `GLSegmentDiscovery.xaml`'s
card-per-option-group + `ModernRadioButton` pattern) with two independent RadioButton groups -
"Expand Level" (`rbExpandAll`/`rbExpand1Level`, `GroupName="LevelGroup"`) and "Fill Direction"
(`rbByRows`/`rbByColumns`, `GroupName="OrientationGroup"`) - plus Expand/Close buttons. No
ViewModel: `BtnExpand_Click` reads the two RadioButton selections, closes the window immediately,
then fire-and-forgets `SegmentDiscoverer.SegmentAction(actionType, byColumns)` - the window
doesn't stay open during the operation since `SegmentAction` already shows its own `GLWaitWindow`
progress dialog (with cancel support).

**Ribbon change** (`AddinModule.Designer.cs`, both codebases): `RibSegmentExpand` converted from
an `ADXRibbonMenu` to a plain `ADXRibbonButton` (same Id/Image, new SuperTip); its two child
`ADXRibbonButton`s (`RibExpandAll`/`RibbonExpand1Level`) and their designer blocks/field
declarations were removed entirely. `RibSegmentExpand.OnClick` now wires to a new
`RibSegmentExpand_OnClick` handler (replacing the old `RibExpandAll_OnClick`/
`RibbonExpand1Level_OnClick` pair) that opens `GLExpandOptions`:
- AIPowered: `AddinModule.cs`'s `RibSegmentExpand_OnClick` dispatches via
  `_ribbonController.ExecuteAction("ShowExpandOptions")` -> `AddinEntry.cs`'s new
  `ShowExpandOptions()` (does the same lightweight DefaultSegment/SegmentPickedIndex guard
  `ShowSegmentDiscovery()` does, then `ShowGroupCWindow("ShowExpandOptions", () => new
  GLExpandOptions())`).
- FinalWorkingCode: `AddinModule.cs`'s `RibSegmentExpand_OnClick` does the same guard directly,
  then `SafeInvokeWpf(() => { var win = new GLExpandOptions(); win.ShowDialogWithOwner(hwnd); })`
  (no `AddinEntry.cs`-equivalent indirection in this codebase).
- `RibExpandAll`/`RibbonExpand1Level` control-ID references removed from:
  AIPowered's `RibbonControlIds.cs` (the const strings plus all 6 shared enable/disable arrays)
  and its one inline array in `AddinModule.cs`; FinalWorkingCode's `Helpers\RibbonStateHelper.cs`
  (6 separate inline literal arrays - no central control-IDs file in this codebase, so this was 6
  edits instead of 1).
- `RibSegmentExplode` (the sibling "Explode" menu with `RibExpodeAll`/`RibbonExplode1Level`) was
  deliberately left untouched in both codebases - out of scope for this request.

**By Columns fill** - `Utilities\SegmentDiscoverer.cs` (both codebases), orientation threaded via
a new `byColumns` parameter (`SegmentAction(ActionType, byColumns = false)` ->
`FillSegmentHierarchies(byColumns)` -> `ExpandSummaryAccountsAsync(..., byColumns)`):
- `ValidateAreaValuesByColumnAsync` (new): column-wise counterpart of `ValidateAreaValuesAsync` -
  reads across row 1 of the selected area (`area.Cells[1, j]` for `j` in `1..Columns.Count`)
  instead of down column 1, one value per column instead of per row.
- `ExpandSummaryAccountsAsync` (extended): when `byColumns` is true, walks `startCol` across the
  area instead of `startRow` down it, calling the new `InsertHierarchyExpansionByColumn` for each
  summary account found and advancing `startCol` by the inserted-child-count + 1 (mirrors the
  existing `startRow` advance logic exactly, just transposed).
- `InsertHierarchyExpansionByColumn` (new): same child-fetch/progress-message steps as
  `InsertHierarchyExpansion`, hands off to `InsertColumnsAndFillData` instead of
  `InsertRowsAndFillData`.
- `InsertColumnsAndFillData` (new): mirror of `InsertRowsAndFillData` with rows/columns
  transposed - inserts new columns via `xlShiftToRight` (not `xlShiftDown`), bulk-fills the
  anchor row across the new columns with a single `[1, children.Count]` `Value2` array (not a
  `[children.Count, 1]` column write), and if the original area spanned multiple rows
  (`multiRow`), copies the anchor column's other rows across into the new columns' matching rows
  (mirrors the existing multi-column sibling-copy for rows).
- `GetInsertedRowCountAsync` renamed to `GetInsertedChildCountAsync` (orientation-agnostic - just
  returns how many children were inserted, whether as rows or columns; reused by both branches of
  `ExpandSummaryAccountsAsync`).
- `GLSegmentDiscovery.xaml.cs`'s existing `DirectionType`/`WriteConfig` enum (Up/Down/DownAll/
  Right/RightAll/Left) was investigated as a possible reusable mechanism but is a private,
  window-scoped type for an unrelated write path (single scalar values written outward from the
  active cell) - not reused directly, though its per-direction-method dispatch idiom was the
  design precedent for the row/column split above.

**Status**: implemented, both codebases. XML/brace/paren-balance verified via the same
`xml.etree.ElementTree.parse` / bracket-count scripts used throughout this log. Not yet
rebuilt/tested by the user - no Windows/MSBuild toolchain available here.

**Follow-up sync (FinalWorkingCode -> AIPowered)**: user edited FinalWorkingCode's
`GLExpandOptions.xaml`/`.xaml.cs` directly (`btnExpand`'s `Content` changed from `"Expand"` to
`"Insert"` - matching `InsertButtonStyle`'s own default Content, which every other window using
that style just inherits rather than overriding; and a `using GLSense.Helpers;` added). Mirrored
both into AIPowered's copy: `Views\GLExpandOptions.xaml`'s `btnExpand.Content` -> `"Insert"`, and
`Views\GLExpandOptions.xaml.cs` gained `using GLSense.Addin.Core.Helpers;` (this codebase's
equivalent of FinalWorkingCode's `GLSense.Helpers`, per the namespace mapping every other ported
file in this project already follows).

---

## 32. Weekly parity sweep: every FinalWorkingCode file changed in the last 7 days, cross-checked and ported into AIPowered

User asked whether today's `GLLogin.xaml.cs` edits (and everything else changed in
FinalWorkingCode over the past week) had made it into AIPowered. No git repo exists in either
codebase, so the audit used filesystem mtimes (`find -mtime`) plus two parallel research agents
comparing ~19 files for functional parity (given the standard namespace/API mapping conventions:
`GLSense.*` -> `GLSense.Addin.Core.*`, `LogUtility.*` -> `ServiceLocator.Logger?.*`, `AppPaths.*` ->
`ServiceLocator.Paths.*`, `AddinModule.RibbonHelper` -> `ServiceLocator.RibbonController?`,
`AppState.Instance.ExcelApp` -> `ServiceLocator.ExcelApp`, WinForms `MessageBoxIcon`/
`MessageBoxButtons` -> WPF `MessageBoxImage`/`MessageBoxButton`). User's decision on scope: "port
everything found." Nine gaps were found and ported into AIPowered:

1. **`Views\GLLogin.xaml.cs`** - today's edits: `using System.Web;` added;
   `CleanLoginUrl` now trims trailing slashes/backslashes
   (`cleanUrl.TrimEnd('/', '\\')`); `ExtractLoginCookies` now URL-decodes the username cookie
   (`HttpUtility.UrlDecode(c.Value) ?? string.Empty`).
2. **`Views\GLSegmentFunctions.xaml.cs`** - `ResultSection.Visibility = Visibility.Collapsed`
   removed from the `"DFF"`/`"ACCOUNTTYPE"` constructor cases, and `Window_Loaded` now
   pre-populates `txtResult.Text` from the live cell's `Value2` for those two function types
   (previously only did this in FinalWorkingCode).
3. **`Themes\Generic.xaml`** - `SuggestAppendComboBox`'s `IsEnabled="False"` trigger gained
   `<Setter Property="Opacity" Value="0.7"/>` (AIPowered's disabled state was staying at full
   opacity).
4. **`Drilldowns\DD_SL.cs` / `DD_JL.cs` / `DD_BL.cs`** - `BuildApiUrl` was missing the
   `jobDescription` query parameter entirely (only sent `jobName`); all three now send both
   `jobName={type}&jobDescription={encoded}`, matching FinalWorkingCode's REST contract.
5. **`Models\GLJobModel.cs`** - `JobName` renamed to `JobDescription`; `DownloadTooltip`'s 6
   branches restored their emoji prefixes (✅🔄⏳❌🚫) that AIPowered's version had dropped.
6. **`ViewModels\GLSubmittedJobsViewModel.cs`** - `JobRecord` had renamed the API's single
   `description` field into two fields (`name` + `jobName`); reverted back to the single
   `description` field to match FinalWorkingCode's DTO exactly (this was flagged as a
   *potential* `NullReferenceException` risk if the live drilldown-processes API only ever
   returns `description`, not `name`/`jobName` - reverting removes that risk). All read sites
   (`ShouldIncludeJob`, `CreateJobModel`, `GetDrillType`, and one easily-missed
   `job.JobName` reference inside a `DDDatatoWorksheet` call around line 978) updated to match.
7. **`Views\GLBalanceConfigurator.xaml`/`.xaml.cs` + `Helpers\DatePickerTooltipHelper.cs`** -
   FinalWorkingCode's date-range blackout/tooltip feature was missing:
   - `dtpStartDate`/`dtpEndDate` gained `CalendarOpened="DatePicker_CalendarOpenedEx"` in the XAML.
   - `DatePicker_CalendarOpenedEx` (new method in the `.xaml.cs`) reads `vm.Periods` to compute
     the ledger's valid min/max date, sets `DisplayDateStart`/`DisplayDateEnd`, and adds
     `BlackoutDates` ranges outside that window so the calendar visually disables out-of-range
     days.
   - `LoadConfiguratorDataAsync` now calls `dtpStartDate.UpdateTooltip()`/
     `dtpEndDate.UpdateTooltip()` after periods load, so the tooltip's date range reflects the
     ledger actually selected (previously only ever showed the static "Click calendar icon..."
     instruction text set at `OnLoaded`).
   - `DatePickerTooltipHelper.CreateTooltipContent` gained the "Available From:"/"Available
     Until:" (or generic "Available:" fallback) range block, driven by
     `DisplayDateStart`/`DisplayDateEnd` and the tooltip's title text.
8. **`ViewModels\GLLovViewModel.cs`** - the hardcoded Balance Type LOV row was missing `JED`,
   `JEDP`, `JEDU` (`{"PTD","YTD","QTD","PJTD","CTD"}` -> `{"PTD","YTD","QTD","PJTD","CTD","JED",
   "JEDP","JEDU"}`), so the LOV item count for that row matches FinalWorkingCode's 8 instead of 5.
9. **`AppConstants.cs`** - added `BalanceTypePTD/YTD/CTD/JED/JEDP/JEDU`, `ActivityDR/CR`,
   `ActivityFlagActual`, `CurrencyTypeTotal/Entered`, `ActualEncumbranceShort`, `PropLedgerName/
   IsSelected/ShortName`, `DateFormatIso` to match FinalWorkingCode's `AppConstants.cs`. Note:
   `GLConfiguratorViewModel.cs` in AIPowered does **not** yet reference these constants - it uses
   the equivalent hardcoded string literals directly (verified the literal values match exactly,
   e.g. `"PTD"`, `"JED"`, `"A+E"`), so this is a parity/documentation addition, not a behavior
   change; wiring the constants in throughout that ~3000-line file would be a much larger, purely
   cosmetic refactor and was intentionally not attempted. Deliberately **not** copied:
   `DefaultVersion`/`DefaultCommitDate` - AIPowered has its own separate version-centralization
   system (section 14) and these two FinalWorkingCode constants are build-specific, not something
   to blindly mirror.

**Explicitly excluded from this sweep**: `GLSenseExcelFunctions.cs`'s UDF sentinel-value handling
diverges between the two codebases (FinalWorkingCode shows a literal placeholder string in some
error cases; AIPowered surfaces the real Excel error value instead). This was judged to be
AIPowered already behaving *more* correctly than FinalWorkingCode, not a regression, so it was
deliberately left unported.

**Status**: all 9 items ported into AIPowered. XML-well-formedness (`ElementTree.parse`) and
brace-balance verified on every touched file; two files (`GLLogin.xaml.cs`, pre-existing;
`GLBalanceConfigurator.xaml.cs`, pre-existing) show a small paren-count mismatch from the crude
counting method picking up parens inside string literals/comments - confirmed both are pre-existing
and unrelated to the edits made here (each edit was individually paren-balance-checked). Not yet
rebuilt/tested by the user - no Windows/MSBuild toolchain available in this environment.

---

## 33. Windows not centered on screen in the shipped MSI (ported from FinalWorkingCode - fixed in **both** codebases)

Reported as a bug against the FinalWorkingCode MSI build, but `BaseWindow.cs` here has the
identical root cause and was fixed the same way once the FinalWorkingCode fix was confirmed
working.

`CenterWindowInExcel()` (called once from `OnLoaded` when `CenterInExcel` is true) computes
`Left`/`Top` from the window's `ActualWidth`/`ActualHeight` at that instant, positioned
against Excel's window rect. Several things can resize the window *after* that one-time
centering, none of which ever recalculated position:

- `FitToAvailableWorkArea()` (also called once from `OnLoaded`, right after
  `CenterWindowInExcel()`) can shrink `Width`/`Height` to fit the screen's work area.
- `ForceSizeToContentResettle()` - the mechanism built in section 1 to fix the
  SizeToContent blank-gap saga - toggles `SizeToContent` off/on and nudges `Width`/`Height`
  by a full pixel to force a genuine native resize. It's called up to three times per
  window: once synchronously in `OnLoaded` (right after `FitToAvailableWorkArea()`), again
  from `OnContentRendered` (guaranteed post-paint, per section 1.4e), and again from
  `AdjustForDpiChange`'s `autoSized` branch on `WM_DPICHANGED`.

Every one of these changes `Width`/`Height` without ever touching `Left`/`Top`, and a
resize always grows/shrinks anchored at the window's current top-left corner - so each
resettle call silently drifted the window further away from wherever `CenterWindowInExcel()`
originally centered it. This is a direct side effect of section 1's own fix: the more
reliably `ForceSizeToContentResettle()` fires post-paint to fix the blank-gap bug, the more
reliably it also un-centers the window afterward.

Fixed by adding `RecenterAfterSizeChange(previousLeft, previousTop, previousWidth,
previousHeight, newWidth, newHeight)`: both `FitToAvailableWorkArea()` and
`ForceSizeToContentResettle()` now capture position/size before they run, and if the size
actually changed, reposition `Left`/`Top` to preserve the same center point afterward
(clamped to `SystemParameters.WorkArea` so it can't be pushed off-screen). `FitToAvailableWorkArea`
compares `Width`/`Height` directly (it assigns those DPs itself); `ForceSizeToContentResettle`
compares `ActualWidth`/`ActualHeight` instead, since a `SizeToContent`-active window's
`Width`/`Height` DPs aren't reliably kept in sync with its true rendered size, and
`ActualWidth`/`ActualHeight` are only guaranteed fresh right after an `UpdateLayout()` call
(which this method already does several times). The DPI-change path needed no separate
handling - it already re-runs `ForceSizeToContentResettle()` for `autoSized` windows, which
now recenters as part of that same call.

Scoped narrowly: `RecenterAfterSizeChange` is only invoked from these two methods when they
themselves changed the size, so it never interferes with `OnMouseMove`'s manual window-drag
logic (which only touches `Left`/`Top`, never `Width`/`Height`, and isn't called from
either of these methods).

**Status: fixed in both codebases.** See FinalWorkingCode's `CLAUDE.md` (`Utilities\DpiAwareWindow.cs`)
for the original write-up - that codebase uses native WPF `WindowStartupLocation=CenterOwner`
instead of a custom `CenterWindowInExcel()`, but has the exact same
resize-after-centering-without-recentering shape in its own `FitToAvailableWorkArea()`/
`EnsureFitsWorkArea()`.

---

## 34. "COM object separated from its underlying RCW" on Explode All / Explode 1 Level (ported from FinalWorkingCode - fixed in **both** codebases)

`Utilities\SegmentDiscoverer.cs`'s `SegmentAction` caches the source worksheet in a
class-level field (`HrWorksheet = CellActive.Worksheet`) before doing any async work.
Many awaits later, `CreateSingleSheetAsync` reads that cached field
(`HrWorksheet?.Index`, then `HrWorksheet?.Copy(...)`) - but just before that, it calls
`SheetExists`/`GetWorksheetByName` to check whether a sheet with the target name already
exists, and both helpers called `ExcelComHelper.SafeRelease(ws, "Worksheet")`
(`Marshal.FinalReleaseComObject`) on *every* worksheet enumerated that didn't match the
target name - including the source sheet, since the new sheet's sanitized name is
essentially never equal to the source sheet's own name. Since .NET's classic COM
interop layer caches one RCW per underlying COM object (within the same execution
context), the `ws` yielded for that sheet during enumeration is the *same* wrapper as
the cached `HrWorksheet` field - so releasing it there detached `HrWorksheet`'s RCW too,
and the very next lines in the same call threw "COM object that has been separated from
its underlying RCW cannot be used." Fully deterministic on the first child sheet of the
first click, not timing-dependent - and confirmed **not** a cross-AppDomain marshaling
issue (unlike section 25's `SanitizeSheetName` bug): the byte-for-byte identical code in
FinalWorkingCode, which has no AppDomain boundary at all, hits the exact same crash.

Fixed by removing the `SafeRelease` calls from `SheetExists`/`GetWorksheetByName`
entirely - both are lightweight name-lookup helpers with no long-lived object graph to
worry about (unlike Application/Workbook/Worksheets, which is what actually keeps
Excel.exe alive after close, per section 29), so they don't need to force-release
anything, and doing so here was unsafe given `HrWorksheet`'s lifetime. Verified these two
methods are called from nowhere else in the file.

**Status: fixed in both codebases**, user-confirmed working in FinalWorkingCode before
porting here.

## 35. GLSegmentValues/GLSegmentManager: Hierarchy field not cleared when segment changes (ported from FinalWorkingCode - fixed in **both** codebases)

`SegmentSelectorViewModel.SelectedSegment`'s setter kicks off `LoadSegmentValuesAsync()`
for the newly selected segment, which repopulates `HierarchyItems` (the Hierarchy
combo's `ItemsSource`) for the new segment - but nothing cleared `SelectedHierarchy`
itself (the combo's bound `SelectedItem`), so after picking a hierarchy value and then
switching segments, the Hierarchy combo kept showing the previous segment's stale
selection even though it no longer applied. Since `GLSegmentManager` shares this same
`SegmentSelectorViewModel` (see section 26/9), this affected both windows.

Fixed by clearing the `_selectedHierarchy` backing field directly (not through the
`SelectedHierarchy` property setter) whenever `SelectedSegment` actually changes.
Bypassing the property setter is deliberate: setting it normally would also fire
`LoadHierarchySegmentValuesAsync()`, which would run concurrently with (and race
against) the `LoadSegmentValuesAsync()` call already firing for the newly selected
segment - clearing the field directly and raising `OnPropertyChanged` avoids that.

**Status: fixed in both codebases**, user-confirmed working in FinalWorkingCode before
porting here.

---

## 36. Add-in crash/unobserved-exception risk on drilldown hyperlink click and every other Disable/EnableExcelSettings call site (ported from FinalWorkingCode - fixed in **both** codebases)

Found while triaging a colleague's `GLSense_Logs_13-Aug-2026.log` against
FinalWorkingCode: `CommonMethods.EnableExcelSettings()`/`DisableExcelSettings()`
deliberately log-and-`throw` on failure (e.g. a transient `COMException 0x800A03EC`
toggling `DisplayAlerts` while Excel is busy/closing). In FinalWorkingCode's
monolithic `AddinModule.cs`, 5 call sites invoked these unguarded - either before the
enclosing `try`, or bare inside a `finally` - in methods reachable from real `async void`
Excel-event/ribbon handlers, so the exception had no catch to land in and reached
`AppDomain.UnhandledException`, taking the whole add-in down. Confirmed in that log: the
very last thing before a ~52s gap and an add-in restart was exactly this, in
`adxExcelAppEvents1_SheetFollowHyperlink`'s own `finally`.

This codebase's architecture is different (drilldown logic lives in `GLSense.Addin.Core`,
a separate AppDomain, invoked from the host's `AddinModule.cs` via
`OnExcelEvent`/`OnRibbonAction` - both fire-and-forget, `_ = SomeAsyncMethod()`) so an
escaping exception here typically becomes an *unobserved Task exception* rather than an
immediate `async void` crash - a materially different (usually less catastrophic) failure
mode, but the exact same underlying defect: an exception the code clearly intended to be
logged and handled instead escapes uncaught, contradicting this AppDomain's own stated
design goal ("never let an exception escape back across the AppDomain boundary into
AddinModule" - see `AddinEntry.OnExcelEvent`'s doc comment) and, in the one genuinely
`async void` case found (`GLSegmentDiscovery.xaml.cs`'s `BtnSubmit_Click`, a real WPF
button-click handler), carries the identical crash risk FinalWorkingCode hit. The same
call shape (unguarded `Disable` before a `try`, or bare `Enable` in a `finally`) was found
in 16 files across `GLSense.Addin.Core`: `AddinEntry.ResetBalances`,
`Drilldowns\BalanceHighlighter.RibHighlight_OnClick`, `BalanceRefresh.InitializeAsync`/
`CleanupAsync`, `CustomDrilldown.RunCustomDrilldown` and `JournalAttachments.
RunJournalAttachmentFlow` (both reachable from the same `SheetFollowHyperlink` dispatch
that crashed in FinalWorkingCode), `DD_BL.ProcessBLDrilldown`, `DD_JL.ProcessJLDrilldown`,
`DD_SL.ProcessSLDrilldown`, `DD_EP.ProcessEPDrilldown` (via `ExecuteDrilldownProcess`/
`CleanupResources`), `DrillCellHighlighter.RibCellHighlight_OnClick`,
`RangeRefresher.RibRefreshRange_OnClick`, `RowVisibilityProcessor.RowProcessor.
ExecuteAsync`, `Utilities\PeriodsDiscoverer.FillPeriods`, `SegmentDiscoverer.
SegmentAction`, and `Views\GLSegmentDiscovery.xaml.cs`'s `BtnSubmit_Click`.

Fixed by adding the same `CommonMethods.TryDisableExcelSettings(context)`/
`TryEnableExcelSettings(context)` non-throwing wrappers (log-and-swallow) used in
FinalWorkingCode, and switching every vulnerable call site above to use them (pre-`try`
`Disable` calls now `return` early instead of proceeding as if Excel were actually in the
disabled state). Left every `DisableExcelSettings()` call that was already safely inside
its own enclosing `try`/`catch` untouched (e.g. `DD_BL.cs`, `DD_JL.cs`, `DD_SL.cs`'s inner
try, `DrillCellHighlighter.cs`, `PeriodsDiscoverer.cs`, `SegmentDiscoverer.cs`,
`GLSegmentDiscovery.xaml.cs` - all confirmed by reading the surrounding try/catch before
touching anything). `CommonMethods.EnableExcelSettings()`/`DisableExcelSettings()`
themselves are unchanged - their still-guarded callers keep relying on the
throw-on-failure contract.

**Status: build-verified in both codebases** (FinalWorkingCode: normal build; this
codebase: `GLSense.Addin.Core` builds clean with `/p:SignAssembly=false` as a
verification-only override - this sandbox has no access to the real
`GLSense.Contracts.pfx` signing key, unrelated to this fix - the real signed build should
be re-verified once merged in an environment that has it).

---

## 37. Excel crash/freeze double-clicking Insert in the Hierarchy Discoverer (ported from FinalWorkingCode's `11.1.0` - fixed in **both** codebases)

`11.1.0_NewUI` had already independently hit and fixed this same bug in its
`GLSegmentDiscovery.xaml.cs`; that fix was then ported into `11.1.0` (see
FinalWorkingCode's `CLAUDE.md`), and from there into this codebase's
`Views\GLSegmentDiscovery.xaml.cs`.

Root cause: `BtnSubmit_Click` had no re-entry guard, so a second "Insert" click queued on
the message loop while the first write was still running (`WriteValuesToExcelAsync`
awaits between synchronous, in-process Excel COM writes, but never actually blocks
`BtnSubmit_Click` from being re-entered) could start a second overlapping write into a
cell range that already had formulas from the first write. `DisableExcelSettings()` only
ever toggled `ScreenUpdating`/`DisplayAlerts`/`EnableEvents`, leaving `Calculation` on
Automatic - each formula written (`BuildFormula`) references the previous cell in the
chain, so every single `cell.Value` assignment in the write loop dirtied and immediately
recalculated its own entire downstream suffix: an O(n^2) recalculation storm
indistinguishable from a permanent freeze/crash, with `DisplayAlerts=false` hiding any
dialog that might otherwise have hinted Excel was still (uselessly) working.

This codebase's busy-overlay mechanism (an async, `Dispatcher.Yield`-based approach that
keeps the spinner animating on large writes - see the "Testing feedback" comments already
in this file) was already reliable and did **not** need the `PumpDispatcherFrame`/
`PumpEveryNWrites` machinery FinalWorkingCode needed for its own, fully-synchronous
write path - only the re-entry guard and the Calculation fix were actually missing here.

Fixed by adding, in `BtnSubmit_Click`: an early return if `btnSubmit.IsEnabled` is
already `false` (a write in progress); `btnSubmit.IsEnabled = false` for the duration of
the write (restored in `finally`); saving `ServiceLocator.ExcelApp.Calculation`, setting
it to `xlCalculationManual` before the write, doing one `Calculate()` pass immediately
after `WriteValuesToExcelAsync()` completes, and restoring the original `Calculation` in
`finally` regardless of outcome.

**Status: build-verified** (`GLSense.Addin.Core` builds clean with `/p:SignAssembly=false`
as a verification-only override, same caveat as section 36 above).

---

## 38. Actual Flag LOV excludes Budget for unsupported Balance Types; Jobs Monitor sorted by Process ID descending (ported from FinalWorkingCode - fixed in **both** codebases)

Budget is only a valid Actual Flag for PTD/YTD/QTD/PJTD Balance Types - CTD/JED/JEDP/JEDU
don't support it. FinalWorkingCode's `GLConfiguratorViewModel.cs` got a direct fix for
this (`UpdateActualFlagsForBalanceType`); this codebase already has its own numbered
"Issue-N" cross-field-conditional-LOV framework (`UpdateActualFlagsForConditions`/
`UpdateBalanceTypesForConditions`/etc., from the "Add cross-field conditional LOVs to
Balance Configurator" work), so this was ported as **Issue-6** into that framework
instead of copying FinalWorkingCode's method shape directly: added
`IsBalanceTypeUnsupportedForBudget()` (mirrors `IsActivityBeginOrEndBalance`/
`IsCurrencyTypeTranslatedOrConverted`'s style), OR'd it into `UpdateActualFlagsForConditions`'s
existing `hideBudget` computation (Issue-4 already hid Budget for
Translated/Converted/Entered Currency Type - this is additive, not a replacement), and
wired a call to `UpdateActualFlagsForConditions()` into both places `BalanceType` changes
flow through (`OnFieldDependencyChanged`'s `BalanceType` case and `ProcessBalanceType`'s
ref/formula path) - the same two call sites Issue-5's `UpdateActivitiesForConditions()`
call already uses for the same field.

Separately, `GLSubmittedJobsViewModel.ParseAndDisplayJobs` sorted
`.OrderByDescending(j => j.ProcessId)` on the already-stringified `ProcessId`, which
orders lexicographically rather than numerically (e.g. `"9"` sorts above `"10"`, wrong
for a "biggest Job ID first" descending list once IDs cross a digit-count boundary).
Fixed by moving the sort earlier in the pipeline, before `CreateJobModel` converts the
underlying `record.processId` (`long`) to a string - `.OrderByDescending(r => r.processId)`
on the raw `JobRecord` sequence, ahead of `.Select(r => CreateJobModel(r))`.

**Status: build-verified** (`GLSense.Addin.Core` builds clean with `/p:SignAssembly=false`
as a verification-only override, same caveat as section 36 above; FinalWorkingCode's
`GLSense.dll` also compiled clean).

---

## 39. Two small fixes ported from FinalWorkingCode's window-flash/logout-flicker investigation (fixed in **both** codebases); most of that investigation's other fixes don't apply here

FinalWorkingCode went through an extensive investigation (its own `CLAUDE.md` Follow-ups
11-23) into a window cold-start flash and a logout-flow flicker. Most of what came out of
that doesn't translate here as a straight port - checked each one against this codebase's
actual state before deciding what to bring over:

- **`RevealAfterContentRendered`/the whole "park off-screen until ContentRendered" mechanism
  doesn't exist in `BaseWindow.cs` at all** - this codebase already has a different,
  separately-built busy-overlay mechanism for the cold-start flash (see section 1's
  "READ THIS FIRST"), so there's no equivalent opt-in property to broaden here.
- **`Logout()` (`AddinEntry.cs`) has no wait window and never did** - it's already
  fire-and-forget/`async`/`await`ed from `OnRibbonAction`, so it never had
  FinalWorkingCode's UI-thread-blocking `Task.Run(...).GetAwaiter().GetResult()` bug in the
  first place. Building a wait-window-based result UI for it would be a new feature, not a
  fix - out of scope for this pass (confirmed with the user).
- **`EdgeAddinHelper.GetEdgeAddinInstance()` already has its own comment explaining why it
  can't cache the way FinalWorkingCode's did** (different AppDomain, no reference to the
  host's `AddinModule`) - and judges re-scanning acceptable since it's only ever called from
  Login/Logout, not a hot path. Left as-is.
- **`BaseWindow.PositionAroundCenter` already prefers `ActualWidth`/`ActualHeight` over
  `Width`/`Height`** (`double effectiveWidth = ActualWidth > 0 ? ActualWidth : Width;`) -
  the exact fallback FinalWorkingCode's equivalent method was missing. Nothing to port here.
- **`CommonFunctions.GLSenseMessage` never had a duplicate `SetForegroundWindow` call** -
  it just does `win.ShowDialog()` on a `GLMessageWindow` with `ModalToExcel`/`CenterInExcel`
  set, relying solely on `BaseWindow.RestoreOwnerFocusOnClosed` for reactivation. No
  redundant second call existed to remove.

Two real gaps did carry over, both applied here exactly as fixed in FinalWorkingCode:

1. **`BaseWindow.FitToAvailableWorkArea` floors `desiredHeight` against `_initialMinHeight`
   but had no equivalent floor for width.** Added `_initialMinWidth` (captured in
   `CaptureInitialWindowConstraints()`, mirroring `_initialMinHeight`) and floor
   `desiredWidth` against it right alongside the existing height floor. Note: since
   `PositionAroundCenter` here already prefers `ActualWidth` (see above), this specific gap
   was never observed to cause a visible mis-centering bug in this codebase the way it did
   in FinalWorkingCode - this is a preventive parity fix, not a confirmed-bug fix.
2. **`AppState.Reset()` explicitly set `DebugLogs = false`** as part of clearing session
   state on logout - same underlying problem as FinalWorkingCode's reflection-based
   `Reset()` (just via an explicit assignment here instead of reflection iterating every
   property): a user-controlled diagnostic preference getting silently wiped by
   login/session-state cleanup. Removed that one line; every other property in `Reset()` is
   genuinely session/operation state and reset correctly.

**Status: build-verified** (`GLSense.Addin.Core` builds clean with `/p:SignAssembly=false`
as a verification-only override, same caveat as section 36 above).

---

## 40. Release history catalog, timestamp-keyed Versions\ folders, and the standing IGLSenseAddin defensive-call discipline

New subsystem: a permanent, append-only catalog (`ReleaseHistory.json`, a sibling of
`Manifest\` and `Versions\` under `%LOCALAPPDATA%\ORBIT\Excel_Logs\GLSense_Logs_New\`)
of every `GLSense.Addin.Core` release ever adopted on a machine, so a tester can roll
back to any past build without an MSI reinstall. Full design:
`docs/superpowers/specs/2026-08-30-hotreload-release-history-design.md`. Full
implementation plan (10 tasks, several real bugs found and fixed along the way -
worth reading before touching any of this code again):
`docs/superpowers/plans/2026-08-30-hotreload-release-history.md`.

### 40.1 What changed

- `Versions\` folders are now keyed by the release's full timestamp, not version number
  alone: `V{version}_{releaseDateSafe}` (built once, in
  `UpdateBootstrapper.ExtractManifestZipAndAdopt`, via
  `ReleaseHistoryStore.BuildFolderName` - never recomputed anywhere else). This fixes a
  real, confirmed data-loss bug: version numbers can repeat across distinct releases in
  this project (frozen for stretches, see section 14.2), so the old `V{version}`-only
  scheme would silently overwrite an earlier release's DLLs with a same-numbered later
  one, defeating any rollback feature before it could exist.
- `UpdateBootstrapper.ResolveVersionToLoad` now returns a `ResolvedRelease`
  (Version/ReleaseDate/FolderName), not a bare version string - `IGLSenseContext`
  gained a matching `ActiveFolderName` property, which is what `AddinDomainLoader.Load()`
  actually uses to locate the folder (never `$"V{context.Version}"` anymore).
- `RibReload` now opens `GLReloadSourcePicker` (host-side, `GLSense\Views\`) offering
  Online (checks `{LoginUrl}/glsense/projectdlls` - **this server endpoint does not
  exist yet**, client-side only) and Offline (pick a local folder) modes. Both require
  the candidate release to be strictly newer (by `releaseDate`) than what's currently
  loaded.
- A new `RibReleaseHistory` button opens `GLReleaseHistoryBrowser` (also host-side),
  listing the catalog and letting the user load ANY past release - deliberately with
  **no version gate at all**, unlike `RibReload`. Going backward on purpose is this
  window's entire reason to exist; do not add a gate here if you touch this file later.
- A first-ever run on a machine is detected by **`ReleaseHistory.json`'s absence**, not
  by whether the `Manifest\` folder exists (an earlier design was rejected for exactly
  this reason - an ordinary Online/Offline update also populates `Manifest\`
  transiently, so that folder's presence can't distinguish "fresh install" from
  "ordinary update"). A fresh install seeds from an MSI-bundled manifest+zip, wipes any
  stray `Versions\` content, then deletes the whole `Manifest\` folder.

### 40.2 A real bug this surfaced and fixed: the fresh-install path broke the very next ordinary launch

Fresh-install seeding deletes the whole `Manifest\` folder afterward. The very next
ordinary Excel launch triggers `PathProvider.InitializeVersion()` (via `paths.Refresh()`),
which finds `manifest.json` missing and lazily recreates it with **hardcoded default
values** (`Version="11.1.0"`, `ReleaseDate=DateTime.Now`) - unrelated to whatever was
actually just installed. The "no zip, reuse what's installed" fallback branch in
`UpdateBootstrapper.ResolveVersionToLoad` originally recomputed `FolderName` from these
now-wrong `paths.LatestVersion`/`paths.LatestReleaseDate` values, producing a folder
name that didn't match the real extracted folder - the add-in failed to load entirely
on the second ordinary launch, despite a perfectly good, cataloged release sitting on
disk. **Fixed**: that fallback now resolves the active release from the catalog itself
(`ReleaseHistoryStore.ReadAll`, picking the most recent entry whose folder still has
DLLs) - never from `paths.LatestVersion`/`LatestReleaseDate`, which `PathProvider` can
silently regenerate with unrelated values at any time. If you ever see the add-in fail
to load on a launch immediately following a successful one, re-read this section before
re-deriving the diagnosis from scratch.

### 40.3 Standing discipline: every future `IGLSenseAddin` addition must be called defensively

This is the single most important, easy-to-miss consequence of the Release History
browser existing at all, and it is **permanent, not a one-time fix**:

Because the browser can load ANY historical build, and the host (`GLSense.dll`) is
never itself reloaded, **every member ever added to `IGLSenseAddin` from this point
forward must be called by the host wrapped in `try`/`catch`**, tolerating
`MissingMethodException`/`RemotingException` - an older loaded instance may genuinely
not implement a member added after it was built, and that surfaces as a runtime
exception, not a compile error. `IGLSenseAddin.GetLoginInfo()` (added alongside this
feature) is the first, and its own doc comment states this explicitly; its call sites
in `GLReloadSourcePicker.xaml.cs` already do this correctly (treat any failure exactly
like "not logged in"). **If you add a new `IGLSenseAddin` member later, copy this
pattern - do not assume the caller's own try/catch from a different feature will
somehow cover you.**

This risk is directional and does **not** apply to `IGLSenseContext` (also grew a
member here: `ActiveFolderName`). Calls flow host->Addin.Core for `IGLSenseAddin` (the
host, always on the current interface, calling into a possibly-older implementation -
genuine crash risk); `IGLSenseContext` flows the other way (Addin.Core reading a
context object the host constructed against its own, always-current interface). An
older Addin.Core build's own compiled copy of `IGLSenseContext` simply doesn't declare
newer members at all, so its code was never written to reference them - additions there
are inert for old builds, not a crash risk. Only `IGLSenseAddin` additions need the
defensive-call treatment.

### 40.4 Host-side WPF windows must set the Excel owner and guard their own construction

`GLReloadSourcePicker` and `GLReleaseHistoryBrowser` live in `GLSense` (the host
project), not `GLSense.Addin.Core`, specifically so they keep working regardless of
whether Addin.Core is currently loaded, mid-unload, or has never successfully loaded at
all - the whole reason these windows exist is to recover/replace Addin.Core. That means
they can't inherit from `BaseWindow` (`GLSense.Addin.Core\Views\BaseWindow.cs`), which
would normally set the Excel HWND as `Owner` automatically
(`OnSourceInitialized`) and gives every other dialog in this product its
modal-to-Excel/centered-on-Excel behavior for free. Both ribbon click handlers
(`RibReload_OnClick`/`RibReleaseHistory_OnClick` in `AddinModule.cs`) now do this by
hand: `new System.Windows.Interop.WindowInteropHelper(window).Owner =
GlobalsEx.Context.ExcelHandle;` right after constructing the window, before
`ShowDialog()`. **If you add a third host-side WPF window later, copy this pattern too**
- without it, the dialog isn't actually modal to Excel (can drop behind it, user can
click back into Excel and re-trigger the ribbon button that opened it), which is
exactly the class of bug a final whole-branch review caught here that no single task's
own review could have seen in isolation. Both handlers also now set their
`_reloadInProgress` re-entrancy guard **before** constructing the window (not after it
closes), and wrap window construction + `ShowDialog()` in their own try/catch (log +
`MessageBox`, matching this codebase's established ribbon-handler-exception-safety
pattern from section 36) - a `ReleaseHistoryStore.Reconcile` call inside
`GLReleaseHistoryBrowser`'s constructor can throw (a mutex timeout, or a corrupt
catalog file), and that exception used to be able to escape all the way out to
Excel/ADX unguarded.

**Status**: implemented (both codebases: AIPowered only - `FinalWorkingCode` has no
equivalent hot-reload/AppDomain architecture for this feature to apply to). Not yet
rebuilt/tested by the user in a real Excel session.

---

## 41. GLSense.dll + both adxloader stubs: four-round back-and-forth on signing, settled on a cert-expiry-aware skip check for every sign_file.cmd caller (AIPowered-only, build script)

User's real-world experience: once the DigiCert signing certificate expired, Add-in Express
refused to load the add-in at Excel startup because the loader DLLs' signatures were made
with the now-expired cert - even though `sign_file.cmd`'s existing "skip if already validly
signed" check (`signtool verify /pa /q`) still reported them as validly signed. Root cause:
`verify /pa` can keep passing after a signing certificate's own expiry date purely because of
the RFC3161 timestamp countersignature (`/tr .../ /td SHA256`) baked in at signing time -
Windows honors that timestamp to say "this was validly signed at a point when the cert was
good." Add-in Express's own loader-trust check apparently does **not** honor that timestamp
the same way - it appears to check the embedded certificate's validity more directly, so a
stale signature that still `verify /pa`s fine can nonetheless be refused by Add-in Express.

This only matters for the 3 files Add-in Express itself loads/trusts at Excel startup -
`GLSense.dll`, `adxloader.GLSense.dll`, `adxloader64.GLSense.dll` (all signed in
`GLSense\post_build.cmd`). Every other `sign_file.cmd` caller (`GLSense.Contracts`/
`GLSense.Shared`/`GLSense.Loader.Core`/`GLSense.Addin.Core`'s own DLL, plus the two
`e_sqlite3.dll` copies) is a library consumed via ProjectReference/zip, not something Add-in
Express itself evaluates trust on directly - the normal skip-if-already-signed optimization
(avoid burning a signing operation on a rebuild that didn't change the bytes) is still correct
and unchanged for those.

**First fix tried (superseded below)**: added an optional 3rd argument to `sign_file.cmd`,
`"FORCE"` - when passed, skips the `verify /pa` early-exit entirely and always re-signs with
whatever certificate is currently configured in the script, every Release build. `signtool
sign` (no `/as` flag used) replaces an existing signature rather than appending a second one,
so this wouldn't have left old+new signatures stacked. `GLSense\post_build.cmd`'s 3
`sign_file.cmd` calls were changed to pass `"FORCE"` as a 3rd argument.

**Second round - reversed to "don't sign at all"**: the user then asked to remove these 3
files from signing/re-signing entirely rather than force-resign them. `GLSense\post_build.cmd`
briefly had zero `sign_file.cmd` calls for `GLSense.dll`/`adxloader.GLSense.dll`/
`adxloader64.GLSense.dll` - the host project's post_build.cmd did nothing but echo start/
complete banners. This traded the expired-cert-blocks-loading risk for a different real risk,
surfaced when discussing it further: the user is shipping these files inside a digitally
signed MSI, and asked whether that MSI-level signature was enough to avoid SmartScreen/AV
warnings on the DLLs themselves. It is not - signing the MSI package only covers the installer
file's own one-time SmartScreen check at install time; it does not sign (or propagate any
signature to) the individual files the MSI extracts to disk. Those files stay exactly as
signed/unsigned as they were when built, forever, and every subsequent Excel load of an
unsigned `GLSense.dll`/`adxloader*.dll` is a separate trust evaluation - vulnerable to Office
Trust Center's "Require Trusted Publisher for add-ins" policy, AV/EDR heuristics that flag
*unsigned code loaded into a signed, trusted process* (a classic DLL side-loading detection
pattern - Excel is a Microsoft-signed process), and WDAC/AppLocker code-integrity policies -
none of which the MSI's own signature satisfies.

**Third round - re-added plain (non-FORCE) signing**: given that trade-off, the user asked to
re-add signing to these 3 files, "if not signed already" - i.e. the normal
skip-if-already-signed behavior (`sign_file.cmd` called with only 2 arguments, same as every
other project in this solution), not the FORCE mode from round one. At this point the original
expired-cert failure mode was back and unguarded again (plain `verify /pa` still passes via the
timestamp after the cert expires).

**Fourth round - the actual settled fix: make the skip check itself cert-expiry-aware,
solution-wide**: rather than choosing between "always force-resign" (round one, wasteful/
blunt) and "just skip if signed" (round three, vulnerable to the exact incident that started
this), `sign_file.cmd`'s core skip check was rewritten so BOTH of these must hold to skip
re-signing:
  1. `signtool verify /pa` succeeds (still checked first - confirms it's genuinely signed).
  2. The embedded certificate's own `NotAfter` date - read via PowerShell's
     `Get-AuthenticodeSignature -LiteralPath ... | Select SignerCertificate.NotAfter`, NOT
     `verify /pa`'s pass/fail, since that's exactly the check that stays green past cert
     expiry via the timestamp - is still in the future (compared against `Get-Date`).
If either check fails (unsigned, OR signed-but-cert-expired), the file gets (re-)signed
automatically with whatever cert is currently configured - no manual FORCE step needed, ever,
for this specific failure mode. This is implemented once in `sign_file.cmd` itself, so it
automatically applies to **every** caller solution-wide (`GLSense.Contracts`/`GLSense.Shared`/
`GLSense.Loader.Core`/`GLSense.Addin.Core`'s own DLL/`e_sqlite3.dll` x2, plus `GLSense`'s own
3 files) - not just the 3 files that triggered the original incident. This is a strict
improvement for all of them: it can only cause a *needed* re-sign that the old check would
have wrongly skipped, never an unnecessary one.

`GLSense\post_build.cmd`'s 3 calls stay as plain 2-argument calls (no `FORCE` needed anymore -
the improved default check already covers this). `sign_file.cmd`'s `"FORCE"` 3rd argument is
still supported as an explicit unconditional-resign escape hatch, but is no longer the
mechanism for handling cert expiry and no current caller passes it.

**Status**: implemented (cert-expiry-aware skip check, solution-wide), AIPowered only (build
script, no application code touched). Not independently re-verified against a real Excel load
or a real cert-expiry scenario in this pass - the PowerShell `Get-AuthenticodeSignature`/
`SignerCertificate.NotAfter` approach is standard, well-documented behavior, but hasn't been
run against an actual expired-then-renewed cert here.

---

## 42. GLWaitWindow processing title missing or wrong for some drilldowns (ported from FinalWorkingCode - fixed in **both** codebases)

Reported as: the drilldown processing/wait window not showing the drilldown's full name,
or showing the wrong one, for some drilldown types. `Views\GLWaitWindow.xaml`'s `txtTitle`
defaults to "Refreshing Data" until `SetProcessTitle(...)` is called, and three
`Drilldowns\DD_*.cs` classes each had a different gap:

- **`DrilldownBl.ProcessBLDrilldown`** (`DD_BL.cs`, handles ddType `BL`, `BL_JL`, `BL_SL`,
  and `UF`) never called `SetProcessTitle` at all, so the window stayed on the XAML
  default "Refreshing Data" for every one of those four drilldown types, regardless of
  which was actually running.
- **`DrilldownJl.ProcessJLDrilldown`** (`DD_JL.cs`, handles ddType `JL`, `BLDD_SL`, and
  `BLDD_UF` - see the `_ddType` restoration note at the top of this file, and
  `AddinModule.cs`'s `RibJournalDD_OnClick`/`RibBalancesDDToSubLedger_OnClick`/
  `RibBalancesDDToUnified_OnClick`) stored `_ddType` in a field but hardcoded the title to
  the literal string `"Journals Drilldown"` regardless of its value - so the two
  Balances-Drilldown-to-X types launched through this class incorrectly showed "Journals
  Drilldown" instead of their real names.
- **`DrilldownSl`** (`DD_SL.cs`) hardcoded `"Subledgers Drilldown"` (lowercase "l"), which
  only differs from `DrilldownType.SL`'s canonical `[Description("SubLedgers Drilldown")]`
  by casing, but was still inconsistent with the single source of truth for these display
  strings.

`Common\DrilldownMetadata.GetDisplay(DrilldownType)` (backed by `Common\DrilldownType.cs`'s
`[Description(...)]` attributes) already existed as that source of truth in this project
too - it was ported here specifically as a dependency of `DDDatatoWorksheet.cs`'s toast
messages (see the comments at the top of `DrilldownType.cs`/`DrilldownMetadata.cs`) - it
just wasn't wired into these three progress-window title call sites.

Fixed by having `DrilldownBl`/`DrilldownJl` parse their own `_DDType`/`_ddType` field via
`Enum.TryParse<DrilldownType>` and pass `DrilldownMetadata.GetDisplay(ddEnum)` as the
title (falling back to the raw string if parsing fails), and switching `DrilldownSl` to
call `DrilldownMetadata.GetDisplay(DrilldownType.SL)` instead of its hardcoded literal -
identical fix shape to FinalWorkingCode's `DD_BL.cs`/`DD_JL.cs`/`DD_SL.cs`, confirmed to
have the exact same three gaps before porting.

**Status**: fixed in both FinalWorkingCode and AIPowered on `wpfui-removal-phase1`.
Build-verified in FinalWorkingCode (full solution). AIPowered's `GLSense.Addin.Core`
project itself could not be independently rebuilt in this pass - solution and standalone
project builds both failed on a pre-existing, unrelated issue (`GLSense.Contracts.pfx`
strong-name key import, `MSB3325`/`MSB3321`) confirmed present before these edits were
even applied (reproduced by stashing the AIPowered changes and re-running the same
build). The edits mirror FinalWorkingCode's build-verified fix line-for-line against
this project's already-identical `DrilldownMetadata`/`DrilldownType` API.

---

## 43. `GLSense.Shared\Logger.cs`: 20MB log-file rollover used NLog's "Legacy/unstable" archive handler, and archived filenames carried no date (ported from FinalWorkingCode's `Helpers\LogHelper.cs` - fixed in **both** codebases)

`FileName` is a dynamic layout (`${date:format=dd-MMM-yyyy}`), and the archive config
additionally set `ArchiveFileName = "...\GLSense_Logs_{#}.log"`. NLog's own wiki warns
this combination ("Dynamic FileName Archive Logic" + an explicit `ArchiveFileName`) causes
"unexpected archive behavior" - confirmed by tracing NLog's own source
(`FileTarget.cs`'s `CreateFileArchiveHandler`): merely setting `ArchiveFileName` at all,
regardless of its content, forces the `LegacyArchiveFileNameHandler` path, which the
source itself comments as `"Legacy / unstable because file-move can fail because of
file-locks from other applications"` - a real risk here since this target also sets
`KeepFileOpen = true` (an exclusive lock on the active file). Separately, `{#}` is
deprecated syntax in NLog v6 (superseded by `ArchiveSuffixFormat`); its legacy
compatibility shim only strips `{#}` when preceded by `.`/`_`/`-`, so archived files were
named like `GLSense_Logs_00.log`, `GLSense_Logs_01.log` - the date was lost, and a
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
the already-dated active filename. Identical fix shape and root cause to
FinalWorkingCode's `Helpers\LogHelper.cs` - see that project's `CLAUDE.md` for the
standalone-harness and live-Excel-run verification this fix originally got there.

**Status**: ported from FinalWorkingCode's already-verified fix. This project's
`GLSense.Shared` (net481, NLog 6.1.3 via `packages.config`) has the same `ArchiveSuffixFormat`
API as FinalWorkingCode's NLog 6.1.4 - re-verify with a build before release.

---

## 44. GLReloadSourcePicker/GLReleaseHistoryBrowser: Online never enabling, and a round of UX polish (AIPowered only - both are host-side windows, no FinalWorkingCode equivalent)

### 44.1 Root cause: `AppState.Instance.IsLoggedIn` was declared and reset, but never once set to `true`

User report: `GLReloadSourcePicker`'s Online radio button stays disabled even after a
normal, successful login. `InitializeModeAvailability()` gates it on
`GlobalsEx.Addin.GetLoginInfo().IsLoggedIn`, which forwards `AppState.Instance.IsLoggedIn`
(`AddinEntry.GetLoginInfo()`). Grepped the entire solution for every assignment to that
property: `AppState.Reset()` and `GLLogin.xaml.cs`'s `HandleApiError` both set it to
`false` (on logout / API failure), but **no code path anywhere ever set it to `true`** -
confirmed via `grep -r "IsLoggedIn = true"` returning zero hits. The property's own doc
comment ("Not necessarily the same as IsLoginCompleted... a bare successful sign-in")
describes exactly when it should flip true; that assignment was simply never written.
`IsLoginCompleted` (set in `GLCubeDetails.xaml.cs`, once a cube+ledger is chosen) is a
strictly later, stricter milestone than "logged in" and isn't the right gate for Online
mode, which only needs valid credentials/URL to hit `{LoginUrl}/glsense/projectdlls`.

**Fix**: `GLLogin.xaml.cs`'s `HandleApiResult`, right where `SetState("PartialLoggedIn")`
already fires (the moment cookies are extracted and the cube list is successfully
fetched - a bare successful sign-in, before any cube/ledger is chosen), now also sets
`AppState.Instance.IsLoggedIn = true;`. No other call site needed to change - `Reset()`/
`HandleApiError` already correctly reset it to `false`, they just had nothing to undo
before this fix.

### 44.2 GLReleaseHistoryBrowser DataGrid background didn't match the window's

`GridReleases` had no explicit `Background`/`RowBackground`, so the empty area below the
last row (and any area the row `ScrollViewer` doesn't cover) fell back to the DataGrid's
own default, which doesn't match the window's `Background="White"`. Fixed by setting
`Background="White" RowBackground="White" AlternatingRowBackground="White"
BorderBrush="#FFDDDDDD" BorderThickness="1"` explicitly on the `DataGrid` (matching the
`Border` elsewhere in the same window). `AlternationCount` is left at its default (0), so
there was never any alternating-row shading to begin with - this only affects the
non-row-covered background area.

### 44.3 Notes field: made it developer-settable and committable, and found a real cmd.exe bug doing it

User's question: `manifest.json`'s `notes` field (shown in the "Notes" column) is
hardcoded per-Configuration in `post_build.cmd` ("Published by post_build.cmd..."); since
releases often correspond to an OISR ticket, how can that text be supplied and committed
alongside the code change it describes, rather than hand-edited in the script itself?

Added `GLSense.Addin.Core\ReleaseNotes.txt` - a plain text file, committed to source
control, whose **first line** (only) is read by `post_build.cmd` and used as the
manifest's `notes` value if non-blank; blank/missing falls back to the existing generic
per-Configuration message. Workflow: before building for a specific change, put a note
(typically an OISR reference) on line 1, build, commit the file alongside the code
change; clear line 1 again before the next unrelated build (documented in the file's own
header comment) so that note doesn't leak into an unrelated release.

**A genuine, reproduced-by-testing cmd.exe bug turned up implementing this**, worth
recording since it's a general trap, not specific to this feature: the first
implementation used `set /p MANIFEST_NOTES=<"%NOTES_FILE%"` directly, with
`set MANIFEST_NOTES=` as the "not yet set" default and an `if "%MANIFEST_NOTES%"=="" (...)`
fallback. Building and inspecting the actual `manifest.json` produced showed `"notes": ""`
- not the expected fallback text - so this was isolated with standalone repro `.cmd`
scripts (run directly, output captured) rather than guessed at, revealing three
compounding cmd.exe pitfalls:
1. `set /p VAR=<file` does **not** reliably stop at line 1 for an LF-only text file (the
   line-ending convention most editors and this session's own file-writing tool
   produce) - with no CR before the first LF it silently reads the **entire file** into
   the variable instead of just the first line.
2. `set VAR=` (nothing after `=`) **un-defines** the variable rather than setting it to
   an empty string - so if `set /p` then reads a genuinely blank first line, the
   variable can end up fully undefined rather than merely empty.
3. `%VAR:search=replace%` substring-replace syntax on an **undefined** (not just empty)
   variable does not reliably expand to empty - confirmed producing mangled leftover
   literal text, which is what corrupted the parenthesized `echo ... > manifest.json`
   block once the (accidentally huge, multi-line) value from pitfall #1 was involved.

**Fix**: moved the entire "read line 1, trim it, fall back to the per-Configuration
default if blank/missing" job into one PowerShell call (`Get-Content -TotalCount 1`,
which reads exactly one line regardless of the file's line-ending convention, with the
blank-check and fallback also done in PowerShell), piped through a temp file and then a
single plain `set /p` - the same "PowerShell computes -> redirect to temp file -> set /p
reads it" idiom this script already uses for `FILE_VERSION`/`ZIP_CHECKSUM`/`RELEASE_DATE`.
This guarantees `MANIFEST_NOTES` is always assigned from one already-resolved,
non-empty, single-line value, so none of the three pitfalls above can occur regardless of
how `ReleaseNotes.txt` was saved or edited. Verified with three real builds (via a real
MSBuild toolchain available in this environment - see the Verification note below): a
blank-first-line file correctly falls back to the generic message, a file with an actual
note on line 1 correctly produces that exact note in `manifest.json`, and the whole
solution still builds clean afterward.

**Follow-up (same day)**: two refinements per direct user request.
1. `ReleaseNotes.txt` is now a project item (`<None Include="ReleaseNotes.txt" />` in
   `GLSense.Addin.Core.csproj`, alongside `app.config`/`packages.config`) so it shows up
   in Visual Studio's Solution Explorer and can be opened/edited directly from the IDE
   before building, instead of only being reachable by browsing the filesystem.
2. Removed the `if /I "%CONFIG%"=="Release" (...) else (...)` branch that gave Debug and
   Release builds two different generic fallback messages - there is now exactly one
   fallback string (`Published by GLSense.Addin.Core post_build.cmd`), used identically
   regardless of Configuration. `ReleaseNotes.txt`'s first line - not the Configuration -
   is the only thing that determines the notes text now. Re-verified with a real Debug
   build that the single fallback message appears correctly when the file's first line is
   blank.

### 44.4 Minimize/maximize removed from both windows' title bars

Neither window is `BaseWindow`-derived (per section 40.4, they can't be - both must keep
working even when Addin.Core isn't loaded), so neither has access to `BaseWindow`'s
custom `WindowStyle="None"` title bar that other dialogs use to sidestep this same
problem. Plain WPF has no `Window` property that hides the minimize/maximize buttons
while keeping a normal title bar and Close button - `ResizeMode="NoResize"` (already set
on `GLReloadSourcePicker`) only disables/grays them out, it doesn't remove them; the
standard, well-documented workaround is stripping the `WS_MINIMIZEBOX`/`WS_MAXIMIZEBOX`
bits from the native window style once the HWND exists (`SourceInitialized`). Added a new
shared `GLSense\Views\WindowChromeHelper.cs` (`RemoveMinimizeMaximizeButtons(Window)`,
registered as a `<Compile>` item in `GLSense.csproj` - this is an old-style csproj with no
implicit file globbing) and wired `SourceInitialized += ...` in both windows'
constructors. Resizing behavior (`GLReloadSourcePicker`'s `NoResize` /
`GLReleaseHistoryBrowser`'s default resizable) is untouched - only the two buttons are
removed.

### 44.5 Tooltips added to every interactive control in both windows

Per request, every `RadioButton`/`Button`/`TextBox`/`ProgressBar`/status `Border`/`DataGrid`
in both windows now has a `ToolTip` explaining what it does or shows (e.g. `RbOnline`
explains it needs a successful login this session; `BtnReload` explains it stages the
release and interrupts any in-progress operation). `GLReleaseHistoryBrowser`'s "Load This
Release" button's tooltip explicitly notes it has no version gate, unlike Reload's
Online/Offline path - matching the existing code comment on `BtnLoad_Click`.

### 44.6 DataGrid cell-hover tooltips showing the full value

`GLReleaseHistoryBrowser`'s Version/Release Date/Source/Notes columns now show that
cell's own full value as a tooltip on hover (`CellTooltipStyle`, a shared
`DataGridTextColumn.ElementStyle` with `ToolTip="{Binding Text, RelativeSource={RelativeSource Self}}"`
- reads the generated `TextBlock`'s own already-bound `Text`, so it always matches
whatever that column is bound to without a second, separate binding path). Useful mainly
for `Notes`, which can be long enough to truncate. The "Loaded" column (a `●` marker, not
real per-row text) instead gets a static tooltip explaining what the marker means.

### 44.7 Button styles unified between the two windows

Both windows already had a byte-for-byte identical `ActionButton` style, but their
Cancel/Close buttons had no explicit style at all (relying on the default WPF `Button`
chrome) - meaning any future edit to one window's primary-button look had no guarantee of
staying in sync with the other's, and neither secondary button had deliberate
hover/disabled visuals. Gave `ActionButton` an explicit `ControlTemplate` (rather than
just Background/Foreground Setters) with its own `IsMouseOver`/`IsEnabled` triggers -
avoiding the default WPF Button chrome's own theme overlay washing out a custom
Background on hover, the same bug class already fixed once for `GLMessageWindow` (section
4, "Button hover chrome") - and added a matching `SecondaryButton` style (light
background/bordered at rest, filled blue on hover, matching this app's established
light-gray-at-rest/blue-on-hover convention) applied to both Cancel and Close. Both
styles are kept identical, verbatim, in both `.xaml` files (a cross-assembly resource
dictionary wasn't used - the host project has no reference to `GLSense.Addin.Core`'s
theme resources by design, per the AppDomain-isolation architecture).

### Verification note

Unlike most entries in this file, a real Windows/.NET Framework/MSBuild toolchain (Visual
Studio 2022's MSBuild, found at `C:\Program Files\Microsoft Visual Studio\2022\Community\
MSBuild\Current\Bin\MSBuild.exe`) **was** available in this environment. All of the above
was verified with actual builds, not just code review: `GLSense.Addin.Core.csproj` built
clean (`/p:SignAssembly=false` - no real code-signing cert available here, verification
only) and confirmed the 44.3 notes fix end-to-end via the real `post_build.cmd` producing
a correct `manifest.json` for both the blank-notes and real-note cases; `GLSense.csproj`
built clean (`/p:RegisterForComInterop=false` - COM unregister needs admin rights not
available here, unrelated to these changes); the full `GLSense.sln` built clean
end-to-end. Not yet tested live in Excel - a real Reload/Release-History run (confirming
Online actually enables after login, the new tooltips/buttons render as intended, and a
real OISR-style note flows through to the grid) should still happen before this is
considered fully closed.

**Status**: implemented and build-verified (AIPowered only). Not yet tested by the user
in a live Excel session.

### 44.8 Follow-up round: `ReleaseNotes.txt` as a project item, notes no longer branch by
Configuration, DGV header/cell tooltip rules tightened, and "GLSense.Addin.Core" dropped
from every user-facing string in both windows

Three follow-up requests after 44.1-44.7 shipped and were confirmed working:

- **`ReleaseNotes.txt` is now a project item**: added `<None Include="ReleaseNotes.txt" />`
  to `GLSense.Addin.Core.csproj` (alongside `app.config`/`packages.config`), so it shows up
  in Solution Explorer and can be opened/edited directly in the IDE, instead of only being
  reachable by browsing the filesystem.
- **Removed the `if /I "%CONFIG%"=="Release" (...) else (...)` branch** in `post_build.cmd`
  that gave Debug and Release builds two different generic fallback notes strings. There is
  now exactly one fallback (`Published by the GLSense build process`), used identically for
  both Configurations - `ReleaseNotes.txt`'s first line (not `%CONFIG%`) is the only thing
  that determines the notes text now.
- **`ReleaseNotes.txt`'s first line had been edited (outside this session) to a permanent
  description sentence** ("This is the ReleaseNotes.txt file for GLSense.Addin.Core...").
  Since `post_build.cmd` only ever reads line 1 as the build note, that would have silently
  broken the file's whole purpose - every future build would bake in that same description
  instead of falling back to the generic message or an actual per-build note. Moved it back
  down (restoring line 1 as the blank/note slot, matching 44.3's original design) rather
  than leaving it broken or silently discarding the user's edit - the rest of the file's
  wording didn't need to change, since it already didn't repeat the internal project name.

**DGV header/cell tooltip rules, tightened**: 44.6's `CellTooltipStyle` (`ElementStyle` on
the generated `TextBlock`, `ToolTip="{Binding Text, RelativeSource={RelativeSource Self}}"`)
had a real gap - an empty cell's `TextBlock` collapses to near-zero size, so hovering the
rest of that cell's rectangle doesn't hit the `TextBlock` at all. WPF's tooltip lookup then
walks up the visual tree to the nearest ancestor that HAS a `ToolTip` set, which was this
`DataGrid` itself - so an empty cell would incorrectly show the grid's own generic
description as if it were that cell's tooltip. Fixed by moving the tooltip from
`ElementStyle` (targets the `TextBlock`, whose hit-test area can shrink to nothing) to each
column's own `CellStyle` (targets `DataGridCell`, which always fills the full cell rectangle
regardless of content) - `ToolTip="{Binding <Field>}"` by default, with `DataTrigger`s for
both `Value="{x:Null}"` and `Value=""` setting `ToolTipService.IsEnabled="False"` for that
one cell. Disabling the tooltip on the actual hit element stops the ancestor lookup outright
(unlike leaving `ToolTip` unset, which is what let it bubble up in the first place) - so an
empty cell now shows no tooltip at all, matching "if cell is empty then empty else its text"
exactly, with no fallback to the grid-level description. `ElementStyle` (renamed
`TrimmedCellTextStyle`) is now truncation-only. Also added a `HeaderStyle` with a
`ToolTip="<Column Name> - <short description>"` to every column (Loaded/Version/Release
Date/Source/Notes), per the separate "header should show the column name and its short
description" request - headers previously had no tooltip at all.

**"GLSense.Addin.Core" removed from all user-facing text**: both windows repeated the
internal project/DLL name ("Reload GLSense.Addin.Core", "reload GLSense.Addin.Core
immediately", "Every GLSense.Addin.Core release...", etc.) across titles, descriptions, and
tooltips - fine as an internal identifier, not something a business user should see
repeated throughout a dialog. Replaced every occurrence in `GLReloadSourcePicker.xaml` and
`GLReleaseHistoryBrowser.xaml` with the product name "GLSense" (already used in both window
titles - "Reload GLSense Add-in" / "GLSense Release History" - so this makes the body text
consistent with the titles rather than introducing new terminology), and reworded
`post_build.cmd`'s fallback notes string the same way, since that string is exactly what
ends up displayed in the Notes column the user was looking at. Left untouched: code comments
(e.g. `WindowChromeHelper.cs`'s reference to the actual `GLSense.Addin.Core.Views.BaseWindow`
type) and any place a literal, technically-necessary artifact name is being described (e.g.
`post_build.cmd`'s own internal `.csproj`/`.dll` path references) - only user-visible prose
was changed.

**Status**: implemented and build-verified with real MSBuild rebuilds (both `GLSense.
Addin.Core.csproj` alone - confirming the single-fallback notes text end-to-end via a fresh
`manifest.json` - and the full `GLSense.sln`). Not yet tested live in Excel.

### 44.9 GLSense host tooltips looked "plain" next to Addin.Core's - recreated the chrome
style locally, plus tooltips added to GLBalanceConfigurator's Saved Configurations feature

**Tooltip chrome**: user correctly identified that `GLReloadSourcePicker`/
`GLReleaseHistoryBrowser`'s tooltips (44.5/44.6) rendered as plain default WPF tooltips,
while windows in `GLSense.Addin.Core` look noticeably more polished. Traced the difference
to `GLSense.Addin.Core\Themes\GlobalStyles.xaml`'s `SimpleBrowserToolTip` style (`Background
="#FFF9DB"` warm cream, `BorderBrush="#FBB41A"` amber, `Padding="10,8"`, `HasDropShadow=
"True"`, `FontFamily="Segoe UI"`) - applied explicitly to individual controls' `ToolTip`
throughout that project (buttons, checkboxes, textboxes, expanders). The host `GLSense`
project cannot reference `GLSense.Addin.Core`'s compiled resources (separate
assembly/AppDomain, by design - see the architecture notes throughout this file), so the
style had to be recreated rather than shared.

Rather than convert every existing bare `ToolTip="..."` string attribute in both windows
into a verbose explicit `<Control.ToolTip><ToolTip Style="...">...</ToolTip></Control.
ToolTip>` block, added ONE **unkeyed** `<Style TargetType="ToolTip">` (no `x:Key`) to each
window's `Window.Resources`, with `SimpleBrowserToolTip`'s exact Setters. An unkeyed style
applies automatically to every `ToolTip` object resolved anywhere in that window's logical
tree - including ones WPF auto-generates from a plain string `ToolTip="..."` attribute -
so every existing tooltip in both windows (plus `GLReleaseHistoryBrowser`'s
`CellStyle`/`HeaderStyle` `ToolTip` Setters) picked up the new look with zero changes to
the tooltip text/wiring itself.

**GLBalanceConfigurator Saved Configurations tooltips**: the "Save Configuration" feature
(`SavedConfigurationsExpander` - pick/search a saved config via `CmbSavedConfigurations`,
`Save New`/`Update`/`Delete` buttons, and the `TxtNewConfigName`/`Confirm`/`Cancel` name-
entry row that appears after `Save New`) had no tooltips at all, unlike the rest of this
window. Added one to each control, following this file's own already-established
`<Control.ToolTip><ToolTip Style="{StaticResource SimpleBrowserToolTip}"><TextBlock .../>
</ToolTip></Control.ToolTip>` pattern (matching the existing `ChkSign`/`ChkZeroes`/
`TxtFactor` tooltips a little further down in the same file) rather than inventing a new
one:
- `SavedConfigurationsExpander` (the whole section): what it's for.
- `CmbSavedConfigurations`: picking a saved item loads it and enables Update/Delete.
- `btnSaveNewConfig`/`btnUpdateConfig`/`btnDeleteConfig`: what each does, and that
  Update/Delete are only enabled once something is selected.
- `TxtNewConfigName`: explicitly states "Cannot exceed 32 characters" (per direct request -
  the field already enforces this via `MaxLength="32"`, but nothing explained the limit to
  the user before this).
- The name row's `Confirm`/`Cancel` buttons: what each does.

**Status**: implemented and build-verified with real MSBuild rebuilds (`GLSense.Addin.Core.
csproj`, `GLSense.csproj`, and the full `GLSense.sln`, all clean). Not yet tested live in
Excel.

---

## 45. AddinCore hot-reload state colocated with the GLSense assembly, not AppData (AIPowered only)

`Manifest\`, `Versions\`, and `ReleaseHistory.json` (sections 14-40's
hot-reload/release-history subsystem) moved from
`%LocalAppData%\ORBIT\Excel_Logs\GLSense_Logs_New\` into a new `AddinCore\`
folder colocated with `GLSense.dll` itself (`GLSense\bin\{Config}\AddinCore\`
in dev). Motivation: the planned installer (modeled on
`FinalWorkingCode\GLSense`, installing to `%LocalAppData%\ORBIT\
{Manufacturer}\{Product}\`) removes its own product folder on uninstall, but
has no reason to know about the separate `Excel_Logs` tree - left as-is, this
state would become permanent trash after every uninstall, and could collide
with a fresh reinstall. `Logs\`/`Database\`/`Temp\`/`BrowserLogs\`/
`Resources\` deliberately stay under `Excel_Logs`, unchanged - that's
diagnostic/runtime data meant to persist independently of install/uninstall.

**Runtime**: `GLSense.Shared\PathProvider.cs` now derives
`ManifestDirectory`/`VersionsPath`/`ReleaseHistoryFile` from a second root,
`_installRoot` (an `AddinCore` subfolder of a configurable base path), set via
a new static `PathProvider.ConfigureInstallRoot(string)`.
`GLSense\GLSenseContext.cs`'s constructor calls it with
`Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location)` - evaluated
from code inside `GLSense.dll` itself, so it reliably resolves to
`GLSense.dll`'s own folder regardless of Excel's COM-hosting quirks (this is
deliberately NOT `AppDomain.CurrentDomain.BaseDirectory`, which can resolve to
Excel's own directory instead). Every downstream consumer
(`UpdateBootstrapper`, `AddinDomainLoader`, `ReleaseHistoryStore`,
`GLReloadSourcePicker`, `GLReleaseHistoryBrowser`) already went through
`IPathProvider` exclusively - verified by direct code inspection - so this was
the only runtime code change needed.

**Build-time**: `GLSense.Addin.Core\post_build.cmd` now writes its
zip+manifest.json to one uniform `SetupFiles\{Config}\Manifest\` staging
folder (was: Debug->AppData Manifest, Release->this project's own
`Manifests\` folder) - gitignored, transient, regenerated every build.
`GLSense\post_build.cmd` copies from there into its own
`bin\{Config}\AddinCore\Manifest\`, guarded to skip with a warning (not fail)
if Addin.Core hasn't been built yet in that configuration. A new
`Private=False` `ProjectReference` from `GLSense.csproj` to
`GLSense.Addin.Core.csproj` (build-order only, no DLL copy - mirroring the
existing Addin.Core->Loader.Core reference's *ordering* purpose, though that
one deliberately DOES copy its DLL, unlike this one) guarantees Addin.Core's
post-build always finishes first - in a standalone `GLSense.csproj` build, a
whole-solution build, or (the intended single entry point going forward)
`GLSense.Build.csproj` alone.

**Accepted dev-loop trade-off**: rebuilding only `GLSense.Addin.Core` no
longer immediately refreshes the auto-adopt location `UpdateBootstrapper`
reads on next launch/Reload - that now requires `GLSense` (or
`GLSense.Build`) to also rebuild, so its post-build can copy from Addin.Core's
`SetupFiles`. `GLReloadSourcePicker`'s Offline mode (browse-to-a-folder)
remains available for fast Addin.Core-only iteration, pointed directly at
`GLSense.Addin.Core\SetupFiles\{Config}\Manifest\`.

**No migration** of old data at the AppData location - no installer exists
yet, so there's no real installed user base to migrate. Old
`Manifest\`/`Versions\`/`ReleaseHistory.json` under `Excel_Logs` on a dev
machine simply become dead, unread folders after this shipped; delete them by
hand if desired.

**Constraint on the eventual installer**: `PathProvider.Ensure()` creates `Versions\`/
`Manifest\` under the install folder at runtime (not just at build time), so wherever
`GLSense.dll` ultimately gets installed must remain writable by the running Excel
process - fine under `%LocalAppData%\ORBIT\{Manufacturer}\{Product}\` as currently
planned, but would break silently (add-in fails to load, error swallowed into a
`%TEMP%` log by `PathProvider.InitializeVersion`'s catch block) if a future installer
ever retargeted to a locked-down location like `Program Files`.

**Hardened after the final review**: `ReleaseHistoryStore.Append` now skips adding a
duplicate entry when one with the identical (Version, ReleaseDate, FolderName) already
exists, and `PathProvider.ConfigureInstallRoot` now ignores a blank value instead of
storing it. Without the first fix, `GLSense.Addin.Core`'s `SetupFiles` staging folder
being persistent (see the Build-time paragraph above) meant a host-only rebuild that
re-copied an unchanged staged zip+manifest could cause `UpdateBootstrapper` to
re-extract and re-append an identical catalog row on every subsequent Excel launch, even
though nothing new was actually released.

Full design: `docs/superpowers/specs/2026-09-04-addincore-colocated-storage-design.md`.
Full implementation plan: `docs/superpowers/plans/2026-09-04-addincore-colocated-storage.md`.

- **Status**: implemented and build-verified (`GLSense.Build.csproj` built
  clean, standalone, in both Debug and Release, with `-p:SignAssembly=false`
  as a verification-only override for this sandbox's pre-existing missing-
  .pfx-passphrase issue - unrelated to this change). Not yet tested live in
  Excel (no installer exists yet to test uninstall against directly).

**Since discovered, unrelated to this plan's own changes, fixed separately**:
while verifying Task 5 of this plan, a genuine, pre-existing bug turned up in
`sign_file.cmd:112` - inside a delayed-expansion `if !errorlevel! neq 0
(...)` block, the parenthesized phrase `(validly)` was left unescaped, unlike
the otherwise-identical phrase two lines below at line 128
(`^(or could not be read^)`), which correctly escapes its parens. The
unescaped parens broke batch's own `if (...)` block parsing, so any genuinely
clean Release build crashed (exit 255, `"signed was unexpected at this
time."`) the first time it reached a DLL that wasn't already signed. Left
unfixed in this plan's own commits (out of scope - no task in this plan
touched `sign_file.cmd`), but fixed immediately afterward in its own commit
once flagged (`(validly)` -> `^(validly^)`), verified via a standalone repro
isolating just the if-block shape (unescaped form reproduces the exact
crash/exit code; escaped form runs clean) rather than a real Release build,
since that would have triggered real Authenticode signing against the
production cert as a side effect of mere verification.

---

## 46. Excel crash on startup: FileNotFoundException for System.Text.Json, thrown from PathProvider.InitializeVersion (AIPowered only)

Reported live, right after building/merging section 45: opening Excel threw
`System.IO.FileNotFoundException: Could not load file or assembly
'System.Text.Json, Version=10.0.0.9, ...'` from `PathProvider.InitializeVersion()`,
called via `PathProvider..ctor()` -> `GLSenseContext..ctor()` ->
`AddinModule_OnRibbonLoaded`.

**Root cause**: `GLSense.csproj` (the host) has a plain `ProjectReference` to
`GLSense.Shared.csproj`, which copies `GLSense.Shared.dll` itself into `GLSense\bin\
{Config}\` - but classic (packages.config-based) `ProjectReference` does **not**
reliably copy the referenced project's own third-party NuGet references
transitively. `GLSense.Shared.dll` needs `System.Text.Json` (and *its* own further
dependencies - `System.Buffers`, `System.Memory`, `System.Numerics.Vectors`,
`System.Runtime.CompilerServices.Unsafe`, `System.Text.Encodings.Web`,
`System.Threading.Tasks.Extensions`, `Microsoft.Bcl.AsyncInterfaces`,
`System.IO.Pipelines`) for `PathProvider`'s `JsonSerializer` calls (in place since
section 14's manifest.json work) - `GLSenseContext`'s constructor has always built
a `PathProvider` directly, so this dependency was never new. Confirmed via a real
build: `GLSense\bin\Debug\` had `GLSense.Shared.dll` and (oddly) `NLog.dll`, but
none of `System.Text.Json.dll`'s own dependency chain - a genuine gap in this
solution's classic-project reference-resolution, not a logic bug, and not
something section 45's own changes altered (the `GLSenseContext` constructor code
path this exception runs through is unchanged by that section).

**Fix**: added explicit `<Reference>`/`<HintPath>` entries to `GLSense.csproj` for
all 9 of `GLSense.Shared.csproj`'s NuGet-package references (`Microsoft.Bcl.
AsyncInterfaces`, `NLog`, `System.Buffers`, `System.IO.Pipelines`, `System.Memory`,
`System.Numerics.Vectors`, `System.Runtime.CompilerServices.Unsafe`, `System.Text.
Encodings.Web`, `System.Text.Json`, `System.Threading.Tasks.Extensions`) - exact
same version/HintPath as `GLSense.Shared.csproj` already declares, so `GLSense.
csproj`'s own reference resolution copies them locally regardless of
`ProjectReference` transitivity. Verified via a real clean full-chain build
(`GLSense.Build.csproj`) that all 9 now land in `GLSense\bin\Debug\` at the correct
version (10.0.0.9 for the `System.Text.Json` family, matching what `PathProvider`
actually needs - a version-conflict warning appears during build against
`GLSense.Addin.Core`'s own copy of `Microsoft.Bcl.AsyncInterfaces`, which is
`10.0.0.11`, but MSBuild resolves it to the primary/explicit reference here
(10.0.0.9), which is what actually gets copied and is the version `GLSense.Shared.
dll`'s own manifest expects - confirmed by reading the copied assembly's version
directly, not just trusting the warning text).

**If a similar `FileNotFoundException` for a different transitive NuGet
dependency turns up later** (e.g. if `GLSense.Shared`'s own package references
change), the fix pattern is the same: add the missing package(s) as direct
`<Reference>`/`<HintPath>` entries to `GLSense.csproj`, copied verbatim from
whichever project's `.csproj` already has them - don't assume `ProjectReference`
alone is sufficient for a packages.config-based project's transitive
dependencies in this solution.

**Status**: implemented and build-verified (a real clean `GLSense.Build.csproj`
build was run, confirming all 9 DLLs land in `GLSense\bin\Debug\` at the correct
version). **User-confirmed: Excel opens and the add-in loads successfully.**

### 46.1 Follow-up: MSB3277 version-conflict warnings after the fix

Once `GLSense.csproj` had direct references to the 9 packages above, the user's
own rebuild logged `BuildWarnings.txt` full of `MSB3277 "Found conflicts between
different versions"` warnings for 4 of them (`Microsoft.Bcl.AsyncInterfaces`,
`System.IO.Pipelines`, `System.Text.Encodings.Web`, `System.Text.Json`). Root
cause: `GLSense.Shared.csproj` referenced these 4 at version `10.0.9`, while
`GLSense.Addin.Core.csproj` already referenced `10.0.11` of the same 4 packages -
a pre-existing skew between those two projects that simply had no way to surface
as a warning on `GLSense.csproj`'s own build until this section's fix gave it
direct references to compare against Addin.Core's (via the build-order
`ProjectReference` from section 45). Not a new bug - MSBuild's automatic
unification (documented above) was already resolving it correctly at build time,
these were "FYI" warnings, not errors.

**Fix**: rather than leave the noise, aligned `GLSense.Shared.csproj` (+ its
`packages.config`) and `GLSense.csproj`'s matching references onto `10.0.11` -
the version `GLSense.Addin.Core` already uses, and already present locally in
`packages\` (10.0.9/10.0.10/10.0.11 all present, no NuGet restore needed).
Verified via a real rebuild: zero `MSB3277` warnings, and the copied
`System.Text.Json.dll` is now `10.0.0.11` throughout.

**Status**: implemented and build-verified. Not yet confirmed by the user's own
rebuild.

---

## 47. Leadership presentation: "Reload, Don't Reinstall" (GLSense Classic vs. GLSense Modular architecture pitch)

A 9-slide executive deck was built to get leadership approval for standardizing on the
AIPowered hot-reload architecture (branded in the deck as **GLSense Modular**) as
GLSense's delivery model going forward, replacing FinalWorkingCode's single-installer
model (branded as **GLSense Classic** - the internal `AIPowered`/`FinalWorkingCode`
folder names were deliberately not used anywhere in the deck itself, since leadership
doesn't recognize them). Covers: the cost of the current single-installer model, the
host-shim/AppDomain-boundary split architecture (diagram), the deployment-flow
comparison (diagram), the Release History/rollback safety net (diagram), the two
fail-safe design rules that keep the boundary from taking Excel down, an honest
accounting of the added engineering discipline this required, a side-by-side business
comparison table, and a closing ask.

**Link**: https://claude.ai/code/artifact/0b8df48e-a423-4891-b36f-26197e3cb1ea

**Status**: published, not yet shared publicly/with colleagues for comment as of
2026-09-06 - share it via the artifact page's own Share menu before circulating (this
is a manual step on the page itself, not something done from this repo). Once shared
and colleagues start leaving comments on it, those can be triaged and addressed
directly on the artifact.

---

## 48. `Views\AppOverlay.xaml.cs` and multiple `Views\*.xaml.cs`: GLJobsMonitor "Download Logs" blurs but no success/error toast shown, intermittently on repeated clicks (ported from FinalWorkingCode - fixed in **both** codebases) (OISR-22349)

Reported (GLSense MSI): on the Processed Jobs window (`GLJobsMonitor`), selecting a
process and downloading its log sometimes leaves the window blurred with no success
message ever shown - worse the more the user clicked. Correctly suspected as a race
condition by the reporter.

Root cause traced to two compounding gaps, both present here identically to
FinalWorkingCode:
1. None of `GLJobsMonitor.xaml.cs`'s footer buttons (Refresh/Download Logs/Download
   Outputs/Delete/Delete All) had a re-entrancy guard, so a second click before the
   first click's async operation finished started a second, concurrent call into
   `GLSubmittedJobsViewModel`, both driving the single shared `AppOverlayControl`.
2. `AppOverlay.HideBusyAsync()` tracked its storyboard-completion callback in one
   instance field, `_hideBusyHandler`. When two `HideBusyAsync()` calls raced (from two
   overlapping operations, or from the busy overlay's own Cancel button firing
   `HideBusyAsync()` while the operation's own completion code called it again a moment
   later - `cancelAction` doesn't actually cancel the underlying async work, it only
   hides the overlay early), the second call unsubscribed and discarded the first
   call's completion handler before it ever fired, and restarted the fade-out
   storyboard from scratch. The first call's `TaskCompletionSource` was then never
   completed, so its `await HideBusyAsync()` - called right before the success/error
   toast in every caller (e.g. `GLSubmittedJobsViewModel.DownloadLogsAsync`) - hung
   forever, and that toast never showed, while the overlay was left in whatever visual
   state the second call's animation produced.

Fixed in two places, mirroring FinalWorkingCode's fix exactly:
- `AppOverlay.HideBusyAsync()`: added a `_pendingHideBusyTcs` list. If a hide animation
  is already in flight (`_hideBusyHandler != null`) when a new `HideBusyAsync()` call
  arrives, it no longer steals/restarts the storyboard - it adds its
  `TaskCompletionSource` to the pending list and lets the in-flight animation's
  completion handler (`CompletePendingHideBusy()`) resolve every pending caller at
  once. This is shared infrastructure used by every window hosting an `AppOverlay`, so
  it protects all of them, not just GLJobsMonitor.
- Per-window re-entrancy guards, added to the same set of windows found affected in
  FinalWorkingCode's audit (this project's equivalents were confirmed to have the
  identical unguarded shape before fixing): `GLJobsMonitor.xaml.cs` (all five footer
  buttons plus the initial `Window_Loaded` load - one shared `_actionInProgress` flag +
  `SetActionButtonsEnabled(bool)`), `GLDrilldownCustomization.xaml.cs`
  (`BtnSaveLocally_Click`), `GLLOVs.xaml.cs` (`CmdSubmit_Click`),
  `GLRollerGroups.xaml.cs` (`BtnOK_Click`), `GLSegmentValues.xaml.cs` (`BtnOK_Click`) -
  each via `if (_actionInProgress) return;` + disabling its own button for the
  duration. `GLCubeDetails.xaml.cs`
  (`BtnValidateCube_Click`/`BtnOK_Click`) and `GLUserConfig.xaml.cs`
  (`CmdSave_Click`/`CmdReset_Click`) got a narrower, same-button-only guard (`if
  (!btn.IsEnabled) return;`) rather than a guard shared across both buttons in the
  pair, since those two already use a shared `_activeCancellation` field so that
  clicking one deliberately cancels an in-flight operation from the other (e.g. OK
  cancelling an in-flight Validate) - existing, intended behavior this fix does not
  change. `GLUserConfig.xaml.cs`'s Save/Reset buttons have no `x:Name` in XAML, so the
  guard toggles `IsEnabled` via `sender` instead of a named field.

Ported identically from the `11.1.1` branch's fix (build-verified there and here via
`GLSense.Addin.Core.csproj` with `/p:SignAssembly=false` to route around an unrelated
local `GLSense.Contracts.pfx` import failure on this machine).

**Status: fixed in both FinalWorkingCode and AIPowered, on both `11.1.1` and `11.1.2`.**
See FinalWorkingCode's `CLAUDE.md` for the original write-up this section mirrors.

---

## 49. `AddinEntry.cs`: no confirmation before deleting a saved drilldown customization (ported from FinalWorkingCode - fixed in **both** codebases) (OISR-22371)

`DeleteDrilldownCustomization()` deleted the saved customization for the selected cube
(`DrilldownMetadataXmlStore.Delete`) immediately on click, with no chance to back out of
an accidental click. Fixed by prompting with the existing `GLMessageWindow` (via
`CommonFunctions.GLSenseMessage(..., MessageBoxImage.Question, MessageBoxButton.YesNo)`)
before deleting, with wording calling out that the deletion cannot be undone - mirrors
FinalWorkingCode's `AddinModule.cs::RibDDDeleteConfiguration_OnClick` fix exactly, just
using this project's WPF `MessageBoxImage`/`MessageBoxButton` enums instead of the
monolith's WinForms `MessageBoxIcon`/`MessageBoxButtons`. Anything other than `Yes` (`No`,
or closing the window) returns without touching the store.

Ported identically from the `11.1.1` branch's fix (build-verified there and here).

**Status: fixed in both FinalWorkingCode and AIPowered, on both `11.1.1` and `11.1.2`.**

## 50. `ViewModels\GLConfiguratorViewModel.cs`: Budget accidentally hidden from Actual Flag when Balance Type is CTD (ported from FinalWorkingCode - fixed in **both** codebases) (OISR-22369)

`IsBalanceTypeUnsupportedForBudget()` only recognized PTD/YTD/QTD/PJTD as supporting
Budget, so CTD fell into the "unsupported" branch and `UpdateActualFlagsForConditions()`
hid `Budget` from the Actual Flag dropdown whenever Balance Type was CTD - even though
Budget is a valid Actual Flag for CTD, and this project's own `UpdateBalanceTypesForConditions()`
already keeps CTD in the rebuilt `BalanceTypes` list regardless of Actual Flag (i.e.
CTD+Budget was always meant to be valid in that direction; `IsBalanceTypeUnsupportedForBudget()`
just never matched it in reverse). Fixed by adding `AppConstants.BalanceTypeCTD` to the
`budgetSupportedTypes` array. Same root cause and fix as FinalWorkingCode's
`IsBalanceTypeSupportingBudget()`, just the inverted ("unsupported") predicate this
project's port uses.

Ported identically from the `11.1.1` branch's fix (build-verified there and here).

**Status: fixed in both FinalWorkingCode and AIPowered, on both `11.1.1` and `11.1.2`.**

## 51. `Utilities\CommonMethods.cs` / new `Utilities\ComMessageFilter.cs`: Excel hangs on Hide Rows with Zeros / Unhide Rows if the user clicks into Excel while the process popup is showing (ported from FinalWorkingCode - fixed in **both** codebases, AIPowered on `11.1.2` only) (OISR-22374)

Reported via `GLSense_Logs_10-Sep-2026.log` (GLSense 11.1.0). `RowVisibilityProcessor`'s
hide/unhide loop (FinalWorkingCode: `AddinModule.RowProcessor.ExecuteAsync`) disables
`ScreenUpdating`/`DisplayAlerts`/`EnableEvents`, shows `GLWaitWindow` non-modally, then
loops setting `RowHeight` on Excel COM ranges with yields between batches. Because the
popup is non-modal and the loop repeatedly yields to the message pump, a user click into
Excel during that window races with GLSense's own in-flight COM calls - Excel's
automation layer rejects the incoming call as busy (`COMException 0x800AC472`,
`VBA_E_IGNORE`). Neither codebase had an `IOleMessageFilter`/`CoRegisterMessageFilter`
registered anywhere, the standard mechanism that would otherwise retry a busy-rejected
automation call transparently instead of throwing. That exception then cascaded into
cleanup: `CommonMethods.EnableExcelSettings()` set `ScreenUpdating`/`DisplayAlerts`/
`EnableEvents` back to `true` sequentially with no per-property handling - if the first
line hit the same busy rejection, the method threw immediately and never reached the
other two properties, and `TryEnableExcelSettings` just logged and swallowed it with no
retry, leaving `ScreenUpdating` stuck at `false` - Excel stops redrawing and looks
completely hung.

Fixed identically to FinalWorkingCode's fix (see that repo's `CLAUDE.md`), re-pointed to
this project's `ServiceLocator.ExcelApp`/`ServiceLocator.Logger` instead of
`AppState.Instance.ExcelApp`/`LogUtility`:
1. New `Utilities\ComMessageFilter.cs` (identical logic, just the namespace changed):
   registers the OLE busy-retry `IOleMessageFilter` in `AddinEntry.Initialize()` (this
   project's equivalent of `AddinModule_AddinInitialize` - the host calls this once per
   AppDomain load/hot-reload), revoked in `AddinEntry.Shutdown()`.
2. `CommonMethods.cs`: `DisableExcelSettings()`/`EnableExcelSettings()` now set each of
   the three properties independently through a `TrySetComProperty()` helper that
   retries up to 3 times (150ms apart) on a `COMException` before giving up, instead of
   abandoning the remaining properties when one throws. `DisableExcelSettings()` also
   rolls back whatever it did manage to disable if it can't fully succeed.

Build-verified (`GLSense.Addin.Core.csproj`, Debug config, `/p:SignAssembly=false` for
this local verification only since `GLSense.Contracts.pfx` needs a password not
available non-interactively in this environment - a pre-existing, unrelated build
environment limitation, not something this fix touched or changed).

Per request, ported to AIPowered on `11.1.2` **only** (not `11.1.0`/`11.1.1`) - see
FinalWorkingCode's `CLAUDE.md` for the full `Show()`/`ShowDialog()` audit (found the
identical non-modal `GLWaitWindow` exposure in `BalanceRefresh`, `DD_BL`, `DD_JL`,
`DD_SL`, `DD_ExcelPrecedents`, `DrillCellHighlighter`, `PeriodsDiscoverer`,
`SegmentDiscoverer` - all covered by this same fix since they route through the same
`CommonMethods.Disable/EnableExcelSettings`).

**Status: fixed in FinalWorkingCode on `11.1.0`, `11.1.1`, and `11.1.2`; fixed in
AIPowered on `11.1.2` only (not ported to AIPowered `11.1.0`/`11.1.1`, per request).**

## 52. `Views\GLDrilldownDeleteCustomization.xaml(.cs)` / `AddinEntry.cs`: blank cube-name tooltip, empty types listed, wrong selection color, and DataGrid clipping its last row (ported from FinalWorkingCode - fixed in **both** codebases, AIPowered on `11.1.2` only) (OISR-22390)

Follow-up round of fixes to the Delete Drilldown Customizations picker (see item 49
above for the original per-type picker feature this window was built from). All four
issues were reported live against FinalWorkingCode's window and fixed there first; this
port carries the same fixes across with only the usual `BaseWindow`/`ServiceLocator`
naming adjustments (see this window's own header comment) - no logic changes.

1. **Types with 0 columns saved were still listed as deletable**: `AddinEntry.
   DeleteDrilldownCustomization()` passed `DrilldownMetadataXmlStore.
   GetSavedTypeSummaries(wb, cubeId)` straight to the picker with no filtering. Fixed by
   filtering to `RecordCount >= 1` before both the "nothing saved" safeguard and the
   window construction, matching FinalWorkingCode's `AddinModule.
   RibDDDeleteConfiguration_OnClick`.
2. **Row-selection color matched Segment Configurator's unrelated "summary account"
   highlight** (`#FFF8E1`) instead of the `#9bcee4`/`#2E86AB`/white scheme every other
   DataGrid in the app uses for a real "selected" row (`GLCubeDetails`, `GLJobsMonitor`'s
   native trigger, `GLSegmentValues`/`GLSegmentRef`'s primary grids, `GLLOVs`). Changed
   the checkbox-driven `IsSelected` `DataTrigger` in `GLDrilldownDeleteCustomization.xaml`
   to the same three setters.
3. **Cube Name tooltip showed the label but a blank value**: the tooltip's value
   `TextBlock` used `{Binding Text, ElementName=txtCubeName}` - `ElementName` bindings
   can't resolve across a `ToolTip`'s own separate `NameScope`, so the binding silently
   returned nothing. Fixed by naming the tooltip's own value `TextBlock`
   (`txtCubeNameTooltip` - still reachable as a code-behind field regardless of
   `NameScope`, since `x:Name` field-generation isn't affected by it) and setting its
   `Text` directly in the constructor alongside `txtCubeName.Text`.
4. **DataGrid intermittently clipped/scrolled its last row even for 2-4 rows**: WPF
   measures a Grid `Star` (`Height="*"`) row as effectively zero-height whenever the Grid
   itself is measured under an infinite constraint - exactly what `BaseWindow.
   FitToAvailableWorkArea` does (`root.Measure(Infinity, Infinity)`) to auto-size this
   window to its content. So the DataGrid's real row count never contributed to the
   window's computed height at all - confirmed on the FinalWorkingCode original: a 2-row
   cube and a 4-row cube opened at the identical window height, with the 4-row case's
   grid then too short for its own content. A `RowDefinition`'s (or a child's own)
   explicit `MinHeight` IS honored even under this "Star measured as zero" behavior, so
   `dgTypes.MinHeight` is now set explicitly in the constructor to the DataGrid's real
   required height - column header (38) + one row (36) per saved type - plus a 24px
   slack buffer (a real 4-row test showed the exact sum alone still clipped the bottom
   row by roughly half its height, from a rounding/DPI difference between the infinite
   measure pass and the window's real, finite Arrange pass). Also added
   `EnableRowVirtualization="False"` to the DataGrid (this list is never more than the 4
   known drilldown types, so the cost is negligible) - carried over from the
   FinalWorkingCode fix for parity, though the `MinHeight` change is what actually
   resolves the clipping.

Unlike FinalWorkingCode's version of this window, `GLDrilldownDeleteCustomization.
xaml.cs` here does **not** add a `Loaded`-triggered `RefreshWindowLayout()` call -
`GLSegmentValues.xaml.cs`'s own header comment already documents that `BaseWindow`
re-applies DPI/work-area layout on its own `Loaded`/`SourceInitialized` handlers, making
an explicit call redundant on this project's `BaseWindow` (unlike FinalWorkingCode's
`DpiAwareWindow`, where it was added as an extra safety net). The `dgTypes.MinHeight` fix
alone is sufficient here since it's set before the window is ever shown, so `BaseWindow`'s
own first automatic measure pass already sees it.

`DrilldownMetadataXmlStore.Save` in this codebase never had FinalWorkingCode's
testing-only `LogUtility.LogInfo(rawJson)` line ported over in the first place (it already
only logs via `LogDebug`/`LogWarn`), so there was nothing to change here for that part of
the FinalWorkingCode fix.

Build-verified (`GLSense.Addin.Core.csproj`, Release config, `/p:SignAssembly=false` for
this local verification only - same pre-existing, unrelated `GLSense.Contracts.pfx`
password limitation as item 51 above).

Per request, ported to AIPowered on `11.1.2` **only** (not `11.1.0`/`11.1.1`/`main`) -
this whole picker feature doesn't exist on those other branches/`main` yet (only on
FinalWorkingCode's `11.1.0`/`11.1.1`/`11.1.2` and AIPowered's `11.1.2`).

**Status: fixed in FinalWorkingCode on `11.1.0`, `11.1.1`, and `11.1.2`; fixed in
AIPowered on `11.1.2` only, per request.**

## 53. Host DLL signing moved out of `GLSense\post_build.cmd`, into the (not-yet-built) HOST add-in installer project

Go-live prep. Section 41 settled on a cert-expiry-aware skip check so `GLSense.dll`/
`adxloader.GLSense.dll`/`adxloader64.GLSense.dll` get (re-)signed automatically on every
Release rebuild whenever they're unsigned or their embedded cert has expired - correct
behavior, but it means every developer's local Release rebuild burns a real DigiCert
Keylocker signing operation (network round-trip to DigiCert's timestamp/signing service)
for files that only actually need to be trustworthy once: at the point they're packaged
into the MSI the user installs. User's call: since the MSI "is installed once and rarely
changes," move signing of these 3 files into the new HOST add-in installer project
(not yet built) instead, so it happens once per release build, not once per dev rebuild.

**Explicitly NOT a repeat of section 41's "round 2" mistake**: that earlier attempt
removed signing from these files with nothing replacing it, discovered only after the
fact that an MSI's own Authenticode signature does not propagate to the individual files
it extracts, and had to re-add signing here. Confirmed with the user before making this
change: the new HOST installer project's own build step will sign the actual
`GLSense.dll`/`adxloader.GLSense.dll`/`adxloader64.GLSense.dll` bytes itself (e.g. via its
own `sign_file.cmd`-style step against its staged output), not merely sign the resulting
`.msi` wrapper. As long as that holds, removing the per-dev-rebuild signing here is safe -
Add-in Express's loader-trust check and Office Trust Center/AV heuristics only ever see
whatever ships inside the MSI, never these projects' own `bin\Release\` output directly.

**Changed**: removed the three `call "%SOLUTION_DIR%\sign_file.cmd" ...` lines for
`GLSense.dll`/`adxloader.GLSense.dll`/`adxloader64.GLSense.dll` from
`GLSense\post_build.cmd`, replacing the surrounding comment block with an explanation of
where signing now happens and why removing it here doesn't repeat section 41's mistake.
Updated `GLSense.Build\post_build.cmd`'s summary echo (the "Host add-in output:" block)
to explicitly call out that these 3 files are now unsigned at this stage, pointing at this
section, so a future reader scrolling that build-summary output isn't misled into
thinking `[sign_file]` ran for them.

**Deliberately left unchanged**: `sign_file.cmd` itself (still shared infrastructure - its
cert-expiry-aware skip-check logic, and its own header comment's historical account of
why that check exists, are still accurate and still used by every other caller).
`GLSense.Addin.Core.dll`/the two `e_sqlite3.dll` copies (signed in
`GLSense.Addin.Core\post_build.cmd`) - also unaffected; not requested, and that DLL is
loaded into a separate, hot-reloadable AppDomain via a different trust path
(`AddinDomainLoader`/`UpdateBootstrapper`'s manifest+zip mechanism, not Add-in Express's
COM-registration loader-trust check that specifically flagged the 3 host files in
section 41), so the same expired-cert failure mode hasn't been confirmed to apply there
the same way.

**PARKED - explicitly unresolved, revisit once the HOST installer project exists**:
`GLSense.Contracts.dll`/`GLSense.Shared.dll`/`GLSense.Loader.Core.dll` still self-sign in
their own `post_build.cmd` at every dev Release rebuild (untouched by this pass) - they
also ship inside the host's output folder and inside the MSI, so the exact same "sign once
at installer-build time instead of on every dev rebuild" reasoning applied to the 3 host
files above could plausibly extend to these 3 libraries too. **Deliberately not decided
either way here** - user asked specifically about "GLSense (host)" this round, and this
question is being parked on purpose rather than resolved by assumption. Do not silently
extend or silently rule out installer-time signing for these 3 libraries on your own -
raise it explicitly as an open decision once the HOST installer project is actually being
built, and let the user decide then, with the installer project's real shape in front of
them.

**Not yet done**: the HOST add-in installer project itself doesn't exist yet - this
change only removes signing from the dev-build path; there is currently no build step
anywhere that signs these 3 files at all until that installer project is built and wired
up with its own DLL-signing step. Until then, a Release build's `GLSense\bin\Release\`
output is unsigned - this is expected and intentional, not a regression, but worth
remembering if anyone side-loads that raw `bin\Release\` output into Excel directly
(bypassing the not-yet-built installer) and hits the same Add-in-Express-refuses/AV-flags
symptom section 41 first diagnosed.

**Status**: implemented, AIPowered `11.1.2` only (batch-script change, no application code
touched - no build verification needed/possible beyond confirming the `.cmd` files still
parse; not yet exercised via a real Release rebuild in this pass).

---

## 54. HOST installer prep, Phase-1: `Resources\` folder in the `GLSense` host project + orbit icon on the two host-side windows

First step of building the new HOST add-in installer project (see section 53's parked
signing decision, which that installer project will eventually resolve). Ported the two
branding assets FinalWorkingCode already had - `Images\OrbitGLSense.ico` and
`Images\orbit_bitmap.bmp` - into a new `GLSense\Resources\` folder in AIPowered's host
project (deliberately in `GLSense`, not `GLSense.Addin.Core` - matches where the user
asked for it, and where the two windows that use the icon already live per section 40.4's
"host-side windows, no Addin.Core reference" rule). Added both as `<Resource Include=...>`
in `GLSense.csproj`, the same WPF Resource build action FinalWorkingCode uses for its own
copies (`GLSense.csproj` line ~509-510) - not `<EmbeddedResource>`, which is a different
build action already used in this same project for `AddinModule.resx`.

Wired `OrbitGLSense.ico` as `Window.Icon` on both `GLReloadSourcePicker.xaml` and
`GLReleaseHistoryBrowser.xaml` (section 40's two host-side windows) - `Icon="/GLSense;
component/Resources/OrbitGLSense.ico"`, matching the pack-URI convention this codebase
already uses for `orbit_logo.png` in `GLAbout.xaml` (`/AssemblyName;component/Folder/
file`), just with `GLSense` as the assembly instead of `GLSense.Addin.Core`. This puts the
orbit icon in these two windows' own title bar/taskbar/Alt-Tab icon, which is what "refer
to orbit icon on the header" means for a plain `<Window>` with no custom title-bar chrome
(neither window inherits `BaseWindow`, so there's no `IconSymbol`/custom-header-glyph
mechanism to hook into here the way section 4's `BaseWindow.IconSymbol` works for
Addin.Core windows).

`orbit_bitmap.bmp` is not referenced by any code/XAML yet - copied over per the request
("images... orbit_bitmap.bmp and OrbitGLSense.ico") for the installer project to use later
(FinalWorkingCode's own `OrbitGLSense.vdproj` uses it as setup-UI banner art), not because
anything in this pass needed it.

**Status**: implemented, AIPowered `11.1.2` only. Verified by parsing the edited
`.csproj`/`.xaml` files as XML (well-formed) - no Windows/MSBuild toolchain available in
this environment to actually build and confirm the icon renders. Not yet rebuilt/tested
by the user.

---

## 55. Signing-quota concern: tried, then reverted, a `GLSENSE_SKIP_SIGNING` dev-mode opt-out - the actual answer was already free (build in Debug)

User rebuilt the whole solution in Release right after section 53/54 landed, to confirm
the host DLL signing removal took effect (it did). But the same rebuild log showed
`GLSense.Contracts.dll`/`GLSense.Shared.dll`/`GLSense.Loader.Core.dll`/
`GLSense.Addin.Core.dll`/both `e_sqlite3.dll` copies all getting freshly (re-)signed, and
the user raised a real, urgent concern: DigiCert Keylocker signing operations are
metered/purchased in bulk, and routine local dev/testing in Release config was about to
burn through that quota fast, requiring a repurchase - `GLSense.Addin.Core` in particular
is the project this codebase's entire hot-reload dev loop is built around iterating on
constantly (see PORTING_GUIDE.md/section 1's saga), so nearly every dev cycle would hit
this, not just an occasional full Rebuild.

**Two attempts were made and both were reverted - read this before re-inventing either
one:**

1. **First attempt**: added a `GLSENSE_SKIP_SIGNING` environment variable to
   `sign_file.cmd`, checked before everything else (even `FORCE`) - if set, skip signing
   entirely. Recommended setting it via `setx GLSENSE_SKIP_SIGNING 1` + restarting Visual
   Studio.
2. **User immediately and correctly identified why that recommendation itself was
   dangerous**: a `setx`-set variable is written to the current user's environment in the
   registry and survives indefinitely - every future VS session, every future day, until
   someone remembers to manually remove it. Set it once during a busy week to save quota,
   get pulled onto something else, come back later in a rush and Rebuild/ship without
   remembering it's still set - every Release build since would have been silently
   unsigned, with only an easy-to-miss `[sign_file]` log line as the only record. A
   per-machine, sticky, invisible opt-out is a real footgun for exactly the "go live
   soon, moving fast" situation this whole engagement is in.
3. **Second attempt, addressing that specific flaw**: replaced the `setx` recommendation
   with `BuildDevMode.cmd` (new script, solution root) - it set `GLSENSE_SKIP_SIGNING=1`
   only in its own process before launching `devenv.exe` as a child, so only that one VS
   instance built unsigned, and opening VS normally afterward reverted to always-on
   signing with nothing to remember to undo. Layered with defense-in-depth for anyone who
   still set it persistently anyway: a `_DEV_UNSIGNED_BUILD.txt` marker file dropped next
   to any skipped-signing output (auto-cleared the next time that folder was genuinely
   re-signed), and `GLSense.Build\post_build.cmd` (last project to build) scanning for
   those markers and printing an unmissable warning banner at the very bottom of the whole
   solution's build output if any were found.
4. **User questioned whether even the session-scoped launcher was worth keeping** - a
   fair challenge: a long-running VS session opened via `BuildDevMode.cmd` could still be
   used, hours later, to produce what someone *intends* as a real build without
   remembering that instance is still in dev mode - the marker/banner defense helps, but
   doesn't make the underlying "this VS instance quietly produces unsigned Release output"
   design fully safe. That prompted re-examining whether the entire mechanism was even
   necessary.
5. **The actual answer was already sitting there, free, with no new mechanism needed**:
   `GLSense.Addin.Core\post_build.cmd`'s own header comment states the zip+manifest.json
   publish pipeline (the thing routine Addin.Core dev iteration - the Reload button,
   `GLReloadSourcePicker`'s Offline mode - actually depends on) runs identically in
   **both Debug and Release, with no per-Configuration branching at all**. Signing is the
   *only* thing Release config adds over Debug for this project. Since nobody would ever
   mistake a Debug build for a real release candidate (unlike a "looks-like-Release but
   secretly unsigned" dev mode), routine `GLSense.Addin.Core` iteration should simply be
   done in **Debug** config - zero signing operations burned, zero risk of ever
   accidentally shipping something unsigned, and no new tooling/mode to remember at all.
   Release config should be reserved for when a genuinely signed, install-candidate build
   is actually wanted - at which point paying for the signing operation is the whole
   point, not a cost to avoid.

**Fully reverted** (back to the state right after section 54): `sign_file.cmd` and
`GLSense.Build\post_build.cmd` restored to their pre-`GLSENSE_SKIP_SIGNING` content
(commit `2f9b8fb`); `BuildDevMode.cmd` deleted entirely. `sign_file.cmd` is back to just
the section-41 cert-expiry-aware skip check, nothing else.

**If the signing-quota concern comes up again**: the answer is "build `GLSense.Addin.Core`
in Debug for routine iteration" - not a dev-mode signing bypass. If a future need for
Release-config iteration ever turns up (e.g. testing actual Add-in Express loader-trust
behavior, or debugging the eventual installer project itself), treat the resulting
signing operations as a small, bounded, accepted cost of deliberately wanting Release
output, not a recurring problem to engineer around again.

**Status**: reverted, AIPowered `11.1.2` only. Both attempts were real, reasoned steps
that surfaced the actual answer - kept here (per this file's own convention) so this
isn't re-derived from scratch if the quota concern resurfaces.

---

## 56. Reload/Release-History flows had no visible progress and could be clicked mid-reload - new `GLReloadProgressWindow`

`AddinModule.ReloadAddinCore` - the shared method behind both `RibReload_OnClick` and
`RibReleaseHistory_OnClick` - does its real work (`oldAddin.Shutdown()`, `AppDomain.Unload`,
resolving/extracting the new release, then `loader.Load()` to stand up the new AppDomain)
entirely *after* `GLReloadSourcePicker`/`GLReleaseHistoryBrowser` has already staged its
chosen zip+manifest and closed. Until now the only feedback during that whole window was a
WinForms `Cursor.Current = WaitCursor` set by the caller - no visible indication of what was
happening, no estimate of how long it might take, and nothing stopping a user from clicking
something else (or the picker/browser being reopened) while the AppDomain swap was actually
in flight.

**Fix**: new host-side window, `Views\GLReloadProgressWindow.xaml(.cs)` - a plain `Window`
(same reasoning as section 40.4: can't inherit `GLSense.Addin.Core.Views.BaseWindow`, since
it must keep working precisely while Addin.Core is between instances) showing an
indeterminate `ProgressBar` + a message, `Topmost`, `ShowInTaskbar="False"`, minimize/
maximize removed via the existing `WindowChromeHelper`. Its `Closing` handler always cancels
unless `AllowCloseAndClose()` has been called first - covers the title bar X, Alt+F4, and
Escape all in one place, so it cannot be dismissed mid-reload by any route.

`ReloadAddinCore` now shows this window (via a new `ShowAndRender()` - `Show()` alone
doesn't paint anything before the caller immediately starts blocking work on the same
thread; two forced dispatcher passes at `Render`/`Background` priority guarantee the first
frame is actually on screen first, the same `PumpDispatcherFrame` idea as section 1.4d,
reimplemented here since the host project can't reference Addin.Core's version) right at
its start, and closes it via `AllowCloseAndClose()` in a `finally` around the reload logic.
The method's three `MessageBox.Show` call sites (resolve-failed, load-failed, and the
outer-catch failure message) were restructured to defer showing until *after* that `finally`
has already run - collecting the outcome into `failureMessage`/`thrownException` locals
instead of calling `MessageBox.Show` inline - specifically so no error dialog can ever end up
rendering underneath (or behind) the `Topmost` progress window.

Showing/hiding the progress window is wrapped in its own defensive try/catch that never
rethrows and logs instead - a failure to construct or show this purely cosmetic window must
never prevent an actual reload from proceeding.

**Not changed**: `GLReloadSourcePicker`/`GLReleaseHistoryBrowser`'s own buttons during their
staging step (`BtnReload_Click`/`BtnLoad_Click`) - that step is a synchronous, fast local
file copy with no `await`, so WPF's single-threaded UI model already makes it impossible to
click anything else (including Reload/Load again) until that handler returns; adding an
explicit disable there would be redundant protection for an operation that's already
non-reentrant by construction. The real, user-visible gap was entirely in the silent
post-window-close reload work, which is what this fix targets.

**Status**: implemented, AIPowered `11.1.2` only. Not independently re-verified against a
real reload (no Windows/MSBuild toolchain in this environment) - verified by parsing the new
`.xaml`/updated `.csproj` as XML (well-formed) and a full brace/paren-balance check on the
edited `AddinModule.cs`. Please exercise both RibReload and Release History flows after a
rebuild and confirm the progress window appears, can't be closed mid-reload, and any
failure dialog appears cleanly after it closes.

---

## 57. Log header text drifted from FinalWorkingCode; GLSegmentValues/GLSegmentRef not centering like other windows

Two small, unrelated fixes from user-reported post-installer testing.

### 57.1 `GLSense.Shared\Logger.cs`: log file header line didn't match FinalWorkingCode's

FinalWorkingCode's `Helpers\LogHelper.cs` writes a plain header line:
`"Orbit GLSense Logs As On {day}. Time Zone: {tz}"`. AIPowered's `Logger.cs` had grown an
extra version/release-date fragment inserted into that same line:
`"Orbit GLSense(version : {v} Released on : {d}). Logs As On {day}. Time Zone: {tz}"` -
confirmed via a direct diff against FinalWorkingCode's `LogHelper.cs` (identical on both
`11.1.1` and `11.1.2`, per `git diff origin/11.1.1 origin/11.1.2` on that file - no branch
drift to account for). That version/release-date info was never unique to the header line
anyway - both files' `AppendEnvironmentSnapshot` already print
`"GLSense version: {v} (released {d})"` a few lines below, inside the "Environment
Snapshot" block, so removing it from the header line loses no information, just removes a
duplicate and restores an exact match with FinalWorkingCode's wording.

**Fix**: `BuildLogHeader()`'s `header` string reverted to the plain FinalWorkingCode
wording. `defaultVersion`/`defaultCommitDate` locals are still read and still passed into
`AppendEnvironmentSnapshot`, so the snapshot section is unaffected.

### 57.2 GLSegmentValues/GLSegmentRef not centering over Excel like every other window

User reported these two windows don't open centered like `GLRollerGroups`/`GLLOVs` do.
Root cause: both set `EnableExcelCentering = false` in their own constructors and
declared `WindowStartupLocation="CenterOwner"` in XAML - the ONE thing different about
them versus every other correctly-centering dialog in this app, which instead rely on
`BaseWindow`'s own `CenterOverExcelOnce()` (the mechanism the whole app-wide centering fix
in section 33 is about) by simply not overriding `EnableExcelCentering` at all (defaults
to `true`). `ModalToExcel` (which sets `WindowInteropHelper.Owner` to Excel's HWND in
`OnSourceInitialized`) is `true` by default for both, same as every other window, so the
Owner-assignment timing isn't the differentiator - native WPF `CenterOwner` positioning
against an HWND-only owner is a fundamentally different code path than `BaseWindow`'s own
manual, already-proven, DPI/multi-monitor-aware centering logic, and was never given a
documented reason for existing here (no CLAUDE.md history explains why these two opted
out) - nothing else in this app intentionally uses native `CenterOwner` for a real
top-level dialog.

**Fix**: removed `EnableExcelCentering = false;` from both `GLSegmentValues.xaml.cs`'s and
`GLSegmentRef.xaml.cs`'s constructors (now default `true`, same as `GLRollerGroups`/
`GLLOVs`), and removed `WindowStartupLocation="CenterOwner"` from both `.xaml` files.
`GLBalanceConfigurator.xaml.cs`'s `AcctsRef_EditRequested` (opens `GLSegmentRef` when
editing an Account Assignment from inside the Balance Configurator) had its own redundant
re-assertion of the exact same two properties on the constructed instance - removed that
too, so this window centers the same way regardless of which of its two call sites
(`AddinEntry.ShowSegmentValues` / `GLBalanceConfigurator.AcctsRef_EditRequested`) opened
it. Confirmed via grep these are the only two construction sites for either window.

**Deliberately NOT touched**: `GLBalanceConfigurator` itself still sets
`EnableExcelCentering = false` on ITSELF (not on a window it opens) - that's correct and
different: it's hosted inside the docked task pane (`ConfiguratorPaneHost`/
`GLConfiguratorPane.cs`, still the sole Balance Configurator entry point in AIPowered -
see the note below on why this differs from FinalWorkingCode), not a free top-level
dialog, so "center over Excel" doesn't apply to it the same way. `GLSegmentManager`,
mentioned in this file's own much earlier history (sections 21.3/24.1/26.x/27.1) as
sharing this same `EnableExcelCentering=false` pattern, no longer exists anywhere in this
codebase (confirmed via `find` - genuinely removed at some point without that removal
being logged here) - not a gap in this fix, just stale history worth knowing about if a
future session goes looking for that file.

**Note for future sessions**: an internal auto-memory (`project_floating_balance_configurator.md`)
describes the docked task pane being fully removed in favor of a floating window - that is
real, but scoped to a separate `floating-balance-configurator` feature branch, and is
**FinalWorkingCode-only** even there (confirmed via `git show --stat` on every commit in
that saga - every one touches only `FinalWorkingCode/GLSense/...` files). AIPowered's
`11.1.x` branches (including this one) never received that change - the docked task pane
(`GLConfiguratorPane.cs` in the host project + `ConfiguratorPaneHost.cs`/
`GLBalanceConfigurator.xaml.cs` in Addin.Core) is still AIPowered's only Balance
Configurator entry point today. Don't assume the floating-window architecture applies here
without checking which codebase/branch a given piece of history was actually about.

**Status**: both implemented, AIPowered `11.1.2` only. Verified via brace-balance checks
on all edited `.cs` files and XML well-formedness on both edited `.xaml` files - no
Windows/MSBuild toolchain in this environment to actually rebuild and visually confirm
centering. Please rebuild and confirm both windows now open centered over Excel, and that
the log file header line reads exactly like FinalWorkingCode's.

---

## 58. Balance Configurator: +40px width across the board (both codebases) to make room for the Saved Configurations row

Both AIPowered's and FinalWorkingCode's `11.1.2` branches have gained a "Saved
Configurations" row (combo + Save New/Update/Delete buttons) in `GLBalanceConfigurator`
since these width numbers were last tuned (section 2.1/57's own history predates this
row). User's call: rather than wait for a visible clipping report, add headroom now -
+40px to every width bound governing this dialog, in both codebases, since they were
confirmed byte-for-byte identical (section 57.2's investigation already diffed every one
of these values between AIPowered and FinalWorkingCode `11.1.1`/`11.1.2` and found them
equal).

**Changed** (identical edit applied to both `AIPowered\GLSense\GLSense\GLConfiguratorPane.cs`
and `FinalWorkingCode\GLSense\GLConfiguratorPane.cs`, and both codebases' `Views\
GLBalanceConfigurator.xaml`/`.xaml.cs`):

| Setting | Old | New |
|---|---|---|
| `GLConfiguratorPane._minWidthDip` | 595 | 635 |
| `GLConfiguratorPane._maxWidthDip` | 900 | 940 |
| `GLConfiguratorPane._defaultWidthDip` | 610 | 650 |
| `GLBalanceConfigurator.MinimumConfiguratorWidth` (const) | 595 | 635 |
| `GLBalanceConfigurator.xaml` root `MinWidth` | 595 | 635 |
| `GLBalanceConfigurator.xaml` inner content `Grid.MinWidth` | 600 | 640 |

`MinWidthPercent`/`MaxWidthPercent` (25%/35% of Excel's own window width) and
`_minHeightDip` (300, no max) were left untouched - this is a width-only request, and the
percentage bounds already scale independently of the absolute DIP floor/ceiling they're
clamped into. The field-list `ScrollViewer.MaxHeight` (620 in AIPowered, 500 in
FinalWorkingCode - section 57's own documented, deliberate divergence) is a height
setting and untouched here too.

**Deliberately not re-derived from first principles**: the +40px figure was requested
directly by the user as a reasonable buffer for the new row's extra controls, not
independently measured against the Saved-Configurations row's actual rendered width the
way the original 595/900/610 figures were (see `GLConfiguratorPane._minWidthDip`'s own
long comment for that original measurement's history) - if 40px turns out to be
insufficient or excessive after real testing, treat it as a number to retune, not a
load-bearing constant with its own derivation to preserve.

**Status**: implemented in both codebases, AIPowered/FinalWorkingCode `11.1.2` only.
Verified via brace-balance checks on all 4 edited `.cs` files and XML well-formedness on
both edited `.xaml` files - no Windows/MSBuild toolchain in this environment to actually
rebuild and visually confirm. User will retest after rebuild.

---

## 59. GLBalanceConfigurator: Insert/Close/Delete reachability - tried removing the outer ScrollViewer, reverted (width regression), fixed via compacting Saved Configurations instead

User caught this from a screenshot after the section 58 width-increase test: with the
"Saved Configurations" row expanded, the Delete/Update/Close buttons moved inside the
scrollable region instead of staying reachable.

**First attempt (implemented, then reverted)**: removed the outer `MainScrollViewer`
wrapper entirely (it wrapped the whole control - Header, Saved Configurations, the field
list, Options, Action Buttons, Balance Parameters - as one scrollable region, even though
the field list already had its own internal `ScrollViewer`), relocating its `x:Name` onto
that internal field-list `ScrollViewer` instead - the same shape as the already-proven
`GLSegmentValues` fix (section 9.2). This was real progress on the ORIGINAL problem, but
**introduced a new regression**: a follow-up screenshot showed every row's right-side
icon buttons (the grid/eraser pair next to each combo) rendered trimmed/cut off - and
critically, this happened even with Saved Configurations still collapsed, proving it was
a side effect of the ScrollViewer removal itself, not anything specific to that row.
Most likely cause (not independently confirmed - no Windows/MSBuild toolchain here to
test): the removed `ScrollViewer` measured its child at infinite width while `Horizontal
ScrollBarVisibility="Disabled"` kept it from actually scrolling that direction - taking
it away changed how the row Grids' `SharedSizeGroup`-based label column (and everything
to its right) gets measured/negotiated, squeezing the icon-button columns.

**Reverted** via `git revert` of that entire change (both codebases) rather than
hand-patching it back, to guarantee an exact return to the last known-good state.

**Actual fix - compact the Saved Configurations expander instead of restructuring the
scroll hierarchy** (identical in both `AIPowered\GLSense\GLSense.Addin.Core\Views\
GLBalanceConfigurator.xaml` and `FinalWorkingCode\GLSense\Views\GLBalanceConfigurator.xaml`):
reduced how much vertical space opening that expander adds, so it pushes the rest of the
content down less, leaving Insert/Close/Delete reachable without scrolling more often (not
an absolute guarantee on an unusually short/non-maximized Excel window - this pane's height
is entirely dictated by Excel's own window, there's no independent fallback scroll for the
fixed content anymore, same accepted trade-off section 9.2 already made elsewhere in this
app):

| Setting | Old | New |
|---|---|---|
| `BlueCircleExpanderStyle`'s header `ToggleButton.Padding` (shared by both expanders in this dialog) | `12,10` | `12,6` |
| `SavedConfigurationsExpander.Margin` (outer, bottom) | `0,0,0,8` | `0,0,0,4` |
| Its content `Grid.Margin` | `12,8,12,8` | `8,4,8,4` |
| `CompactActionButton`/`CompactInsertButtonStyle`/`CompactCloseButtonStyle`'s `MinHeight` | 26 | 24 |
| Those same 3 styles' `Padding` | `12,4` | `10,3` |

The `ToggleButton.Padding` change is in the shared `BlueCircleExpanderStyle` template, so
it also slightly compacts the "Balance Parameters" expander's own header - a deliberate,
harmless side effect (same visual treatment, not something that needed its own separate
change).

**Status**: implemented in both codebases, AIPowered/FinalWorkingCode `11.1.2` only.
Verified via XML well-formedness on both edited `.xaml` files - no Windows/MSBuild
toolchain in this environment to actually rebuild and confirm. User will retest after
rebuild; if reachability is still a problem on their actual test window size, the next
step would be measuring the real numbers needed rather than guessing at further
compaction amounts.

---

## 60. "Get Balance Function Parameters" text ran off the right edge, unaffected by pane width - actual fix was a single Thickness value (both codebases)

Follow-up to section 59: after that fix, the summary text under "Get Balance Function
Parameters" (bottom expander) still ran off the pane's right edge with no wrapping -
confirmed via screenshots even after manually widening the pane 10-25px, which had zero
effect, ruling out "not enough width" as the cause.

**Red herring investigated and ruled out**: `CreateFormattedDocument()`'s `FlowDocument`
sets `ColumnWidth = double.PositiveInfinity`, which in isolation is well-documented WPF
behavior for "render as one unbounded-width column, never wrap" - a very plausible-looking
culprit. User correctly pushed back with direct evidence: this exact line has existed
since FinalWorkingCode's `11.1.1` branch (confirmed via `git show origin/11.1.1:
FinalWorkingCode/GLSense/ViewModels/GLConfiguratorViewModel.cs`, byte-identical), from
before the Saved Configurations feature existed, and never caused a visible problem during
that branch's own DPI-adaptability testing. Left untouched in both codebases - don't
re-suspect this property without new evidence.

**Actual fix**: `GLConfiguratorViewModel.cs`'s `UpdateParameterSummary()` (called on every
summary refresh) sets `doc.PagePadding = new Thickness(4, 4, 4, 4)` on every update -
this OVERWRITES whatever `CreateFormattedDocument()` set initially, so it's the one that
actually controls the live rendered padding, not the constructor. Changed the right value
specifically: `new Thickness(4, 4, 14, 4)` - directly reserves extra space on the right
side of the FlowDocument's own content area, which is what actually constrains where the
text itself can render/wrap, independent of the surrounding pane's width.

**First attempt also bumped the containing `Border`'s outer `Margin` from `2` to
`2,2,14,2`** - this fixed the overflow too, but user caught (from a screenshot, red-circled)
that it made this one card's outer edge sit visibly further from the pane's true right
edge than every sibling card (Ledger row, Options row, etc.), whose own total right-side
spacing is ~16-20px versus this card's resulting ~44px once the `Border` margin bump
stacked on top of the `PagePadding` bump. **Reverted the `Border.Margin` change entirely**
(back to plain `2`, matching its original value byte-for-byte in AIPowered) - the
`PagePadding` change alone is sufficient to fix the wrapping, and reverting the redundant
outer-margin bump restores this card's visual alignment with its siblings.

**Status**: implemented and user-confirmed working in both codebases, AIPowered/
FinalWorkingCode `11.1.2` only.

---

## 61. GLReleaseHistoryBrowser/GLReloadSourcePicker: primary-brush visual pass, and a real DataGrid selection gotcha

User-requested visual polish pass on both host-side windows (section 40's two windows -
plain `Window`s, can't reference `GLSense.Addin.Core`'s `GlobalStyles.xaml` directly, so
every color below is a duplicated literal `#2E86AB` = Addin.Core's `PrimaryBrush`, matching
the "recreated, not shared" convention this file already uses for its ToolTip style).

### 61.1 GLReleaseHistoryBrowser.xaml

- Title TextBlock (`Grid.Row="0"`) and the `DataGridColumnHeader`'s Background both
  standardized on `#2E86AB`, White, SemiBold text - previously the title used a different
  blue (`#FF1565C0`, the buttons' own color) and the headers had no color at all (plain
  WPF default gray).
- `DataGridColumnHeader` `Padding="6,2,6,2"` added - WPF's default header has no vertical
  padding of its own, so 2px top + 2px bottom is exactly +4px of header height, as
  requested.
- **Notes column tooltip now wraps.** `Setter Property="ToolTip" Value="{Binding Notes}"`
  (a bare string) renders via WPF's default ToolTip content template, which does NOT wrap
  plain strings and has no `MaxWidth` - a long user-typed note (see `ReleaseNotes.txt`)
  would render as one unbounded-width line. Replaced with an explicit `<ToolTip><TextBlock
  TextWrapping="Wrap" MaxWidth="300"/></ToolTip>` - every other column's tooltip stayed a
  bare string Setter since their values are always short/fixed-format.
- **Selected-row color - real gotcha, worth remembering**: a `DataGridRow`-level
  `IsSelected` `Trigger` setting `Background`/`Foreground` has **zero visible effect** in
  WPF. `DataGridCell`'s own default `ControlTemplate` paints its selected state from
  `SystemColors.HighlightBrushKey`/`HighlightTextBrushKey` (the OS selection color) and
  that opaque per-cell background paints directly over whatever the row's own Background
  was set to - confirmed via an actual screenshot showing the row still rendering the
  default Windows selection blue despite the row trigger being in place and firing
  correctly. The correct, standard WPF fix is to override those two system-color resources
  directly (scoped to `Window.Resources` here, since this window has no other
  selection-aware control like a ComboBox/ListBox that overriding them could unintentionally
  affect): `SystemColors.HighlightBrushKey` → `#82B6CD` (a lighter tint of the same
  `#2E86AB` family), `SystemColors.HighlightTextBrushKey` → White. **If a future window's
  DataGrid selection color doesn't respond to a row-level trigger, this is why - don't
  re-derive it from scratch, go straight to the SystemColors resource override.**
  (Note: `GLSense.Addin.Core\Themes\GlobalStyles.xaml`'s own `ModernDataGridRow` style
  already uses a related but not identical tint, `#9BCEE4`, for its own `IsSelected`
  trigger - that one apparently DOES work, most likely because whatever `DataGridCell`
  style Addin.Core's own theme applies overrides the cell-level template differently than
  the plain WPF default used in this host-side window. Not reconciled into one shared
  value here since the user had already confirmed `#82B6CD` working before this was
  noticed - flagging for awareness, not treated as a bug.)

### 61.2 GLReloadSourcePicker.xaml

- Title TextBlock (`SectionHeader` style) standardized on `#2E86AB`, matching
  GLReleaseHistoryBrowser's title exactly.
- New `ModernRadioButton` style: custom-drawn ring + dot (`Ellipse` pair, dot visibility
  bound to `IsChecked`) rather than relying on WPF's default RadioButton chrome, whose
  checked-indicator color follows the Windows accent color, not this app's own primary
  brush - same hand-drawn-indicator technique already proven safe in this codebase via
  `GLBalanceConfigurator.xaml`'s `BlueCircleExpanderStyle`. Mirrors Addin.Core's own
  `ModernRadioButton` typography (FontSize 13, Cursor Hand) - that style never touched the
  dot's color either, so this adds a layer it was missing rather than diverging from it.
  Applied to `RbOnline`/`RbOffline`.
- `ActionButton`/`SecondaryButton`: kept byte-for-byte in sync with
  GLReleaseHistoryBrowser.xaml's own copies (per both files' existing header comments) -
  `ActionButton` (Reload) now shares `SecondaryButton`'s (Cancel) exact rest-state look
  (light gray/dark text/gray border) instead of its own solid blue; both converge on
  `#2E86AB` + white text on hover instead of the old `#FF0D47A1`/`#FF1565C0`.
- **`BtnCheckOnline`/`BtnBrowse` had no `Style` at all** - confirmed via grep neither ever
  referenced `ActionButton` or `SecondaryButton`, so they were rendering with WPF's plain
  default button chrome the whole time; this is why the hover-color fix above appeared to
  have "no effect" on them when first tested - they were never wired to either style in the
  first place. Applied `Style="{StaticResource SecondaryButton}"` to both. Their own
  existing local `Padding="10,4"` still overrides the style's default `16,6` padding (local
  values win over style Setters), so their compact sizing is unchanged - only
  Background/Foreground/BorderBrush/hover behavior now come from the shared style.

**Status**: implemented, AIPowered `11.1.2` only (both windows are AIPowered-specific per
section 40 - no FinalWorkingCode equivalent exists). Verified via XML well-formedness on
both edited `.xaml` files. User confirmed working after rebuild for every item above.

---

## 62. `AddinCore\Manifest` (and its siblings `Versions\`/`ReleaseHistory.json`) survive a full uninstall - not a missed vdproj setting, an inherent MSI limitation for runtime-created content

**Reported**: unlike FinalWorkingCode's `runtimes\` folder (native WebView2Loader.dll
payloads under the Setup project's File System editor), AIPowered's `AddinCore\Manifest`
folder (seeded with `manifest.json` + `v11.1.2.zip` in `OrbitGLSense.vdproj`) isn't
cleaned up when the MSI is uninstalled.

**Investigated and ruled out**: compared every per-file/per-folder attribute between the
two vdprojs (`Permanent`, `Vital`, `AlwaysCreate`, `Transitive`, `SharedLegacy`,
`Exclude`) - byte-for-byte identical shape in both. There is no per-folder "delete on
uninstall" checkbox that's set for one and missing for the other; `AlwaysCreate` in
particular only controls whether Windows Installer force-creates an otherwise-empty
folder at install time - it does **not** make Windows Installer force-delete a
non-empty folder at uninstall time, and there's no vdproj-exposed equivalent that does.

**Actual root cause**: architectural, not a setting. Per
`docs/superpowers/specs/2026-09-04-addincore-colocated-storage-design.md`,
`GLSenseContext.cs:44-45` deliberately colocates the hot-reload state
(`Manifest\`/`Versions\`/`ReleaseHistory.json`) under the SAME folder `GLSense.dll`
itself runs from (`PathProvider.ConfigureInstallRoot(glsenseAssemblyDir)` ->
`_installRoot = TARGETDIR\AddinCore`) - specifically so a real uninstall would take
this state with it, instead of leaving it under the separate `Excel_Logs` tree. The
vdproj only ever registers the 2 SEED files (`manifest.json`, `v11.1.2.zip`) inside
`AddinCore\Manifest\` - it has zero knowledge of:
- `Versions\V{version}_{timestamp}\...` - extracted DLL payloads
  (`PathProvider.cs:84`, `UpdateBootstrapper.cs:155-169`)
- `ReleaseHistory.json` - the release catalog (`PathProvider.cs:94`, written by
  `ReleaseHistoryStore.cs`)
- On first run, the fresh-install path even deletes the MSI-seeded `Manifest\` folder
  outright once done seeding (`UpdateBootstrapper.cs:197-198`)

None of that runtime-created content is in the MSI's File table, so Windows Installer's
uninstall has no record of it and **cannot** remove it - and Windows Installer refuses
to delete a non-empty folder as a safety measure (same reason it won't blow away user
data it doesn't recognize). Since `Versions\`/`ReleaseHistory.json` live as siblings of
`Manifest\` directly under `AddinCore`, that folder ends up non-empty at uninstall time
even after the 2 tracked seed files are removed - and that non-emptiness cascades
upward: `AddinCore` survives -> `TARGETDIR` (`...\GLSense`) survives -> `Orbit
Analytics` survives. FinalWorkingCode's `runtimes\` folder never hits this because
nothing is ever added to it after install - every file under it is pure, unmodified
MSI payload, so it genuinely ends up empty at uninstall and gets removed cleanly. This
is a fundamental capability gap in classic VS "Setup and Deployment" projects (and MSI
generally): there is no File-System-editor setting that tracks/removes files an
application creates *after* installation.

**Fix**: added an uninstall-only Custom Action (`OrbitGLSense.vdproj`) that recursively
deletes `[TARGETDIR]AddinCore` via a renamed copy of `cmd.exe`:
- New `File` entry (`Folder = _D3166896672F4C2CB92062B90A3F2E2D`, i.e. TARGETDIR):
  `SourcePath = C:\Windows\System32\cmd.exe`, `TargetName = GLSenseUninstallCleanup.exe`
  - renamed (not left as literal `cmd.exe`) purely so the installed folder is
  self-documenting about why a copy of `cmd.exe` is sitting next to `GLSense.dll`; the
  bytes/behavior are unchanged, so `/c` argument execution works identically. NOT
  `Exclude`d - it's genuinely installed as a real payload file (mirroring exactly how
  `adxregistrator.exe`'s own Uninstall custom action already references a file that's
  part of the same package and gets removed in the same uninstall transaction - proven,
  working precedent already in this project, so this file being present when the
  custom action fires is not a new risk).
- New `CustomAction` entry, `Object` pointing at that File, `InstallAction = 3:4`
  (Uninstall only - matches the enum already visible from `adxregistrator.exe`'s own 3
  entries: `1`=Install, `3`=Rollback, `4`=Uninstall; `2`/Commit is unused by either
  action), `Sequence = 3:2` (runs after `adxregistrator.exe`'s own Uninstall entry,
  `Sequence = 3:1`).
- `Arguments = /c if exist "[TARGETDIR]AddinCore" rd /s /q "[TARGETDIR]AddinCore" & exit
  /b 0` - `[TARGETDIR]` is expanded by Windows Installer the same way `DefaultLocation`
  fields already do (`[LocalAppDataFolder][Manufacturer]\[ProductName]`), and always
  ends in a trailing `\`, so `[TARGETDIR]AddinCore` resolves cleanly with no
  double-backslash. `if exist` guards against `rd` erroring on an already-gone folder
  (the fresh-install path deletes `Manifest\` itself, so this is the common case, not
  an edge case). The trailing `& exit /b 0` unconditionally forces exit code 0
  regardless of whether `rd` itself succeeds (e.g. a leftover file lock from a not-yet-
  fully-closed Excel process) - this custom action must never fail/block the uninstall
  transaction just because best-effort cleanup couldn't fully complete.
- `Condition = REMOVE="ALL" AND NOT UPGRADINGPRODUCTCODE` - the standard MSI idiom for
  "only on a genuine, final Add/Remove-Programs uninstall, never as the old-version-
  removal step of a major upgrade." This matters a lot here specifically: this
  project's `Product` block already has `RemovePreviousVersions = TRUE`, and a major
  upgrade internally runs the OLD product's full uninstall sequence
  (`RemoveExistingProducts`) as part of installing the new version - without this
  condition, EVERY future version upgrade would silently wipe `ReleaseHistory.json` and
  every extracted `Versions\` folder, destroying section 40's whole rollback feature on
  every routine update instead of only on a genuine uninstall.

**Scope note**: only `[TARGETDIR]AddinCore` is targeted - the separate `Excel_Logs\
GLSense_Logs_New` tree (`Logs`/`Database`/`Temp`/`BrowserLogs`/`Resources`, driven by
`_root`, not `_installRoot` - see `PathProvider.cs`) is untouched by this cleanup and
was never part of this complaint; those are actual user logs, not colocated
install-time state, and there was no request to wipe them on uninstall.

**Not independently verified in this environment**: no Windows/Visual Studio/MSBuild
toolchain available here to actually build the MSI and test a real install-run-
uninstall cycle. Hand-editing a `.vdproj`'s `CustomAction`/`File` sections is
inherently less certain than using the VS Setup Project designer's own editors (there
is no schema/compiler to validate this text against ahead of a real `devenv`/MSBuild
build) - **this must be opened in Visual Studio and rebuilt before trusting it**,
specifically to confirm: (1) VS reloads the project without complaint and shows the new
action correctly under Custom Actions -> Uninstall in the designer, (2) a real
install -> launch Excel once (so `Versions\`/`ReleaseHistory.json` actually get
created) -> full uninstall via Add/Remove Programs leaves `AddinCore` (and, once empty,
the whole `GLSense`/`Orbit Analytics` chain) genuinely gone, and (3) installing a NEWER
version over an existing one (major upgrade path) does **not** wipe `ReleaseHistory.json`
- if either check fails, the `InstallAction` enum mapping or the `UPGRADINGPRODUCTCODE`
condition is the first place to re-verify, not the recursive-delete command itself.

---

## 63. Installer's seed zip given a fixed filename (`OrbitGLSense.zip`) so `OrbitGLSense.vdproj` never needs a per-release edit

Following on from section 62's cleanup work: `OrbitGLSense.vdproj`'s File System
editor previously referenced `GLSense.Addin.Core\SetupFiles\Release\Manifest\
v11.1.2.zip` by its exact, version-suffixed filename - meaning every release bump
required manually re-pointing that `SourcePath`/`TargetName` in the vdproj and
rebuilding the installer project, a manual, easy-to-forget, per-release step.

**Constraint that shaped the fix**: a Custom Action (or the File System editor)
can only reference files that are actually embedded in the MSI - it can't reach
back to the build machine's own `SetupFiles\` folder at install time on a
customer's PC. So the fix isn't "extract from the build tree at install time" -
it's "make the file the vdproj already declares have a name that never changes."

**Also had to avoid breaking anything else that reads `SetupFiles\{Config}\
Manifest\`**: that folder is a shared hand-off point, read by 3 things -
`GLSense\post_build.cmd`'s copy into the live `bin\%CONFIG%\AddinCore\Manifest\`
(used by BOTH Debug and Release for the hot-reload dev loop and Excel's actual
runtime `UpdateBootstrapper`), and `GLReloadSourcePicker.xaml.cs:102`'s Offline
"browse to a folder" validation, which specifically searches for `v*.zip` -
i.e. it REQUIRES the "v" prefix. Renaming the zip IN PLACE inside `Manifest\`
would have broken that Offline-browse search pattern. Also, if a second,
fixed-name zip were added into that same `Manifest\` folder, `GLSense\
post_build.cmd`'s wildcard `xcopy /Y /I "...\Manifest\*" "...\AddinCore\
Manifest\"` would copy BOTH zips into the live runtime folder, and
`UpdateBootstrapper.cs`'s own `Directory.GetFiles(paths.ManifestDirectory,
"*.zip").First()` (used identically at 3 call sites) would then face an
ambiguous choice between two zips sitting side by side - a real regression,
not just cosmetic.

**Fix**: introduced a brand-new, installer-only staging folder,
`GLSense.Addin.Core\SetupFiles\Release\InstallerPayload\`, that NOTHING else in
the codebase ever reads from:
- `GLSense.Addin.Core\post_build.cmd` (Step 3b, new, Release-only - gated
  `if /I "%CONFIG%"=="Release"`): after the existing Step 3 successfully builds
  `SetupFiles\%CONFIG%\Manifest\v%FILE_VERSION%.zip` exactly as before (untouched -
  Debug's dev loop and Offline browse still see the same `v{version}.zip` naming
  they always have), copies that same zip into
  `SetupFiles\Release\InstallerPayload\OrbitGLSense.zip` - a second, ADDITIONAL
  copy in a folder `GLSense\post_build.cmd`'s xcopy never looks at, so the live
  `AddinCore\Manifest\` folder only ever sees one zip, exactly as before.
  - Real bug caught and fixed while writing this: the new step's `if /I
    "%CONFIG%"=="Release" ( ... )` block originally did `set
    INSTALLER_PAYLOAD_DIR=...` INSIDE the parenthesized block and then referenced
    `%INSTALLER_PAYLOAD_DIR%` later in that same block - classic cmd.exe gotcha,
    a parenthesized block's `%VAR%` references are expanded at PARSE time,
    before any `set` inside that same block has actually run, so every
    reference would have resolved to blank instead of the path just assigned
    (this project doesn't use `setlocal enabledelayedexpansion`/`!VAR!`
    anywhere, so that wasn't the intended escape hatch either). Fixed by moving
    the `set INSTALLER_PAYLOAD_DIR=...` line to before the `if` block, as its
    own standalone statement - matches how every other variable in this script
    (`FILE_VERSION`/`OUT_ZIP`/`ZIP_CHECKSUM`/etc.) is already set outside any
    block before being read.
- `OrbitGLSense.vdproj`: the zip `File` entry's `SourcePath` changed from
  `...\SetupFiles\Release\Manifest\v11.1.2.zip` to `...\SetupFiles\Release\
  InstallerPayload\OrbitGLSense.zip`, and its `TargetName` from `v11.1.2.zip` to
  `OrbitGLSense.zip` - this is the LAST time this specific edit is needed; every
  future release's zip will already be sitting at this exact same path/name.
  The sibling `manifest.json` `File` entry (`SourcePath = ...\SetupFiles\
  Release\Manifest\manifest.json`) was deliberately left completely untouched -
  its filename was already fixed/version-agnostic, so it never had this
  problem.
- Once MSI extracts this onto a real machine, `UpdateBootstrapper`'s wildcard
  `Directory.GetFiles(paths.ManifestDirectory, "*.zip")` calls don't care what
  the file is named - `OrbitGLSense.zip` sitting alone in the installed
  `AddinCore\Manifest\` folder is indistinguishable to that code from
  `v11.1.2.zip` sitting there today. No runtime (`GLSense.Loader.Core`/
  `GLSense.Shared`) code needed any change at all.

**Not independently verified in this environment**: no Windows/MSBuild/Visual
Studio toolchain available here to actually run `post_build.cmd` end-to-end or
rebuild the MSI. Before trusting this: do a real Release build of
`GLSense.Addin.Core`, confirm `SetupFiles\Release\InstallerPayload\
OrbitGLSense.zip` actually appears (and that `SetupFiles\Release\Manifest\
v{version}.zip` still appears too, unchanged), then open `OrbitGLSense.vdproj`
in Visual Studio and rebuild the installer, confirming it picks up the new
fixed-path file without complaint.

---

## 64. `GLReloadSourcePicker`: step-by-step progress, a "no updates available" prompt, and real logging (AIPowered-only, host project)

Fine-tuning pass on the Online/Offline reload picker (section 40's `GLReloadSourcePicker.xaml`).
Before this, both modes only ever showed a single overwritten status line at
the very end (`TxtStatus.Text = "..."`) with no visibility into what was
actually happening while a check ran, no logging at all (confirmed via a full
read of the file - zero `GlobalsEx.Context?.Logger` calls anywhere in it,
unlike every other host-project file), and "no update available" was just
inline text easy to miss.

### 64.1 `TxtStatus` converted from a single-line `TextBlock` into an append-based step log

Changed `TxtStatus` from `TextBlock` to a read-only, multi-line `TextBox`
(`IsReadOnly="True"`, `TextWrapping="Wrap"`, `VerticalScrollBarVisibility="Auto"`)
and added a shared `BusyProgress` indeterminate `ProgressBar` above it (replacing
the old Online-only `OnlineProgress` bar, which only ever covered half the
window's flows). New helper methods narrate every stage instead of one final
message:
- `LogStep(msg)` - routine narration ("Scanning folder...", "Verifying
  checksum...", "Fetching latest release info..."). UI-only glyph (`•`) plus
  `LogDebug` (DebugMode-gated, matching every other routine narration line in
  this host project - see `Logger.cs:390-393`, confirmed the ONLY gated level;
  `LogInfo`/`LogWarn`/`LogError` all write immediately regardless of DebugMode).
- `LogSuccess(msg)` - a completed step (`✓`), same `LogDebug` level as `LogStep`.
- `LogWarning(msg)` - a blocking-but-expected condition (`⚠` - not logged in, no
  manifest+zip pair found, missing checksum) - always written via `LogWarn`.
- `LogFailure(msg, ex?)` - a genuine failure (`✗` - parse error, checksum
  mismatch, network exception, staging copy failure) - always written via
  `LogError`/`LogException`.

This split directly matches the user's own instruction ("write to the logs if
necessary for any errors or warnings or any failures") - routine progress
narration doesn't need to always hit the log file, only the things worth a
support engineer's attention do.

Layout gotcha caught and fixed before shipping: the window's `RowDefinitions`
had the SMALL Online/Offline panel row as `"*"` (absorbing all leftover space)
and the status row as `Auto` - a pre-existing shape from the original design,
but increasing the window's `Height` (440->560, to fit the taller log) would
have made that dead-space gap dramatically worse rather than giving the room to
the log that actually needed it. Swapped the two rows' `Height` values (panel
row -> `Auto`, status row -> `"*"`), and changed the status `Border`'s inner
container from `StackPanel` to `DockPanel` (`LastChildFill="True"`) - a
`StackPanel` never stretches a child past its own `DesiredSize` even when the
`StackPanel` itself is stretched to fill a `"*"` row, so the log box would
otherwise have sat at its `MinHeight` regardless of how much room was actually
available; `DockPanel` correctly stretches its last (fill) child.

### 64.2 Online flow: step-by-step narration end to end

`BtnCheckOnline_Click` now narrates: checking login -> fetching from the
server URL -> parsing the response -> comparing versions -> (if newer)
downloading -> verifying checksum -> ready to reload. Every branch that used
to just set `TxtStatus.Text` now calls the matching `LogStep`/`LogWarning`/
`LogFailure` instead, and the whole method is wrapped in one try/catch/finally
so `SetBusy(false)` always runs regardless of which branch returns.

### 64.3 Offline flow: same narration, plus small deliberate pacing since local validation is otherwise instant

`ScanFolderAsync`/`ValidateCandidateAsync` (renamed from the old synchronous
`ScanFolder`/`ValidateCandidate`, now `async Task`) narrate: scanning the
folder -> found manifest.json + zip -> parsing manifest.json -> verifying
checksum -> checking version -> ready to reload (or the matching warning/
failure at whichever step doesn't pass). Since local file validation normally
completes in well under a frame, added a small `Task.Delay(150ms)` between
steps (`OfflineStepDelayMs`) purely so the step log is actually readable
instead of flashing through in one paint - same "let the busy state actually
render" reasoning already used elsewhere in this codebase (see CLAUDE.md
27.2's `Dispatcher.Yield` pacing for `GLSegmentDiscovery`'s busy overlay), just
using `Task.Delay` here since there's no real async work to yield around.
Online's own steps never needed this pacing - genuine network/download latency
already paces them naturally.

### 64.4 "No updates available" is now an explicit prompt, not just inline text

Added `PromptNoUpdate(candidateVersion, candidateReleaseDate)` - a
`MessageBox.Show` (Information icon) stating the currently-loaded version and
the checked release that wasn't newer. Called from both the Online and
Offline "not strictly newer" branches, replacing the old approach of only
ever updating the inline status text (easy to miss, especially since the
inline log area no longer holds just one line the user's eye is already on).

### 64.5 `SetBusy(bool)` - one shared method disabling the right controls, restoring `_onlineAvailable` correctly

Every entry point (`BtnCheckOnline_Click`, `ScanFolderAsync`) now calls
`SetBusy(true)`/`SetBusy(false)` instead of directly toggling individual
controls. Disables `BtnCheckOnline`/`BtnBrowse`/`BtnReload`/`BtnCancel` and
both radio buttons while busy, and - real bug avoided while writing this -
does NOT simply set `RbOnline.IsEnabled = true` when un-busying, since that
would incorrectly re-enable Online mode even on a machine where it was never
available in the first place (no login this session). Added a `_onlineAvailable`
field (set once in `InitializeModeAvailability`, previously a local variable
discarded after that method returned) so `SetBusy(false)` can correctly restore
`RbOnline.IsEnabled = _onlineAvailable` instead of unconditionally `true`.

### 64.6 Not independently verified in this environment

No Windows/MSBuild/Visual Studio toolchain available here to actually build
and click through this dialog. Verified instead by: full manual re-read of the
rewritten file for control-flow correctness, confirming `VersionParseResult
.ReleaseDate` is genuinely `DateTime` (`VersionParser.cs:38`) matching
`PromptNoUpdate`'s/`IsStrictlyNewer`'s usage, confirming `Logger.cs`'s actual
`LogDebug`-is-gated/`LogWarn`+`LogError`-are-immediate behavior directly from
source rather than assuming it, grepping for any stale reference to the
removed `OnlineProgress` control (none found), and validating the edited XAML
is well-formed via PowerShell's `[xml]` parser. **Needs a real build + a live
run of both Online and Offline flows** (including a deliberate "already up to
date" case, to confirm the `MessageBox` prompt reads correctly) before being
trusted.

---

## 65. Ribbon tab caption fixed, and the testing-only `_New` logs suffix retired (AIPowered-only)

### 65.1 Ribbon tab caption: "Orbit GLSense DLL's" -> "Orbit GLSense"

`AddinModule.Designer.cs`'s `orbittab.Caption` read `"Orbit GLSense DLL\'s"` -
a leftover, oddly-worded caption never cleaned up. Cross-checked against
FinalWorkingCode's own `AddinModule.Designer.cs`, which already has
`orbittab.Caption = "Orbit GLSense";` - fixed AIPowered to match exactly.

### 65.2 `PathProvider`'s log root: drop the testing-only `_New` suffix

`PathProvider.cs`'s `_root` was `Path.Combine(_basePath, "GLSense_Logs_New")` -
`_New` was a deliberate, temporary suffix adopted specifically so this
project's own testing on a machine that might also have FinalWorkingCode
installed wouldn't collide in the same log folder (see the reference memory
on this exact distinction). That reason no longer applies - the user
confirmed `_New` was only ever a testing convenience, and this change directs
AIPowered at its real, intended production logs folder.

Changed to `Path.Combine(_basePath, "GLSense_Logs")` - **verified against
FinalWorkingCode's own `AppPaths.cs:22`** (`Path.Combine(BaseFolder,
"GLSense_Logs")`) before making this change, so AIPowered's production logs
folder now matches FinalWorkingCode's naming exactly:
`%LOCALAPPDATA%\ORBIT\Excel_Logs\GLSense_Logs\`.

This is the ONLY functional code reference to the old name in the whole
solution - grepped for `GLSense_Logs_New` across every `.cs`/`.cmd` file
first; the two hits in `GLSense.Addin.Core\post_build.cmd` and
`GLSense.Loader.Core\post_build.cmd` were explanatory comments only (no path
construction), updated to match for accuracy. `GLSenseContext.cs`'s own
mention is likewise just a comment ("the separate Excel_Logs tree"), not a
literal path, so it needed no change. `CLAUDE.md` itself and the two
`docs/superpowers/specs|plans/2026-08-30-hotreload-release-history*`/
`2026-09-04-addincore-colocated-storage*` documents still say `GLSense_Logs_New`
in places - deliberately left untouched, since those are dated historical
records of decisions made while `_New` was still the real, active folder name
at the time they were written; rewriting them would misrepresent what was
actually true when those decisions were made.

**Real, practical consequence worth knowing**: on any machine that was
already running a build with the old `_New` suffix, this rebuild will NOT see
the previous `Versions\`/`ReleaseHistory.json`/`Manifest\` state at all - it
starts completely fresh under the new `GLSense_Logs` folder path (the old
`GLSense_Logs_New` folder is simply abandoned in place, not migrated or
deleted). This is expected and desired here (the `_New` folder was explicitly
testing-only data), but is the kind of thing to remember if a "why did my
release history disappear" report ever comes up against a machine that still
has both folders sitting side by side under `%LOCALAPPDATA%\ORBIT\Excel_Logs\`.

**Not independently verified in this environment**: no Windows/MSBuild
toolchain available here to rebuild and confirm Excel actually creates/reads
from the new `GLSense_Logs` folder end to end. This is a one-line, low-risk
change (matches an already-proven-working sibling codebase's exact naming),
but still needs a real rebuild + fresh Excel session to confirm.

### 65.3 Note: unrelated VS-generated `OrbitGLSense.vdproj` drift found and discarded, not committed

While checking for uncommitted changes per this session's own request, found
`OrbitGLSense.vdproj` had unstaged modifications neither requested nor made in
this session - almost certainly Visual Studio's "Detected Dependencies"
auto-refresh from having the project open (consistent with a screenshot
earlier in this engagement showing it open in VS with **Debug** as the active
solution configuration). Confirmed via diff inspection this drift was NOT
safe to commit - two concrete problems found:
1. The "Primary output from GLSense (Active)" file entry's `SourcePath`
   changed from `..\obj\Release\GLSense.dll` to `..\obj\Debug\GLSense.dll` -
   a direct consequence of Debug being the active configuration when VS last
   touched this project. Building the installer as-is would have packaged
   **debug binaries** into the shipped MSI.
2. `System.IO.Compression.dll`'s `Exclude` flag reverted from `TRUE` back to
   `FALSE` - undoing an earlier, deliberate fix (see this file's own
   `System.IO.Compression`/`System.IO.Compression.FileSystem` history) for a
   duplicate-target-location/WFP build warning.

Everything else in that diff was cosmetic GUID renumbering from VS re-listing
the same "Detected Dependencies" assembly set in a different order - not
functionally significant on its own, but not worth preserving either since it
was bundled with the two real problems above. Discarded the entire file's
uncommitted state via `git checkout --` rather than committing any of it -
the section 62/63 work (`GLSenseUninstallCleanup.exe`/`OrbitGLSense.zip`)
already committed earlier is untouched by this discard. **If this vdproj is
opened in Visual Studio again, switch the active Solution Configuration to
Release first** - opening/building it under Debug appears to be exactly what
triggers this class of drift.

---

## 66. `adxloader*.dll` SourcePath bug found and fixed, plus a TEMPORARY diagnostic to settle whether `adxpatch.exe` invalidates signatures afterward

### 66.1 Real bug found and fixed: the installer was packaging the UNSIGNED copies of adxloader.GLSense.dll/adxloader64.GLSense.dll

Investigating a user question about duplicate-signing led to comparing the two
physical copies of these files directly (`Get-FileHash`/`Get-AuthenticodeSignature`
in PowerShell, not guesswork): `OrbitGLSense.vdproj`'s `SourcePath` for both files
pointed at `..\Loader\adxloader*.GLSense.dll` (the git-tracked, Add-in-Express-
generated loader-stub source, confirmed via `git ls-files` - genuinely committed,
not build output), while `OrbitGLSense.vdproj`'s own `PreBuildEvent` signs a
COMPLETELY DIFFERENT file at `..\bin\Release\adxloader*.GLSense.dll` (the normal
per-build copy). Confirmed these are two distinct files on disk (different sizes -
`Loader\` copies were ~11,760 bytes smaller, exactly the size of an Authenticode
signature block) and confirmed via `Get-AuthenticodeSignature`: `Loader\` copies
were `NotSigned`; `bin\Release\` copies were `Valid` (correct Orbit Analytics, Inc.
cert, expires 2028-05-11). **The installer had been shipping unsigned
`adxloader.GLSense.dll`/`adxloader64.GLSense.dll` this whole time** - section 41's
signing work for these 2 specific files was a no-op for what actually ends up in
the MSI, since nobody had pointed the vdproj at the signed copy.

**Fix**: changed both `File` entries' `SourcePath` from `..\Loader\adxloader*.GLSense.dll`
to `..\bin\Release\adxloader*.GLSense.dll` - now matches exactly what `PreBuildEvent`
already signs. `TargetName` (what the file is called once installed) is unchanged.
The sibling `adxloader.dll.manifest` `File` entry was checked too and left alone -
confirmed byte-identical between `Loader\` and `bin\Release\` (manifests are plain
XML, not PE files, so Authenticode signing never touches them - no divergence risk
there).

**Status**: fixed, not yet rebuilt/tested (needs a real installer build to confirm
the packaged zip/MSI now contains the signed copies).

### 66.2 TEMPORARY diagnostic added to settle a second, still-open question: does `adxpatch.exe` invalidate signatures afterward?

`OrbitGLSense.vdproj`'s `PostBuildEvent` runs `adxpatch.exe` (Add-in Express's own
`/UAC=Off /RunActionsAsInvoker=true` MSI patcher) AFTER `PreBuildEvent` has already
signed `GLSense.dll`/`adxloader*.GLSense.dll`. Whether `adxpatch.exe` rewrites those
files' bytes as part of patching the built `.msi` (which would invalidate the
signature just applied moments earlier in the same build) couldn't be confirmed
from `adxpatch.exe`'s own usage output (it prints nothing at all, even with `/?`,
exit code 0) - its argument names (`/UAC`, `/RunActionsAsInvoker`) are known MSI
CustomAction-table/execution-context concepts, suggesting it patches MSI metadata
rather than embedded file payloads, but that's inference, not proof.

A live test attempt (`devenv.exe /Build Release /Project OrbitGLSense.vdproj`) did
NOT reach this question - it was blocked by two unrelated problems before
`OrbitGLSense`'s own `PreBuildEvent` ever ran:
1. `GLSense.Shared.pfx`/`GLSense.Loader.Core.pfx` strong-name key import failures
   (`MSB3325`/`MSB3321`, "may be password protected") - a pre-existing issue
   already noted in earlier CLAUDE.md sections, unrelated to today's work.
2. `OrbitGLSense`'s own pre-build validation failing with `HRESULT = 8000000A`
   under command-line `devenv /Build` specifically - possibly a known quirk of
   building legacy VS Setup/Deployment Projects headlessly rather than through the
   interactive IDE.

That attempt DID consume 3 real signing operations as a side effect
(`GLSense.Addin.Core.dll` + both `e_sqlite3.dll` copies genuinely needed re-signing
since `GLSense.Addin.Core` recompiled) - a real, if not wasted, cost, and a
concrete demonstration of "any recompile produces a fresh unsigned binary" from
the earlier discussion. `GLSense.dll` also recompiled during that attempt and is
currently sitting **unsigned** in `bin\Release\` (confirmed via
`Get-AuthenticodeSignature`) - this will self-heal the next time `OrbitGLSense`'s
own `PreBuildEvent` actually runs to completion.

**Diagnostic tooling added** so the NEXT real build (through the IDE, where the
`.pfx` prompt and Setup Project validation are expected to behave more reliably)
answers the question directly, without a second round-trip:
- `sign_file.cmd`: every invocation now logs a timestamped `[sign_file][DEBUG] ...
  invoked for "..." (config=..., force=...)` entry line, and - right after a file is
  either freshly signed or confirmed already-validly-signed - a
  `[sign_file][DEBUG] ... post-sign_file.cmd SHA256 for "...": <hash>` line via a
  new `:LogHashDebug` subroutine. This is the "before" baseline.
- `GLSenseSetup\verify_signatures.cmd` (new file): checks `GLSense.dll`/
  `adxloader.GLSense.dll`/`adxloader64.GLSense.dll` in `bin\Release\` and logs each
  one's current `Get-AuthenticodeSignature` status AND SHA256 hash, tagged
  `[verify-post-adxpatch]`. Wired into `OrbitGLSense.vdproj`'s `PostBuildEvent`,
  chained with `&&` right after `adxpatch.exe` - so it runs immediately after
  `adxpatch.exe`, in the same build, using the same file paths `sign_file.cmd`
  already signed moments earlier (during `PreBuildEvent`).
- **How to read the result**: if a file's SHA256 in the `[verify-post-adxpatch]`
  line matches the SAME file's `[sign_file][DEBUG] ... post-sign_file.cmd SHA256`
  line earlier in the same build log, `adxpatch.exe` did not touch it - the
  `PreBuildEvent` signature is genuinely what ships. If the hash differs, or
  `Status` isn't `Valid`, `adxpatch.exe` (or something else in that `PostBuildEvent`
  step) invalidated it after the fact.

**This is a TEMPORARY diagnostic, not a permanent build requirement** - both
`verify_signatures.cmd`'s wiring into the `PostBuildEvent` and `sign_file.cmd`'s
extra debug lines should be removed once this question is settled either way (see
this file's own header comment, which says so explicitly).

---

### 66.3 Question settled: `adxpatch.exe` does NOT invalidate the signatures - diagnostic removed

User ran a real Release rebuild with the 66.2 diagnostic in place and shared the
full build log. Direct comparison of `sign_file.cmd`'s pre-`adxpatch` SHA256 hash
against `verify_signatures.cmd`'s post-`adxpatch` SHA256 hash for all 3 files
came back **byte-for-byte identical**, with `Get-AuthenticodeSignature` reporting
`Status=Valid` post-`adxpatch` too:

| File | Pre-adxpatch SHA256 | Post-adxpatch SHA256 |
|---|---|---|
| `GLSense.dll` | `67D545C9...4C3CDA3` | `67D545C9...4C3CDA3` (match) |
| `adxloader.GLSense.dll` | `A35C04F6...889F7F` | `A35C04F6...889F7F` (match) |
| `adxloader64.GLSense.dll` | `0252EAE6...13D9E2` | `0252EAE6...13D9E2` (match) |

This also matched `adxpatch.exe`'s own console output exactly: `Disable UAC
action: The UAC popup window will not be shown for the MSI installer.` /
`Impersonation action: The 'adxregistrator.exe' custom action will be run with
the invoker's privileges.` - confirming the earlier inference from its
`/UAC=Off`/`/RunActionsAsInvoker=true` arguments: it patches the built `.msi`'s
own **CustomAction table** (elevation/impersonation settings for the
`adxregistrator.exe` custom action specifically), never the embedded file
payload bytes. **Conclusion: `PreBuildEvent`'s signing of `GLSense.dll`/
`adxloader.GLSense.dll`/`adxloader64.GLSense.dll` is genuinely what ships in
the final `.msi` - `adxpatch.exe` is not a risk to it.**

Same rebuild also confirmed 66.1's `SourcePath` fix is working (log shows
signing/packaging correctly resolving to `..\bin\Release\adxloader*.GLSense.dll`
now, not `..\Loader\...`).

**A real, separate, unrelated issue this same rebuild surfaced**: a transient
DigiCert timestamp-server failure (`SignTool error: The specified timestamp
server either could not be reached or returned an invalid response.`) caused
`GLSense.Addin.Core\bin\Release\x64\e_sqlite3.dll`'s signing to fail mid-build.
Because `post_build.cmd`'s three `sign_file.cmd` calls in Step 1 aren't
`&&`-chained/guarded, the script continued past that failure and completed
Steps 2-4 anyway - so that particular build's `OrbitGLSense.zip` was staged
with an **unsigned** `x64\e_sqlite3.dll` baked in (confirmed via
`Get-AuthenticodeSignature` directly - `NotSigned` - and the zip's timestamp
postdating the failed signing attempt), and `GLSense.Addin.Core` showed as
"failed" in VS's overall build summary despite its compile succeeding. Not a
code bug - a network hiccup reaching `http://timestamp.digicert.com` - but
worth knowing: **a single project reporting "failed" in the Rebuild summary
does not guarantee the resulting zip/MSI is fully signed** with this script
shape. Simply rebuilding again (retrying the timestamp call) resolves it. Not
fixed proactively in this pass (e.g. making Step 1's signing calls abort the
whole `post_build.cmd` on failure) since it wasn't asked for - flagging here in
case a future session wants to harden that.

Two other warnings seen in that log are benign/pre-existing, not new problems:
the `System.IO.Compression.dll` duplicate-target-location warning (already
known from earlier sessions) and a Windows-System-File-Protection warning
about `GLSenseUninstallCleanup.exe`'s source (`cmd.exe`) - advisory only, it
still packaged successfully (confirmed by the log's own `Packaging file
'GLSenseUninstallCleanup.exe'...` line).

**Diagnostic removed** per the user's explicit request now that the question
is settled: `sign_file.cmd` reverted to byte-identical with its pre-diagnostic
state (verified via `git diff` against the prior commit - empty diff),
`GLSenseSetup\verify_signatures.cmd` deleted, and `OrbitGLSense.vdproj`'s
`PostBuildEvent` reverted to just the plain `adxpatch.exe` call. Only 66.1's
genuine `SourcePath` bugfix remains in the vdproj.

---

## 67. Architectural leak: `GLSense.Addin.Core.dll` (and its whole private dependency
tree) is genuinely installed into `TARGETDIR`, defeating the AppDomain/hot-reload
design - `Exclude=TRUE` does not reliably prevent packaging

User-identified, then independently confirmed with ground-truth evidence (not just
build-log text). Per the whole hot-reload/AppDomain architecture (sections 14-17/40),
`GLSense.Addin.Core.dll` and its own exclusive dependencies are meant to exist ONLY
inside `OrbitGLSense.zip` (extracted at runtime by `UpdateBootstrapper` into
`AddinCore\Versions\{folder}\`) - never as static, permanently-installed loose files
sitting directly in `TARGETDIR`. `GLSense.csproj`'s own `ProjectReference` to
`GLSense.Addin.Core` is deliberately `<Private>False</Private>` specifically to
prevent this (confirmed: `GLSense.Addin.Core.dll` is genuinely absent from
`GLSense\bin\Release\` - `Private=False` correctly blocks the ProjectReference's own
copy-local step).

**Root cause**: `OrbitGLSense.vdproj` doesn't reference `GLSense.dll` as a plain file -
it uses `"Primary output from GLSense (Active)"`, a Project-Output-Group reference. VS's
Setup Project designer resolves this by inspecting the COMPILED ASSEMBLY's own metadata
(which still lists `GLSense.Addin.Core` as a referenced assembly regardless of
`Private=False` - that MSBuild setting only controls copy-local, not the compiled
reference list), locates the physical DLL wherever it can find it on disk (`GLSense.
Addin.Core`'s OWN separate `bin\Release\` output folder), and auto-adds it - plus its
entire transitive dependency chain - as individual "Detected Dependencies" File entries
that get packaged into `TARGETDIR`. This re-scan appears to run on effectively every
build/project-reload (consistent with section 65.3's earlier finding of VS silently
reordering/regenerating this same section's GUIDs).

**Confirmed via direct MSI extraction** (`msiexec /a "OrbitGLSense.msi" /qn
TARGETDIR=<tempdir>` - a real administrative extraction, not just reading the build
log's "Packaging file..." trace lines, which turned out to be an unreliable signal -
see below): the actually-installed folder genuinely contains `GLSense.Addin.Core.dll`,
`MahApps.Metro.IconPacks.Core.dll`, `MahApps.Metro.IconPacks.FontAwesome.dll`,
`Microsoft.Web.WebView2.Core.dll`, `Microsoft.Web.WebView2.Wpf.dll`,
`System.Data.SQLite.dll`, `AddinExpress.XL.2005.dll`, `AddinExpress.MSO.2005.dll` -
none of which are needed or wanted directly in `TARGETDIR` at all, since they're only
ever loaded by `AddinDomainLoader` from inside `AddinCore\Versions\{folder}\` (extracted
from `OrbitGLSense.zip`), never from the install root.

**Important secondary finding while verifying this**: the same MSI extraction also
showed `System.IO.Compression.dll` genuinely present in `TARGETDIR`, DESPITE both of
its existing vdproj entries (v4.0.0.0 GAC copy, v4.2.0.0 non-GAC copy) already being
marked `Exclude="11:TRUE"` from an earlier session's fix for the identical "duplicate
target location" warning. **`Exclude=TRUE` does not reliably keep a Detected-Dependency
file out of the actual packaged output** - this invalidates the originally-planned fix
for this section (marking the ~8 leaked Addin.Core-exclusive entries `Exclude=TRUE`,
matching the existing `System.IO.Compression.dll` pattern) before it was ever applied -
caught specifically by extracting and inspecting the real MSI rather than trusting the
vdproj's own `Exclude` flag or the build log's "Packaging file..." lines (which fire
regardless of Exclude status - an unreliable progress trace, not proof of inclusion).

**The only durable fix identified**: stop using `"Primary output from GLSense
(Active)"` (a Project-Output-Group reference) entirely, and replace it with a plain
`File` entry for `GLSense.dll` (`SourcePath = ..\bin\Release\GLSense.dll`) - exactly
the same pattern already proven working for `adxloader.GLSense.dll`/
`adxloader64.GLSense.dll` after section 66.1's fix. Plain `File` entries do not trigger
VS's automatic dependency-walking at all, so this is structural, not another flag to
maintain. `PreBuildEvent` already signs exactly this path (`$(ProjectDir)..\bin\Release\
GLSense.dll`), so no change needed there.

**Known, accepted tradeoff, not yet resolved**: `"Primary output from GLSense
(Active)"` is also what auto-creates the Solution-level build dependency (`OrbitGLSense`
depends on `GLSense`, confirmed in an earlier session - this is why building/rebuilding
`OrbitGLSense` alone also builds `GLSense`/`GLSense.Addin.Core`/`GLSense.Shared`/etc. in
the correct order). Removing it will very likely drop that automatic wiring. After
making this change, verify via Solution Explorer's Project Dependencies dialog whether
`OrbitGLSense` still depends on `GLSense` - if not, either re-check it there manually,
or rely on `Build > Rebuild Solution` (which builds everything regardless of per-project
dependency wiring) instead of building `OrbitGLSense` alone going forward.

**Decision**: given this exact vdproj has now shown two separate, surprising failure
modes from blind text-editing in this session alone (section 65.3's VS-generated GUID/
config drift, and this section's `Exclude=TRUE`-doesn't-work discovery), the user chose
to make this specific structural change (delete "Primary output from GLSense (Active)"
+ "Localized resources from GLSense (Active)" from the File System editor, then `Add
File...` browsing to `bin\Release\GLSense.dll`, then manually delete the now-orphaned
Addin.Core-exclusive Detected Dependency entries) themselves via the Visual Studio
Setup Project designer's own UI, rather than have it done via another blind text edit.

**Status**: diagnosed and confirmed with ground-truth evidence (real MSI extraction),
not yet fixed. **Next verification step once fixed**: re-run the same `msiexec /a`
extraction check and confirm `GLSense.Addin.Core.dll` and its exclusive dependencies
are genuinely gone from `TARGETDIR`, while `GLSense.dll`/`GLSense.Loader.Core.dll`/
`GLSense.Contracts.dll`/`GLSense.Shared.dll`/`adxloader*.dll`/`OrbitGLSense.zip`/
`manifest.json` remain (these are all genuinely needed directly in `TARGETDIR` - see
this section's own reasoning, and section 40 for why `AddinCore`'s colocated storage
design depends on `GLSense.dll`'s own folder being the install root).

---

## 68. Section 67's manual fix left 17 duplicate host-dependency entries - removed

After the user made section 67's structural fix (deleted "Primary output from GLSense
(Active)"/"Localized resources from GLSense (Active)", added `GLSense.dll` back as a
plain `File` entry via VS's own `Add File...` dialog), the File System editor showed
every one of the host's own legitimate shared dependencies listed TWICE (screenshot
confirmed: `NLog.dll`, `Office.dll`, `stdole.dll`, `System.Text.Json.dll`, etc. each
appearing as two rows under Application Folder).

**Root cause**: deleting the old Project-Output-Group reference removed the reference
itself but left its ALREADY-auto-detected dependency File-table entries behind as
orphans (VS doesn't retroactively clean those up). Then `Add File...` for the new plain
`GLSense.dll` entry triggered its OWN fresh dependency scan (a normal thing VS does when
you manually add an assembly file), re-detecting the exact same set of legitimate host
dependencies and adding a SECOND, new copy of each - layering on top of the stale
orphans instead of replacing them.

**Verified precisely via direct vdproj text audit** (not the File System editor UI,
which had already proven unreliable at surfacing true duplicate counts - see section
67's `System.IO.Compression.dll` finding): exactly 17 assembly names had 2 backing
File-table entries each (34 total, only 17 needed) - `GLSense.Contracts`, `GLSense.
Shared`, `GLSense.Loader.Core`, `NLog`, `office`/`Office.dll`, `stdole`,
`Microsoft.Office.Interop.Excel`, `Microsoft.Vbe.Interop`, `Microsoft.Bcl.
AsyncInterfaces`, `System.Buffers`, `System.Memory`, `System.Numerics.Vectors`,
`System.Runtime.CompilerServices.Unsafe`, `System.IO.Pipelines`, `System.Text.Json`,
`System.Text.Encodings.Web`, `System.Threading.Tasks.Extensions`.

**Reliable rule found for which copy to keep**: every pair had one entry with an
EXPLICIT `SourcePath = ..\bin\Release\<file>.dll` (the correct, newly-added-via-
`GLSense.dll`'s-own-scan copy) and one with a BARE `SourcePath = <file>.dll` (the stale
orphan, left resolvable only by whatever VS's original, now-deleted Project-Output scan
happened to find on disk at the time - GAC, NuGet cache, or another project's own bin
folder). Kept the explicit `..\bin\Release\` copy in every case, deleted the bare one -
confirmed each block is a consistent 31-line structure (GUID header through closing
`}`), verified 3 different blocks' exact boundaries before bulk-deleting via `sed`
across 9 merged line ranges (many of the 17 duplicate blocks were physically adjacent,
having all been added in the same batch scan), then re-verified via the same
`AssemblyAsmDisplayName` count script used in section 67 - every name now shows exactly
`1`, and a targeted grep confirmed all 17 kept entries have the correct `..\bin\Release\`
`SourcePath`. Brace-balance-checked before and after (`open=389 close=389`, and total
line count dropped by exactly 527 = 17 x 31, confirming no partial/malformed deletion).

**Status**: fixed via direct text edit (chosen over further manual UI cleanup, since the
File System editor has now proven unreliable twice at surfacing true duplicate/backing-
entry counts). Not yet rebuilt/tested - **next step: rebuild, then re-run the same
`msiexec /a "OrbitGLSense.msi" /qn TARGETDIR=<tempdir>` real-extraction check from
section 67 to confirm (a) `GLSense.Addin.Core.dll` and its exclusive dependency tree are
still genuinely absent from `TARGETDIR`, and (b) each of these 17 files now appears
exactly once in the installed folder, not twice.**

---

## 69. `GLReloadSourcePicker` crashed on first real install - cross-thread UI access from section 64's own step-log helpers

User did a genuine fresh install of the fixed MSI (sections 66-68), launched Reload from
the ribbon, and Excel crashed. Found directly from the real log
(`%LOCALAPPDATA%\ORBIT\Excel_Logs\GLSense_Logs\Logs\GLSense_Logs_17-Sep-2026.log` -
itself confirming section 65.2's `_New`-suffix removal is working correctly in a real
install) rather than guessing:

```
Context: AppDomain.UnhandledException (host)
Type: System.InvalidOperationException
Message: The calling thread cannot access this object because a different thread owns it.
Source: WindowsBase
TargetSite: Void VerifyAccess()
StackTrace:
   at System.Windows.Threading.Dispatcher.VerifyAccess()
   at System.Windows.DependencyObject.SetValue(DependencyProperty dp, Object value)
   at GLSense.GLReloadSourcePicker.SetBusy(Boolean busy)
   at GLSense.GLReloadSourcePicker.<ScanFolderAsync>d__21.MoveNext()
```

**Root cause**: this is the exact, already-documented WPF-dispatcher-thread-loss gotcha
specific to this VSTO hosting environment (see the reference memory on it) - this
host's WPF window doesn't reliably run under a `DispatcherSynchronizationContext`, so
an `await` continuation can resume on a background ThreadPool thread instead of hopping
back to the UI thread automatically. Section 64's own `ScanFolderAsync`/
`ValidateCandidateAsync` (the step-by-step progress feature) used plain `await
Task.Delay(OfflineStepDelayMs)` calls purely for pacing - and their continuations
(including the `SetBusy(false)` in `ScanFolderAsync`'s own `finally` block) resumed on
the wrong thread, throwing the moment they tried to set a `DependencyProperty`
(`BusyProgress.Visibility`, etc.) from off the UI thread. This is a real bug I
introduced with section 64's own enhancement - I should have applied this codebase's
own established pattern for this exact gotcha from the start rather than assuming a
normal WPF app's automatic UI-thread marshaling would hold here.

**Fix**: made every UI-touching leaf method in `GLReloadSourcePicker.xaml.cs`
thread-safe by construction, rather than trying to guard every individual call site -
`SetBusy(bool)`, `AppendLine(string, string)`, and `PromptNoUpdate(string, string)` now
each check `Dispatcher.CheckAccess()` first and re-invoke themselves via a
**synchronous** `Dispatcher.Invoke(...)` (never `await ...InvokeAsync(...)` - the
reference memory on this exact gotcha explicitly warns against that variant too) if
not already on the UI thread. `LogStep`/`LogSuccess`/`LogWarning`/`LogFailure` all
route through the now-safe `AppendLine`, so this covers every current call site without
needing individual fixes at each `await` point - traced through the whole file to
confirm no other direct `DependencyObject` touch happens after an `await` anywhere
(`ResetValidation()` and the `_candidate*`/`_isValidated` field writes are the only
other post-await-adjacent writes, and none of those are `DependencyObject`s, so they
carry no thread-affinity risk).

**Not independently verified in this environment**: no way to launch Excel/trigger this
exact flow here - fix reasoned through by tracing every code path in the file (matches
the same "make the leaf UI-touching method itself dispatcher-safe" pattern already used
elsewhere in this codebase, e.g. `GLBalanceConfigurator.xaml.cs`'s `ShowBusyOverlayAsync`
per CLAUDE.md section 2.4). **Needs a real rebuild + install + Reload-picker exercise
(both Online and Offline flows) to confirm the crash is actually gone.**

---

## 70. Balance Configurator: Combo/RefEdit column width reverted to 50/50 (AIPowered-only)

User flagged (with a screenshot) that every field row's ComboBox visibly dominates the
row while its RefEdit control (grid+eraser icon box) is cramped narrow next to it -
this is exactly section 2.3b's own deliberate change from an earlier session
("increase combo size, reduce refedit width": RefEdit's column changed from `Width="*"`
to a fixed `Width="150"`, letting the Combo's `Width="*"` column claim the rest).
Asked directly which way to adjust it; user chose a plain 50/50 split (reverting
2.3b's asymmetry, not just narrowing the gap).

**Fix**: all 15 field rows' `Grid.ColumnDefinitions` (Ledger, Activity, BalanceType,
StartDate, EndDate, Period, EndPeriod, Currency, CurrencyType, ActualFlag, Budget,
Encumbrance, JournalSource, JournalCategory, AccountAssignments) share the identical
`<ColumnDefinition Width="*"/>` (Combo) + `<ColumnDefinition Width="150"/>` (RefEdit)
pair with an identical preceding comment - changed the RefEdit column to `Width="*"`
too in one `replace_all` pass (all 15 confirmed via before/after grep counts: 15
instances of `Width="150"` -> 0; 15 instances of the new comment text). Label column
(`Width="Auto" SharedSizeGroup="ConfigLabelCol"`) is untouched - this fix is scoped
purely to the Combo/RefEdit split, not the label sizing established in section 2.3b.

**FinalWorkingCode needed no change** - checked its equivalent
`Views\GLBalanceConfigurator.xaml` before touching anything, and it already uses
`Width="140"` (label) + `Width="*"` (combo) + `Width="*"` (refedit) - a plain 50/50
split was already its existing state, meaning section 2.3b's "combo gets the lion's
share" change was AIPowered-only from the start (never mirrored to FinalWorkingCode).
This fix brings AIPowered back in line with FinalWorkingCode's own reference layout.

**Status**: implemented (AIPowered only), verified well-formed XML via PowerShell's
`[xml]` parser. Not yet rebuilt/tested by the user.

---

## 71. "Excel.exe stuck in background after close" - investigated and DISPROVEN as a
GLSense bug; root cause is machine-level (Bitdefender Endpoint Security Tools),
independent of the add-in entirely

User reported the classic section-29 symptom recurring: closing Excel leaves it running
in the background, and reopening while the old process is still alive can make the
add-in fail to load. Rather than re-guessing at code fixes, this was investigated with
direct, timed, reproducible measurements on the user's real machine (PowerShell polling
`Get-Process -Name EXCEL` from launch to process disappearance) across four separate
scenarios:

| Scenario | Elapsed (launch to vanish) |
|---|---|
| Open, do nothing, close (no Debug trace) | 75.35s |
| Open, do nothing, close (Debug trace attempted, but Debug button wasn't actually clicked - no trace lines) | 71.27s |
| Open, click Debug immediately, close (full trace captured) | 70.35s |
| **GLSense completely uninstalled**, open plain Excel, close | **64.97s** |

**Step 1 - proved GLSense's own shutdown code is not the bottleneck.** The
Debug-traced run captured the complete sequence with millisecond timestamps:

```
21:50:52.1929 AddinModule_AddinBeginShutdown fired - tearing down GLSense.Addin.Core before Excel exits.
21:50:52.1929 AddinEntry.Shutdown invoked.
21:50:52.1929 ConfiguratorPaneHost.Close invoked / no existing window, nothing to close
21:50:52.1994 WpfAppManager.Shutdown: shutting down the WPF Application/Dispatcher.
21:50:52.1994 FormulaCacheManager.EnsureLoaded: loaded 2 cached formula entries.
21:50:52.1994 ComMessageFilter revoked.
21:50:52.1994 ServiceLocator.Reset: clearing context and cached services.
21:50:52.1994 AddinDomainLoader.Unload: unloading AppDomain.
21:50:52.2194 AddinDomainLoader.Unload: AppDomain unloaded successfully.
21:50:52.2194 AddinModule_AddinBeginShutdown: teardown complete.
```

Every step - including the actual `AppDomain.Unload()` call - completes in **under 30
milliseconds total**. This directly confirms sections 16.1/29's own defensive design
(the bounded 5-second `AddinDomainLoader.Unload` wait, the background/non-foreground
Task wrapping `AppDomain.Unload`) is working exactly as intended and is nowhere near
being the cause of any multi-second delay, let alone 60-70 seconds.

**Step 2 - proved it isn't GLSense-specific at all.** With GLSense fully uninstalled,
a completely vanilla Excel session (no add-ins) still took 64.97 seconds to fully
vanish after closing - statistically indistinguishable from every GLSense-installed
run. This rules out the add-in's AppDomain/shadow-copy architecture (which was the
leading hypothesis - shadow-copying creates freshly-written, previously-unseen
assembly files in a temp cache folder on every session, exactly the pattern
EDR/antivirus behavioral engines scrutinize) as the actual trigger, since the delay
persists with zero GLSense code loaded.

**Conclusion**: this is a machine-level characteristic, not a GLSense bug. Confirmed
via `Get-CimInstance -Namespace root\SecurityCenter2 -ClassName AntivirusProduct` and
`Get-Process` that **Bitdefender Endpoint Security Tools** is actively running on this
machine (`EPSecurityService` x5, `EPProtectedService`, `EPIntegrationService`,
`bdredline`), alongside Windows Defender (itself disabled, `AntivirusEnabled=False`,
in Bitdefender's favor - a normal enterprise configuration). The consistent ~60-75
second delay on every single `EXCEL.EXE` close, regardless of what's loaded inside it,
strongly matches endpoint-security software intercepting/scanning a process on exit
before releasing it - a well-documented EDR behavior pattern, and one that happens to
apply to Excel specifically (not just processes hosting GLSense).

**Practical guidance for the user in the meantime**: don't relaunch Excel immediately
after closing it - wait until the old `EXCEL.EXE` process has actually disappeared
from Task Manager first. Re-opening while the old process is still lingering (for
reasons entirely outside GLSense's control) is what causes the "add-in fails to load"
symptom, via file-lock/COM-registration collisions between the still-alive old
instance and the new one.

**Not something to fix in the GLSense codebase** - the actual root cause sits in
Bitdefender's own process-exit scanning behavior (or general Windows/Office
interaction with it), which is outside this application's control. See the IT email
drafted alongside this investigation (not committed to source control) for the
suggested next step: asking IT to check Bitdefender's Advanced Threat Control/Process
Inspector policy for `EXCEL.EXE` specifically, since a consistent ~60-75 second delay
on every single close is unusually long even for legitimate on-exit scanning and may
indicate a policy tuning opportunity rather than expected behavior.

---

## 72. `GLReloadSourcePicker`: removed the auto-scan-Downloads-on-open default

`Mode_Checked`'s Offline branch used to default `TxtFolder.Text` straight to the
Downloads folder and immediately `await ScanFolderAsync(...)` it - which fires
unconditionally the instant the window opens (Offline is the default mode whenever
`_onlineAvailable` is false, i.e. most of the time), regardless of what the user
actually wants to do. Downloads is very often the largest, most heavily-populated
folder on a machine, so enumerating it (`Directory.GetFiles(folder, "manifest*.json")`
+ `Directory.GetFiles(folder, "v*.zip")`) right at window construction could visibly
delay the window even appearing, for a scan the user may not have wanted at all.

**Fix**: `Mode_Checked`'s Offline branch no longer defaults or scans anything - it just
sets a placeholder prompt ("Click \"Browse...\" to select a folder..."). Scanning only
ever happens now when the user explicitly clicks **Browse...**, which already had its
own independent Downloads fallback (`BtnBrowse_Click`'s `dialog.SelectedPath =
Directory.Exists(TxtFolder.Text) ? TxtFolder.Text : GetDownloadsFolder()`) for the
folder-picker dialog's own starting point - that convenience is unchanged, it just no
longer triggers an actual scan until a folder is deliberately chosen. `Mode_Checked`
no longer needs `async`/`await` at all now that its only asynchronous work was this
removed auto-scan - changed from `async void` to plain `void` accordingly (would
otherwise be a CS1998 "lacks await operators" warning).

**Status**: implemented, not yet rebuilt/tested by the user.

---

## 73. `OrbitGLSense.vdproj` recreated from scratch via VS's New Project wizard - the section 67 leak reappeared immediately, fixed the same way plus a stronger, evidence-based audit

User decided to recreate the whole `OrbitGLSense` installer project from scratch (own
call: "I wish to recreate the installer project again as i might have messed up few
things") rather than keep hand-patching the old one. Sequence: old project's
`.vdproj` file and its `GLSense.sln` reference were deleted as a checkpoint commit
(`d0fccb7`), the user then created a brand-new Setup Project via VS's wizard at the
same path (`GLSense\GLSenseSetup\OrbitGLSense.vdproj`), added most of the pieces
themselves, and asked for the remaining gaps to be wired directly (no VS UI access in
this environment - direct `.vdproj` text edits, same approach as sections 67/68).

**The exact same architectural leak from section 67 was back, from this project's very
first "Detected Dependencies" scan** - proof this isn't something that only happens
after repeated manual edits over time, it's inherent to how VS's Setup Project
dependency detector treats a "Primary output from GLSense (Active)" / "Localized
resources from GLSense (Active)" Project-Output reference: walking GLSense.dll's own
build graph pulled in `GLSense.Addin.Core.dll` and its entire private dependency tree
(MahApps.Metro.IconPacks.Core/FontAwesome, System.Data.SQLite, Microsoft.Web.WebView2.
Core/Wpf, System.Net.Http, plus a duplicate non-GAC `System.IO.Compression.dll`) right
back into the installer, exactly like before.

**This time, instead of eyeballing the ~35-entry Detected Dependencies list to guess
which are genuinely host-required vs. Addin.Core-only leaks, the vdproj's own
`Hierarchy` block (`MsmKey`/`OwnerKey` pairs - VS's internal "what requires what" merge
-module ownership graph) was parsed programmatically** (a small PowerShell regex
script, `python3`/`python` weren't available in this environment) to get a ground-truth
answer per entry: does this dependency have ANY path back to a genuinely
host-referenced project (`GLSense.Contracts`/`GLSense.Shared`/`GLSense.Loader.Core`/
`AddinExpress.MSO.2005`/`AddinExpress.XL.2005`/Office-Excel-Vbe interop), or is its
*only* non-root owner `GLSense.Addin.Core` itself? This settled two things the earlier,
by-eye pass in section 67/68 couldn't answer with confidence:
- The whole `System.Text.Json` dependency chain (`Microsoft.Bcl.AsyncInterfaces`,
  `System.Buffers`, `System.Memory`, `System.Numerics.Vectors`,
  `System.Runtime.CompilerServices.Unsafe`, `System.Text.Encodings.Web`,
  `System.IO.Pipelines`, `System.Threading.Tasks.Extensions`) turned out to be
  genuinely needed - `System.Text.Json` itself is owned by BOTH `GLSense.Addin.Core`
  AND `GLSense.Shared` (which parses `manifest.json` via `VersionParser`, see section
  14.2), and the host references `GLSense.Shared` directly. All of these were kept.
- `System.Net.Http` looked ambiguous at first (it was a legitimate dependency of the
  old `UpdateBootstrapper`'s remote-manifest-check code path), but section 17 already
  removed that entire HTTP branch from `GLSense.Loader.Core` ("local-host removed" -
  `UpdateBootstrapper` is now a strictly 3-branch, folder-only decision tree with no
  network calls at all). The Hierarchy graph confirmed `System.Net.Http`'s only
  non-root owner is `GLSense.Addin.Core` now - genuinely Addin.Core-exclusive today,
  even though it wouldn't have been a few sections ago. Deleted.
- `System.IO.Compression.FileSystem` and the GAC-flavored `System.IO.Compression`
  (v4.0.0.0, `AssemblyIsInGAC=TRUE`) are genuinely needed - both are owned by
  `GLSense.Loader.Core` (which still does the zip-extraction step in
  `UpdateBootstrapper`, per section 15/17) as well as by `GLSense.Addin.Core` - kept,
  `Exclude` left as `TRUE` on the GAC copy (Windows already has it, shouldn't ship it)
  and `FALSE` on `.FileSystem` (needs shipping). Only the SECOND, non-GAC
  `System.IO.Compression` v4.2.0.0 duplicate (owned only by `GLSense.Addin.Core` + the
  Primary Output root) was the actual leak - deleted, matching the section 66.1-era
  "keep the GAC one, delete the non-GAC duplicate" reasoning, now confirmed by the
  ownership graph instead of inferred from `msiexec /a` output alone.

**Fix, mirroring section 67/68's proven pattern exactly:**
- Removed both `ProjectOutput` entries (`Built` = Primary Output, and
  `LocalizedResourceDlls`) - `"ProjectOutput" { }` is now empty.
- Added `GLSense.dll` as a plain `{1FB2D0AE-D3B9-43D4-B9DD-F88EC61E35DE}` File entry
  (`SourcePath = "..\bin\Release\GLSense.dll"`) instead - the same plain-FileEntry type
  GUID already used for `adxloader.GLSense.dll`/`adxloader64.GLSense.dll` in this same
  project, deliberately NOT the `{9F6F8455-...}` AssemblyEntry type (which carries the
  `AssemblyAsmDisplayName`/`ScatterAssemblies` metadata that makes VS treat it as
  something to re-walk for dependencies).
- Deleted (not merely `Exclude="TRUE"`, per section 67's own hard-won "Exclude doesn't
  reliably keep a file out of the built MSI" finding) all 7 confirmed Addin.Core-only
  entries: `GLSense.Addin.Core.dll`, `MahApps.Metro.IconPacks.FontAwesome.dll` +
  `.Core.dll`, `Microsoft.Web.WebView2.Wpf.dll` + `.Core.dll`,
  `System.Data.SQLite.dll`, `System.Net.Http.dll`, and the duplicate non-GAC
  `System.IO.Compression.dll` v4.2.0.0.
- Fixed both `adxloader.GLSense.dll`/`adxloader64.GLSense.dll` `SourcePath`s (this
  brand-new project had reverted to the unsigned `..\Loader\...` copies again) back to
  `..\bin\Release\...`, matching section 66.1.
- Added the missing uninstall-cleanup wiring (user supplied the exact checklist,
  matching the original `cc412fc` commit byte-for-byte): a plain File entry
  (`SourcePath = "C:\Windows\System32\cmd.exe"`, `TargetName =
  "GLSenseUninstallCleanup.exe"` - Windows Installer copies and renames it during
  install, it's never literally `cmd.exe` on the target machine) plus its Uninstall-only
  `CustomAction` (`InstallAction="3:4"`, `Condition = "REMOVE=\"ALL\" AND NOT
  UPGRADINGPRODUCTCODE"`, `Arguments = "/c if exist \"[TARGETDIR]AddinCore\" rd /s /q
  \"[TARGETDIR]AddinCore\" & exit /b 0"`), completing the same 4-custom-action set
  (Install/Rollback/Uninstall `adxregistrator.exe` + this) the old project had.
- Left the `Hierarchy` block's now-dangling `Entry` records (pointing at the 7 deleted
  `MsmKey`s) untouched - this block is only VS's own UI bookkeeping for the Detected
  Dependencies tree view, not something the MSI build itself validates; section 68's
  prior successful fix left the same kind of stale entries behind with no observed
  ill effect, and VS reconciles/regenerates this block the next time the project is
  opened or a dependency is re-scanned.
- Verified via brace-balance count (372 open / 372 close) and targeted regex sweeps
  that zero occurrences of `MahApps.Metro.IconPacks`/`System.Data.SQLite`/
  `Microsoft.Web.WebView2`/`System.Net.Http`/`GLSense.Addin.Core.dll` remain anywhere in
  the file, and that `GLSense.dll`/`GLSenseUninstallCleanup` each appear the expected
  number of times.

**Status**: superseded by 73.1 below - the fix above was real but incomplete; a real
rebuild's `msiexec /a` extraction caught a second, more serious bug in the same pass.

### 73.1 The real bug the fix above introduced: removing Primary Output also silently broke every other Detected Dependency's SourcePath resolution

The user rebuilt in VS immediately after 73's fix and reported "All dependencies are
vanished" in VS's own File System editor. Before touching anything further, the actual
`.vdproj` text was re-checked directly (not VS's UI) - all ~20 kept dependencies
(`GLSense.Contracts`/`Shared`/`Loader.Core`, AddinExpress, Office/Excel/Vbe interop,
NLog, the `System.Text.Json` chain) were still present with `IsDependency=TRUE` and
`Exclude=FALSE`. The working theory at that point was that this was purely a VS UI
quirk (the "Detected Dependencies" tree view needing a live Project Output reference
to render itself, cosmetic only) - the user was warned not to "reload dependencies"
via VS (re-adding Primary Output), since that would immediately reintroduce the whole
section 67/73 leak, and a real rebuild + `msiexec /a` extraction was proposed instead
to settle it properly rather than trust either assumption.

**The rebuild + extraction proved the "cosmetic UI quirk" theory wrong.** The build
itself succeeded with no errors, but its own `Packaging file '...'` log lines already
hinted at the real problem (only 10 files logged, not the ~30 expected) - and the
`msiexec /a "OrbitGLSense.msi" /qn TARGETDIR=<dir>` extraction confirmed it
definitively: **every single kept dependency with a bare (folder-less) `SourcePath`
was silently absent from the actual installed payload** - `GLSense.Contracts.dll`,
`GLSense.Shared.dll`, `GLSense.Loader.Core.dll`, `AddinExpress.MSO.2005.dll`,
`Microsoft.Office.Interop.Excel.dll`, `NLog.dll`, the whole `System.Text.Json` chain,
all of it. No error, no warning - the setup build engine just quietly skipped them.
This would have shipped a broken add-in (every one of those DLLs is a hard runtime
dependency of `GLSense.dll` itself).

**Root cause**: a `{9F6F8455-...}` AssemblyEntry-type File entry with `AssemblyIsInGAC
= FALSE` and a bare filename `SourcePath` (no folder) has no path of its own to
resolve from - it relies entirely on VS's Setup Project engine using the *live Project
Output reference* as a resolution anchor (walking the referencing project's own
resolved-reference list to find where each bare-named dependency actually sits on
disk) at build time. This is a separate, previously-unknown-to-this-engagement
mechanism from the "Detected Dependencies" *scanning* trigger fixed in section 67/73 -
removing Primary Output didn't just stop the scan (the intended, correct effect), it
also broke the resolution path for every dependency that scan had ever found with a
bare `SourcePath`, even ones we deliberately wanted to KEEP.

**How this was actually fixed - by diffing against the section 67/68-era, independently
`msiexec /a`-verified OLD project** (pulled from git history, `commit 77e7d88`, before
its own deletion) rather than reasoning from first principles a second time: every kept
dependency in the OLD project had one of two forms, and NONE were left as an
unresolvable bare filename:
- `AssemblyIsInGAC = TRUE` + bare `SourcePath` (e.g. `AddinExpress.MSO.2005.dll`,
  `AddinExpress.XL.2005.dll`, `System.IO.Compression.dll`,
  `System.IO.Compression.FileSystem.dll`) - resolved via the GAC by strong name at
  build time, genuinely independent of any Project Output reference. Confirmed all
  four are actually present in this machine's GAC
  (`C:\Windows\Microsoft.NET\assembly\GAC_MSIL\...`) before trusting this.
- `AssemblyIsInGAC = FALSE` + an **explicit** `..\bin\Release\<file>` `SourcePath` -
  every other kept dependency (17 of them: `GLSense.Contracts`/`Shared`/`Loader.Core`,
  `Microsoft.Bcl.AsyncInterfaces`, `Microsoft.Office.Interop.Excel`,
  `Microsoft.Vbe.Interop`, `NLog`, `office`/`Office.dll`, `stdole`, `System.Buffers`,
  `System.IO.Pipelines`, `System.Memory`, `System.Numerics.Vectors`,
  `System.Runtime.CompilerServices.Unsafe`, `System.Text.Encodings.Web`,
  `System.Text.Json`, `System.Threading.Tasks.Extensions`) - all confirmed to
  genuinely exist at `GLSense\bin\Release\` (MSBuild's normal Copy-Local behavior for
  a ProjectReference/non-GAC reference) before assigning the path.

A PowerShell script (no `python3`/`python` available in this environment) parsed both
the old and new `.vdproj`'s `File` sections and diffed `SourcePath`/`Exclude`/
`AssemblyIsInGAC` per assembly name to catch every discrepancy systematically, rather
than re-eyeballing ~30 entries a second time - this is what caught all 22 fixes needed
(17 SourcePath corrections, 3 `AssemblyIsInGAC` flips to `TRUE`, 2 `Exclude` flips:
`System.IO.Compression`'s GAC copy `TRUE`->`FALSE`, since the old project shipped it
too). One entry - `AddinExpress.MSO.2005.tlb` - was in the old project with
`Exclude=FALSE`, but the `.tlb` file couldn't be found anywhere on this machine (not in
`GLSense.Build\bin\Release\`, not in the Add-in Express install directory, not in the
GAC) - rather than guess a path and risk breaking a build that had just started
succeeding, this one entry was deliberately left `Exclude=TRUE` (its already-proven-
working state) and flagged as an unresolved, lower-priority difference rather than
force-matched.

**User-confirmed, full end-to-end validation after this fix**:
1. A real VS rebuild succeeded with the packaging log now showing every expected file
   (not just 10).
2. A real install + Excel session's log file was checked specifically for
   `AssemblyResolve` activity (the user's own direct ask, since this is exactly the
   kind of symptom that would show up as a runtime `FileNotFoundException` if any
   dependency were still silently missing) - all 16 occurrences were the benign,
   expected `"ignoring resource assembly request: ...resources, ... Culture=en-US/en"`
   pattern (.NET's normal satellite-resource-culture probing for `GLSense.Addin.Core`
   and `MahApps.Metro.IconPacks.FontAwesome`, which ship no localized resources - the
   code already explicitly recognizes and logs-ignores these at `DEBUG` level). Zero
   `ERROR`-level entries, zero exceptions, only 3 already-expected `WARN` lines
   (`[RibbonDiagnostic]` pre-login dump, `GLReloadSourcePicker`'s "no manifest+zip
   pair" message on a fresh install).
3. Uninstall was tested and confirmed the whole `Orbit Analytics` folder under
   `%LOCALAPPDATA%` was fully cleaned up - the `GLSenseUninstallCleanup.exe` custom
   action (added in this same recreation pass, section 73) works correctly end to end.

**If a future recreation of this installer project shows the same "all dependencies
vanished" symptom again**: don't assume it's a harmless VS UI quirk a second time -
that assumption was wrong here. Immediately diff the new project's `File` section
against this section's confirmed-good baseline (or the git history of this exact
commit) for bare, non-GAC `SourcePath` entries, and fix those before ever running
`msiexec /a` again.

**Status**: RESOLVED, user-confirmed via a real install + Excel session + uninstall
cycle. This closes out the `OrbitGLSense.vdproj` recreation effort (sections 67-73.1) -
the installer project is back to full parity with its pre-recreation, proven-working
state, now with `GLSenseUninstallCleanup.exe` included from the start.

---

## 74. Second recreation of `OrbitGLSense.vdproj` (`GLSense\OrbitGLSenseSetups\`) - the
"Exclude via VS's right-click UI" approach, done properly, is the actual, final,
correct answer - not the Primary-Output-removal approach from sections 67-73.1

After 73.1 closed out, the user recreated the installer project a THIRD time (again at
a fresh location, `GLSense\OrbitGLSenseSetups\OrbitGLSense.vdproj` - not the old
`GLSense\GLSenseSetup\` path, which is now an orphaned, still-git-tracked leftover no
longer referenced by `GLSense.sln`; left untouched, not deleted, since removing it
wasn't asked for), explicitly rejecting the sections 67-73.1 approach (deleting the
Primary Output reference and hand-managing every dependency's `SourcePath`) in favor of
the much simpler, VS-native one this whole saga had circled around without fully
trusting: **keep Primary Output, let VS auto-detect every dependency exactly as it
always does, and exclude the unwanted ones via VS's own right-click "Exclude" context
menu action** - explicit user instruction: "Let the installer add project dependencies
or primary output. We only need to exclude them in UI by right click and exclude."

This is a deliberate reversal of the section 67 finding ("Exclude=TRUE does not
reliably prevent packaging") - but that finding was never re-tested via the actual VS
UI action; every prior test of it was against `Exclude=TRUE` flags already sitting in
the `.vdproj` text (inherited from a stale prior scan, or set by direct text edit), not
freshly applied via a live right-click in the IDE. This time it was tested properly,
with real, mechanical, three-round verification:

1. **First check (cosmetic-only)**: after applying the excludes, the user closed and
   reopened Visual Studio specifically to see whether the excluded state survives a
   project reload - it did. (Recall section 73.1: reopening a project can visually
   reset the "Detected Dependencies" tree in VS's own UI, unrelated to the underlying
   file - the user was specifically checking this wasn't happening here.)
2. **Second check (real install, ground truth)**: a clean rebuild + MSI install,
   directly inspecting the real installed folder
   (`%LOCALAPPDATA%\Orbit Analytics\GLSense\`) file-by-file, cross-referenced against
   the `.vdproj`'s actual `Exclude` flags (parsed with the same PowerShell block-parser
   used throughout this saga, not by eye). First pass: `MahApps.Metro.IconPacks.Core`/
   `.FontAwesome`, `Microsoft.Web.WebView2.Wpf`/`.Core`, and `System.Data.SQLite` were
   all correctly `Exclude=TRUE` and genuinely absent from the real install - proving
   the UI-driven exclude DOES work reliably, contrary to the original section 67
   assumption. The same pass found `GLSense.Addin.Core` and `System.Net.Http`
   themselves were still `Exclude=FALSE` (simply never excluded - an easy pair to miss
   in a ~30-entry list, not a mechanism failure) and genuinely present in the install.
3. **Third check (after the fix)**: user excluded those two remaining entries,
   rebuilt, reinstalled, and the same folder-vs-`.vdproj` cross-reference confirmed
   both are now genuinely absent, with every legitimate dependency (`GLSense.Contracts`/
   `Shared`, `AddinExpress.MSO.2005`/`.XL.2005`, Office/Excel/Vbe interop, `NLog`,
   `stdole`, the whole `System.Text.Json` chain) still present and correct.

**What this means for future work on this file**: the section 67-73.1 approach
(deleting Primary Output, hand-writing every `SourcePath`) is now SUPERSEDED - it was a
real, working fix for its time, but it fights VS's own dependency model and requires
manually re-deriving every dependency's correct path/GAC-resolution strategy by hand
(the exact fragility that caused 73.1's whole silent-packaging-failure detour). The
proven, simpler, VS-native approach going forward is: **keep the Primary Output/
Project Output reference in place, let VS auto-populate Detected Dependencies, and
individually right-click -> Exclude every entry that's actually Addin.Core-exclusive**
(currently: `GLSense.Addin.Core` itself, `MahApps.Metro.IconPacks.Core`/`.FontAwesome`,
`Microsoft.Web.WebView2.Wpf`/`.Core`, `System.Data.SQLite`, `System.Net.Http` - and
optionally the duplicate non-GAC `System.IO.Compression` v4.2.0.0 entry, which is
redundant but harmless since the GAC v4.0.0.0 copy already ships correctly excluded).
If a future project recreation reintroduces this leak again, exclude exactly this list
via the UI and verify with the same real-install-folder-vs-`.vdproj`-Exclude-flag cross
-check - don't reach for Primary-Output removal again.

My own added pieces (signing paths + custom action) were layered on top of the user's
UI-driven setup without disturbing it: both `adxloader.GLSense.dll`/
`adxloader64.GLSense.dll` `SourcePath`s were corrected from the unsigned `..\Loader\...`
copies (VS's fresh detection default) to the signed `..\bin\Release\...` copies
(section 66.1's standing fix, re-applied here), and `GLSenseUninstallCleanup.exe` (a
renamed `cmd.exe` File entry + its Uninstall-only `CustomAction`, `Condition =
REMOVE="ALL" AND NOT UPGRADINGPRODUCTCODE`, deleting `[TARGETDIR]AddinCore`) was added
fresh, matching the original `cc412fc` commit exactly - everything else in the file
(Primary Output, every auto-detected dependency, the 3 `adxregistrator.exe` custom
actions, `manifest.json`/`OrbitGLSense.zip`/the `AddinCore\Manifest` folder,
`ProductCode`/`UpgradeCode`) was left exactly as VS and the user had already set it up,
per explicit instruction not to delete or restructure anything.

**Status**: RESOLVED, user-confirmed via a real clean rebuild + MSI install + direct
installed-folder inspection (not just a build-log read) showing every unwanted
dependency absent and every required one present. This is now the standing, trusted
approach for this installer project - see this section first if the leak or a missing-
dependency symptom ever reappears, before re-deriving anything from sections 67-73.1.

---

## 75. Manifest.json schema rework: dropped `downloadUrl`, added `release`/`folderName`/
`fileName`; zip filename and `Versions\` folder name both switched to lowercase `v`

Follow-up request, after section 45's colocated-storage work had already shipped: the
manifest.json post_build.cmd writes needed three schema changes, plus a naming-
consistency fix once the schema change exposed a real accumulation bug.

**A) `downloadUrl` removed entirely** (not left as an empty string) from
`GLSense.Addin.Core\post_build.cmd`'s hand-rolled manifest JSON. Verified via a full
grep before removing it: the only real reader of `VersionInfo.DownloadUrl` is
`GLReloadSourcePicker.xaml.cs`'s Online flow, which parses a completely separate JSON
payload fetched live from `{LoginUrl}/glsense/projectdlls` (now section 76's list
endpoint) - never this local file. The zip is already sitting right next to this
manifest, so there was never anywhere for a local download URL to point.

**B) `"release": false`** added - a placeholder for a future "was this a deliberately
cut, non-dev release" flag. No consumer reads it yet; always written `false` for now.

**C) `"folderName"`/`"fileName"`** added - the exact `Versions\{folderName}\` extraction
target and the zip's own filename, both computed once in a new STEP 2b (before the zip
is built) and reused verbatim for the JSON body, so they can never drift from each
other. `VersionInfo.cs` (`GLSense.Contracts`) gained matching `FolderName`/`FileName`
properties (added later, in section 76's Task 1, once a real consumer needed them -
before that they were write-only, inert JSON fields, same "ignored until something
reads them" pattern as section 14.2's `downloadUrl`/`checksum`/`notes`/`mandatory`).

**D) The zip filename gained a timestamp for uniqueness** - `v{version}.zip` (stable
only because the version rarely changes) became `v{version}_{releaseDateSafe}.zip`
(same shape as the `Versions\` folder name, computed by the identical safe-date
algorithm). **This surfaced a real accumulation bug that had to be fixed in the same
pass**: since the zip filename is no longer stable across builds at the same version,
two things that used to be implicitly true (only ever one zip in
`SetupFiles\{Config}\Manifest\`; only ever one zip in the live `AddinCore\Manifest\`
folder `GLSense\post_build.cmd` copies into) stopped being true - a build no longer
overwrites the previous build's differently-named zip, it just adds another one
alongside it. `UpdateBootstrapper`/`GLReloadSourcePicker`'s Offline scan both resolve
"the" zip via a bare `Directory.GetFiles(dir, "*.zip").First()`/`FirstOrDefault()`
wildcard with no newest-first ordering - two zips present means whichever one Windows
happens to enumerate first could get extracted instead of the one just built. Fixed by
adding explicit cleanup (`for %%Z in ("...\*.zip") do del /Q "%%Z"`) immediately before
each write/copy step in both `GLSense.Addin.Core\post_build.cmd` (before compressing)
and `GLSense\post_build.cmd` (before the `xcopy` into `AddinCore\Manifest\`) -
guarantees exactly one zip survives at each stage, verified via three consecutive real
rebuilds confirming no accumulation.

**E) Lowercase `v` everywhere, not just the zip.** Follow-up request: make
`ReleaseHistoryStore.BuildFolderName` (`GLSense.Shared`) - the actual function that
computes the REAL `Versions\{folderName}\` extraction target at runtime, independent of
what post_build.cmd writes into the manifest as metadata - use lowercase `v{version}_
{releaseDateSafe}` instead of uppercase `V{version}_{releaseDateSafe}`, so the folder
name visually matches the zip filename's own `v` prefix. This is safe: NTFS folder
lookups are case-insensitive regardless, and every consumer of an already-catalogued
`FolderName` (from `ReleaseHistory.json`) reads it back verbatim rather than
re-deriving or case-comparing it - pre-existing `V...` folders from before this change
keep resolving correctly, nothing needed to migrate.

**Verification**: every change in this section was verified with real MSBuild rebuilds
in this environment (not just code review) - confirmed the manifest.json produced
matches the new schema exactly, confirmed no zip accumulation across 3 consecutive
rebuilds in both Debug and Release, and fed the generated manifest.json through the
real compiled `VersionParser`/`VersionInfo` classes to confirm it parses without error
(missing `downloadUrl` correctly defaults to empty; the new fields are silently ignored
by anything that doesn't yet read them, per `System.Text.Json`'s default
non-strict-unmapped-member behavior, already relied on throughout this codebase since
section 14.2).

**Status**: implemented and build-verified, user-confirmed. See section 76 for the
feature this schema rework was actually done in service of.

---

## 76. GLReloadSourcePicker: multi-version Online mode (server integration still
pending - `/glsense/versions`/`/glsense/manifest`/`/glsense/download` don't exist yet)

Replaces Online mode's old single-"check the latest release" flow with a server release
list: every release not yet on this machine is shown as a checkbox row (Loaded/Already
Downloaded/New), selected releases get fetched and catalogued in one batch, and the
newest release across the whole local catalog afterward becomes what's actually loaded
- with **no new "pick latest" logic needed anywhere**, since `UpdateBootstrapper.
ResolveVersionToLoad`'s existing branch 3 (already shipped, section 17/40) already does
exactly this once nothing is staged in `Manifest\`.

Full design: `docs/superpowers/specs/2026-09-18-online-reload-multiversion-design.md`.
Full implementation plan (7 tasks, each independently reviewed, plus a consolidated
final-review fix wave): `docs/superpowers/plans/2026-09-18-online-reload-multiversion.md`.
**Dedicated follow-up checklist for once the server exists**:
`docs/superpowers/plans/2026-09-18-online-reload-multiversion-followup.md` - read that
file, not this section, when server integration work actually resumes.

### What shipped (code-complete, build-verified, NOT live-tested - no server exists yet)

- `VersionInfo.cs` (`GLSense.Contracts`) - added `FolderName`/`FileName` properties
  (the write-only fields section 75 added to the JSON schema now have a real reader).
- `UpdateBootstrapper.ExtractAndCatalog` (`GLSense.Loader.Core`, new) - verifies a
  zip's checksum against its manifest, extracts into `Versions\{folderName}\`, writes
  the per-version manifest.json snapshot, appends to `ReleaseHistory.json`. Shared by
  BOTH the existing Install/Offline path (`ExtractManifestZipAndAdopt`, refactored into
  a thin wrapper around this) and the new Online bulk-download loop - one
  verify-extract-catalog implementation, not two.
- `OnlineReleaseRow.cs`/`OnlineReleaseClassifier.cs` (new, `GLSense\Views\`) - the grid
  row model and the pure (no WPF/HTTP) Loaded/Already-Downloaded/New classification +
  default-selection logic.
- `GLReloadSourcePicker.xaml`/`.xaml.cs` - Online panel replaced with a DataGrid +
  details panel; `BtnCheckOnline_Click` now fetches/classifies the server's full list
  instead of checking one version; `BtnFetchAndReload_Click` is the new per-row
  download-and-catalog loop, closing the dialog only if at least one release succeeds.

### Bugs found and fixed DURING this implementation (all via real testing, not just
code review - worth knowing before touching this code again)

- **Dispatcher-safety gaps caught twice in the plan's own authoring, not just the
  implementation.** Both `LoadOnlineReleasesAsync`'s row-population loop and
  `BtnFetchAndReload_Click`'s `DialogResult`/`Close()` sequence originally ran
  unguarded after a real network `await` in this VSTO host (which does not reliably
  resume continuations on the UI thread - the same class of bug documented throughout
  this file, e.g. sections 2.4/2.5/21.2/69). Both fixed with the same unconditional
  `Dispatcher.CheckAccess()`/synchronous `Dispatcher.Invoke` pattern already
  established by `SetBusy`/`AppendLine` in this file - `AddOnlineRows` and
  `CompleteOnlineFetch` respectively.
- **Re-entrancy**: `BtnFetchAndReload` was never disabled while its own download loop
  ran, so a double-click raced two `ExtractAndCatalog` calls against the same
  `versionFolder` and could double-close the dialog. Fixed with a `_fetchInProgress`
  guard (matching `AddinModule.RibReload_OnClick`'s existing `_reloadInProgress`
  pattern) plus disabling the button in `SetBusy`.
- **Closed-window race**: closing the dialog via the title-bar X mid-download let the
  in-flight loop finish and set `DialogResult`/call `Close()` on an already-closed
  `Window` - `InvalidOperationException`, escaping straight out of an `async void`
  handler to `AppDomain.UnhandledException` (the exact failure class sections 36/71
  already document at length). Fixed with an `_isClosed` flag (set in a new `OnClosed`
  override) plus wrapping `BtnFetchAndReload_Click`'s entire body in try/catch,
  matching its sibling `BtnReload_Click`'s existing shape in the same file.
- **Unvalidated server input reaching a recursive delete**: `ExtractAndCatalog` takes
  `folderName` from the parsed manifest (server-controlled on this new path) and does
  `Directory.Delete(Path.Combine(paths.VersionsPath, folderName), true)`. First
  validation attempt (`Path.GetFileName(folderName) != folderName`) missed a bare `"."`
  or `".."` with no separator (`Path.GetFileName` doesn't canonicalize a separator-free
  input) - either would delete the whole `AddinCore` install folder or the whole
  `Versions` folder. Caught by a scoped re-review of the fix wave, confirmed by direct
  fixture testing against the real compiled DLL, and closed with an explicit
  `folderName == "." || folderName == ".."` check alongside the existing one.
- **A per-task review calibrated a finding Minor that the final whole-branch review
  correctly overturned to load-bearing** - worth remembering the general lesson: the
  missing-outer-catch item above looked narrow in isolation (only `Dispatcher.Invoke`
  itself could realistically throw), but combined with the re-entrancy and
  closed-window gaps above, it was two ordinary user actions away from taking the
  add-in down, and the Online path can't be exercised at all until a server exists -
  so it would have shipped completely unnoticed. When a "residual exposure is narrow"
  Minor sits next to other findings touching the same code path, re-check whether they
  compound before accepting the narrow framing.

### 76.1 Follow-up cosmetic cleanup pass (commit `d85b6ec`)

After the feature shipped, went through the follow-up doc's "deferred minor" list and
applied the ones that were genuinely worth doing versus the ones that would just be
adding code for its own sake:

**Applied**: `BtnReload_Click`'s dead `"Online"` ternary arm simplified to plain
`"Offline"` (that button is hidden whenever Online mode is active, so the arm was
unreachable); `Mode_Checked` now clears `_onlineRows` when re-entering Online mode, so
a stale list from a previous check can't flash up before the next fetch;
`BtnFetchAndReload_Click`'s `ExtractAndCatalog` call now runs via `await Task.Run(...)`
since it's pure file I/O with no UI touch, avoiding a visible freeze if the
continuation happens to resume on the UI thread during a multi-MB extraction;
`LogFailure`'s per-row message reworded so it no longer says "Failed to fetch" for a
failure that actually happened during cataloging, after a successful fetch; the
fully-qualified `System.Collections.Generic.List<>` in `AddOnlineRows`'s signature
replaced with a proper `using`.

**Deliberately left alone**: consolidating the two independent SHA256 implementations
(`GLReloadSourcePicker.ComputeSha256`, file-based, Offline-only; `UpdateBootstrapper
.ExtractAndCatalog`'s own byte-array hashing) - different call shapes in different
classes, no real benefit to merging them. Unsubscribing `PropertyChanged` on
`_onlineRows.Clear()` - the rows don't root the window and nothing leaks, so this would
be handling a problem that doesn't exist.

### Status

Code-complete and build-verified (real MSBuild rebuilds throughout, including a full
`GLSense.Build.csproj` solution build). **Not live-tested** - no server implementation
exists yet ("under process" per the original request), so the entire Online flow has
only ever been exercised via PowerShell fixture scripts against compiled DLLs, never a
real Excel session. See the dedicated follow-up doc referenced above for exactly what
to verify once server integration resumes.

---

## 48. "Hide 0's" / "Unhide Rows" silently only ever affected the first matching cell in a large selection (ported to FinalWorkingCode - fixed in **both** codebases)

Reported directly against a real workbook: selecting `E6:E393` (a `HYD ZEROES` sheet with
~387 `GLSense_GetBalance` formula cells, several evaluating to 0) and clicking "Hide 0's"
did not hide the zero-balance rows across that selection the way the ribbon's own SuperTip
describes. Diagnosed by extracting the actual `.xlsx` (unzipping it directly and reading
`xl/worksheets/sheet3.xml`) rather than guessing - confirmed the formulas/cached values
were exactly what the feature is supposed to act on, which pointed the investigation at the
code path instead of the data.

**Root cause**: `CommonFunctions.GetBalanceTotalRange` (`Utilities\CommonFunctions.cs`)
builds its result by unioning matching formula cells **one at a time in a loop**:
`totalRange = totalRange == null ? cell : app.Union(totalRange, cell);`. `Application.Union`
never coalesces cells into a single contiguous block - even physically adjacent single-cell
unions remain separate `Areas`. Unioning ~387 individual cells this way produces a `Range`
with ~387 `Areas`, even though the source selection (`E7:E393`) is one unbroken column.

`RowVisibilityProcessor.cs`'s `GetFormulaAndValueArraysAsync` then did a **bulk read** -
`selection.Formula` / `selection.Value2` - on that multi-Area range. This is a well-known
Excel COM gotcha: `.Formula`/`.Value2` on a multi-Area `Range` silently returns only the
**first Area's** data, no error. So `FindHideRows` (the old array-based version) only ever
evaluated one single cell - whichever formula cell happened to be unioned first - not the
hundreds of rows actually selected. Every other consumer of `GetBalanceTotalRange`
(`DD_BL.cs`'s `Balance_Drilldown`, etc.) avoids this because they iterate `.Cells` one at a
time instead of doing a bulk `.Formula`/`.Value2` read - `RowVisibilityProcessor.cs` (and
its FinalWorkingCode twin, `AddinModule.cs`'s `RowProcessor`/`HideRowProcessor`/
`UnhideRowProcessor`) was the one place that took the fast/bulk path, and it's exactly the
one that silently breaks on a multi-Area result.

**Fix** (`RowVisibilityProcessor.cs` in AIPowered; the identical `RowProcessor` region in
FinalWorkingCode's `AddinModule.cs`): replaced the `GetFormulaAndValueArraysAsync`/
`CoerceTo2D`/array-based `FindHideRows(object[,], object[,], int)`/`ShouldHideRow` chain
with a single `FindHideRows(Excel.Range balanceRange)` that iterates
`balanceRange.Cells` directly - per-cell `.Formula`/`.Value2` reads have no multi-Area
restriction (Excel's `Cells` enumeration correctly walks every Area), and each cell already
knows its own `.Row`, so there's no need to reconstruct row numbers from an array offset
(the old `startRow + (r - rLo)` arithmetic, which was also subtly wrong for any selection
with gaps between matching cells). `HideRowProcessor`/`UnhideRowProcessor` both just call
`FindHideRows(selection)` now (where `selection` here is actually the `balanceRange` passed
down from `RowProcessor.ExecuteAsync`, not the user's raw selection). `IsGetBalanceFormula`/
`IsZero`/`ProcessHideRowsAsync`/`ProcessUnhideRowsByBatchesAsync` (the contiguous-run
batching + `RowHeight` toggle logic) are all unchanged.

**Status**: implemented in both codebases. Not independently build-verified in this pass -
no MSBuild/Visual Studio toolchain was available in this environment (confirmed via `where
msbuild`/searching under Program Files) - verified instead by careful manual review of the
edited region and a grep confirming no remaining references to the removed
`GetFormulaAndValueArraysAsync`/`CoerceTo2D`/`ShouldHideRow` helpers in either file. Not yet
rebuilt/tested by the user against the real repro (`HYD ZEROES!E6:E393`) - requires a full
Excel close/relaunch per the Deployment note below.

### 48.1 Follow-up, before the user even rebuilt: `FindHideRows` was using "ANY zero" semantics, should be "ALL zero"

User asked directly, ahead of testing 48's fix, what happens for a multi-column selection
like `E7:L393`: the intended behavior is per-row AND across every balance-formula column in
that row - e.g. for row 7, only hide it if E7 through L7 are **all** zero; if even one
column's balance formula is non-zero, the row must stay visible. 48's `FindHideRows`
(and, it turns out, the ORIGINAL pre-bug `ShouldHideRow` it replaced - this was never
correct, even before the multi-Area bug) added a row to `hideRows` the moment it found
**any** matching zero cell, via `return true` on first match - i.e. "any column zero" not
"every column zero". For a single-column selection (`E6:E393`) this distinction is
invisible (only one balance-formula column exists per row), which is exactly why it hadn't
surfaced yet - it only shows up once a selection spans multiple balance-formula columns.

Also addressed the user's separate, valid safety question about selecting a whole column
(e.g. `E:L`, 1,048,576 rows): not dangerous. `balanceRange` (built by
`GetBalanceTotalRange`) is already pre-filtered through Excel's native
`SpecialCells(xlCellTypeFormulas)` plus the `GLSense_GetBalance` substring match *before*
`RowVisibilityProcessor` ever sees it - so it only ever contains the actual formula cells
that exist (e.g. ~3,096 for an 8-column x 387-row block), never the full blank-row span of
a whole-column selection. `FindHideRows` iterating `balanceRange.Cells` is bounded by real
formula-cell count regardless of how large the raw selection was.

**Fix** (`RowVisibilityProcessor.cs` in AIPowered; the identical region in
FinalWorkingCode's `AddinModule.cs`): rewrote `FindHideRows` to group matching cells by row
first (`Dictionary<int, bool> rowHasNonZero`, sticky-true once any balance-formula cell in
that row is non-zero), then only adds a row to the hide list if its group's flag is still
`false` (no non-zero balance formula ever seen in that row). A column with no
`GLSense_GetBalance` formula at all in a given row simply never contributes an entry - it
doesn't force the row into either bucket, matching "only cells that are actually balance
formulas count" from the user's description. `IsGetBalanceFormula`/`IsZero` themselves are
unchanged; only the aggregation logic changed.

**Status**: implemented in both codebases, still not rebuilt/tested by the user (this
correction landed before the user's first live test of 48).

### 48.2 Second follow-up: "brief freeze before the animation starts" - eliminated the Union()-building step entirely

User reported the wait window looked hung for a few seconds before its progress messages
started animating - matches exactly what 48.1's still-in-place `GetBalanceTotalRange` call
would cause: that helper builds its result by calling `Application.Union()` **once per
matching cell** (`totalRange = totalRange == null ? cell : app.Union(totalRange, cell)`),
which for a selection like `E7:L393` (~3,000+ matching cells) means thousands of
sequential, un-yielded COM `Union` calls plus a `.Formula` read per cell - all running
synchronously on Excel's own UI/STA thread, entirely before `ScanZeroBalanceRowsAsync`
(48.1) or `ProcessHideRowsAsync` ever got a chance to yield back to the message pump. The
wait window itself lives on its own dedicated WPF dispatcher thread
(`WpfAppManager.InvokeOnWpfThread`), but Excel's main thread being pegged for that long
made the whole thing look frozen regardless.

**Fix** (`RowVisibilityProcessor.cs` in AIPowered; the identical `RowProcessor` region in
FinalWorkingCode's `AddinModule.cs`): stopped going through
`CommonFunctions.GetBalanceTotalRange`/`Application.Union` entirely for this feature.
`ScanZeroBalanceRowsAsync` now scans the user's `selection.Areas` directly - a local copy
of `CommonFunctions.GetFormulaCellsWithinArea`'s logic (`SpecialCells(xlCellTypeFormulas)`
+ `Application.Intersect`, per this file's own established per-file-duplication
convention) finds each Area's formula cells without ever building a Union chain. Each
matching cell now costs exactly one COM round trip pass (`.Formula`, then `.Value2`/`.Row`
only if it's a `GLSense_GetBalance` formula) instead of the old two-plus-a-Union. The scan
loop also now calls `MessageWaitWindowAsync` + `await Task.Yield()` every 200 cells
scanned, so the wait window shows real, continuously-updating progress ("Scanning balance
formulas… (N checked)") instead of staying static during the whole scan phase, and
`token.ThrowIfCancellationRequested()` is checked every cell too - the scan itself is now
cancellable mid-flight, which it never was before (the old `GetBalanceTotalRange`-based
path had no cancellation checks anywhere in its scan).

`RowProcessor.ExecuteAsync` now calls `ScanZeroBalanceRowsAsync` once (returning a
`BalanceScanResult { AnyBalanceFormulaFound, ZeroRows }` struct) and passes the already-
computed `ZeroRows` list straight into `ProcessRowsCoreAsync` - `HideRowProcessor`/
`UnhideRowProcessor` no longer each run their own separate scan (48.1's `FindHideRows` is
gone; its "all zero" grouping logic now lives inline in `ScanZeroBalanceRowsAsync`). This
also means `CommonFunctions.GetBalanceTotalRange`/`ExcelExternalRef.BuildExternalAddress`/
`BalancesRangeAsync` are no longer used by this feature at all (the utility method itself
is untouched and still used by every other drilldown that needs an actual merged `Range`
object back, e.g. `DD_BL.cs` - only this file stopped calling it).

**Status**: implemented in both codebases. **User-confirmed after rebuild: "Hide 0's" now
works correctly** - no freeze, correct all-columns-zero-in-row semantics (48/48.1/48.2 all
verified together in this one test). See 48.3 below for a follow-up issue found in the
same test pass on "Unhide Rows".

### 48.3 Unhide Rows re-checking zero-ness against whatever columns happen to be reselected - wrong criterion entirely

Found in the same live-test pass that confirmed 48.2's Hide fix. Repro: select `J10:K10`
(2 cells, row 10), click "Hide 0's" - row 10 hides correctly (both zero). Then select
`I9:J11` (a *different*, wider column range that still covers row 10) and click "Unhide
Rows" - **row 10 does not unhide**. Selecting `J9:K11` (matching the original J:K columns
exactly) does unhide it.

**Root cause**: `UnhideRowProcessor` reused `ScanZeroBalanceRowsAsync`'s Hide-style "every
GLSense_GetBalance cell in this row, within the CURRENTLY selected columns, must be zero"
criterion for Unhide too. Column `I` apparently has its own `GLSense_GetBalance` formula
for row 10 that's non-zero (unrelated to the original hide, which only ever looked at J
and K) - so re-running the all-zero check against the wider `I9:J11` selection dragged
column I's non-zero cell into the test and failed it, even though row 10 was never hidden
based on column I in the first place. Only reselecting the *exact* original columns (J:K)
happened to avoid pulling in that unrelated non-zero cell.

This was the wrong criterion for Unhide from the start - Unhide's job isn't "are the
currently-selected columns' balances still all zero," it's "was this row hidden by Hide
0's, and is it in my selection." Requiring an exact column-selection match to successfully
unhide a row is not something any user could reasonably be expected to get right.

**Fix** (`RowVisibilityProcessor.cs` in AIPowered; the identical `RowProcessor` region in
FinalWorkingCode's `AddinModule.cs`): `ScanZeroBalanceRowsAsync` renamed to
`ScanBalanceRowsAsync` and its return type changed from a flattened `ZeroRows` list to the
raw per-row aggregation, `BalanceScanResult { AnyBalanceFormulaFound, Dictionary<int,bool>
RowHasNonZero }` - one shared scan, two different downstream filters:
- `HideRowProcessor` filters `RowHasNonZero` for rows where the flag is `false` (every
  balance cell in that row, within the selected columns, is zero) - unchanged criterion
  from 48.1, just moved from inside the scan method to the Hide processor itself.
- `UnhideRowProcessor` no longer looks at the zero flag at all. It takes every row *key*
  present in `RowHasNonZero` (i.e. every row that has a `GLSense_GetBalance` formula
  anywhere in the current selection, regardless of columns or current value) as a
  candidate, then does one more per-row check: `sheet.Rows[row].RowHeight < 1.0` (the
  height `ProcessHideRowsAsync` set when it hid the row). Only rows that are BOTH a
  balance-formula candidate AND currently collapsed get restored. This is independent of
  which columns are selected and independent of today's live balance value - exactly
  "was this row hidden, and is it in my selection."

This extra per-candidate-row `RowHeight` read is bounded by the number of DISTINCT rows
with a matching formula (typically at most a few hundred, e.g. 387 for the `HYD ZEROES`
test sheet), not by raw selection size - same "stays cheap even for a whole-column
selection" guarantee as the rest of this feature.

**Status**: implemented in both codebases.

**Correction - real build caught what manual review missed**: the user's actual build of
FinalWorkingCode failed with `CS0051: Inconsistent accessibility` on all three
`ProcessRowsCoreAsync` declarations (`RowProcessor`/`HideRowProcessor`/
`UnhideRowProcessor`) - `BalanceScanResult` was declared `private`, but it's used as a
parameter type on `protected abstract`/`protected override` methods belonging to `public`
nested classes. Since `RowProcessor` is `public` and not `sealed`, the compiler must
assume it could be subclassed from outside this file/assembly, and an external override
of `ProcessRowsCoreAsync` would have no way to reference a `private` type in its own
signature - hence "less accessible than the method it belongs to." This exact same defect
existed in AIPowered's `RowVisibilityProcessor.cs` too (identical structure - `public
static class RowVisibilityProcessor` containing `public abstract class RowProcessor`
containing a `protected abstract` method, with the same `private readonly struct
BalanceScanResult`) - it just hadn't been caught yet because no real MSBuild/Visual
Studio toolchain was available in this environment to compile-check it; this is exactly
the class of mistake "verified by manual review only" cannot reliably catch.
Fixed by changing `BalanceScanResult` from `private readonly struct` to `public readonly
struct` in both files - matching the effective visibility already implied by
`RowProcessor` et al. being `public`. No other accessibility issues found by this build
(everything else in the touched region - `Excel.Worksheet`, `GLWaitWindow`,
`CancellationToken` - was already public/accessible and unchanged).
**Status: fixed in both codebases** (AIPowered's copy fixed proactively, same defect,
not yet independently confirmed by a real build there - still worth a real compile
before the next live test).

**Second compile error, same root cause (manual review missing what only a real build
catches)**: `CS0019: Operator '<' cannot be applied to operands of type 'object' and
'double'` on `rowRange.RowHeight < 1.0`. `Excel.Range.RowHeight` (classic Interop PIA) is
typed `object`, not `double` - it can return a special mixed-value sentinel when a Range
spans multiple rows with different heights, so the interop layer never types it as a
plain `double`. Since `sheet.Rows[row]` here always indexes exactly one whole row, a
direct cast is safe. Fixed by casting: `(double)rowRange.RowHeight < 1.0` in both
codebases. The existing `RowHeight = 0.1`/`RowHeight = standardHeight` assignments
elsewhere in this same region never needed a cast (assigning a `double` into an
`object`-typed property is implicit), which is why only the new comparison tripped this.

Not yet rebuilt/retested end-to-end by the user for the actual Unhide behavior fix itself
(48.3's logic change) - only the compile errors are resolved so far.

## 77. `Views\BaseWindow.cs` (mouse pointer disappearing after GLSense login)

- **Reported: mouse pointer becomes invisible over Excel after logging into GLSense,
  clicks still register** (customer report, originally against an older GLSense 10.5.1
  VB.NET build, then separately reported against FinalWorkingCode's `11.1.1` branch).
  Traced the 10.5.1 VB.NET source (`FormLogin.vb`) first: it hides its WebView2-hosted
  login control (`WebCtrl.Visible = False`) immediately on login success, then closes the
  whole login `Form` shortly after via `Me.Close()`, with no explicit release of Win32
  mouse capture anywhere in that teardown - if the Chromium renderer still held capture at
  that instant (e.g. the mouse hovering over the login page at the moment of the
  redirect), Windows can be left routing mouse messages to that now-destroyed window
  instead of whatever is really under the pointer, which reads exactly as "the pointer
  vanished but clicks still land."
  This codebase's `Views\GLLogin.xaml.cs`/`WebView2PopupWindow.xaml.cs`/
  `GLDrilldownCustomization.xaml.cs` have the identical shape - a WebView2 control hidden
  then the host window closed shortly after - and, like FinalWorkingCode's
  `Utilities\DpiAwareWindow.cs`, this codebase's `Views\BaseWindow.cs` already has a
  `RestoreOwnerFocusOnClosed` hooked to every window's `Closed` event that restores
  *keyboard* focus (`Owner.Activate()` / `ExcelWindowHelper.ActivateExcelMainWindow()`) -
  but nothing anywhere in this codebase ever releases *mouse capture* (confirmed via a
  full grep for `ReleaseCapture`/`GetCapture`/`ShowCursor`/`SetCursor` - zero hits outside
  vendored WebView2/MahApps/ControlzEx DLLs). Same gap, same fix as FinalWorkingCode - see
  that codebase's `CLAUDE.md` entry under `Utilities\DpiAwareWindow.cs` for the full
  write-up; this is the identical fix ported here.
  Fixed by adding `ReleaseCapture()` (P/Invoke, `user32.dll`) to the top of
  `RestoreOwnerFocusOnClosed` in `BaseWindow.cs`, right alongside the existing
  focus-restoration logic - every `BaseWindow`-derived window gets this for free on any
  close, not just the three that host WebView2. `ReleaseCapture()` is a documented no-op
  when nothing currently has capture, so this can't regress any window that isn't already
  hitting this bug.
  **Status: applied as a defensive fix on `11.1.2` only (per request) - not yet ported to
  AIPowered's `11.1.0`/`11.1.1`.** Not yet confirmed against a live repro on this codebase
  specifically, or against the affected customer's own diagnostic data (a VBA macro
  reading `GetCursorInfo`/`GetCapture` was provided separately to gather that evidence on
  the 10.5.1 build) - this closes the identical gap already found and fixed once for
  keyboard focus, applied to mouse capture by the same reasoning, but should be verified
  against a real repro once one is available. No build verification possible in this
  environment (see the FinalWorkingCode `DpiAwareWindow.cs` entry's note on the same
  pre-existing `AddinExpress.XL.2005`/`dotnet`-SDK toolchain limitation, which applies
  equally here).

## 78. `GLSense.Addin.Core\Models\BalanceDtoModel.cs` (segment-marker follow-ups to `8398ec3`)

- **Regression from `8398ec3` (tilde/hyphen positional-marker fix), identical in both
  codebases.** The Segment Values window writes NOTBETWEEN with `--` on **both** bounds
  (`SegmentSelectorViewModel.AddNotBetweenSelection`, joined as `--1000|--2000`). After
  `8398ec3`, `CreateRangeSegmentValue` stripped only the whole-expression prefix, so the
  right-hand bound went out as `"--2000"`. Fixed by also stripping a leading `--` from the
  right-hand bound, **only** when the range is NOTBETWEEN. See FinalWorkingCode's
  `CLAUDE.md` entry under `Models\BalanceDtoModel.cs` for the full write-up; this is the
  identical fix ported here.
  **Status: applied on `11.1.2` only (per request). Build-verified (`GLSense.sln` under
  `AIPowered\GLSense`, full solution, Debug,
  `/p:SignAssembly=false` for this local verification build only).** Behavior verified on
  FinalWorkingCode's compiled copy (byte-identical method body). Not yet verified against
  a live server drilldown.

- **Trailing `~` now forces `summaryEnabled = false` (IN / NOTIN).** User-confirmed
  meaning: a trailing `~` is a summary account converted to non-summary. C# previously
  ignored it and used the DB summary flag. Identical fix to FinalWorkingCode's (see its
  `CLAUDE.md` entry under `Models\BalanceDtoModel.cs`): `convertedToNonSummary` captured in
  `CreateSingleSegmentValue` and passed to `CreateComparisonSegmentValue`.
  **Status: build-verified (`/p:SignAssembly=false` local build) and behavior-verified via
  reflection on `GLSense.Build\bin\Debug\GLSense.Addin.Core.dll` (same results as
  FinalWorkingCode). Not yet verified against a live server drilldown.**

## 79. `GLSense.Addin.Core\Helpers\ApiHelper.cs` (`CleanResponse` corrupted string data containing "null")

- **Identical bug and identical fix to FinalWorkingCode's** (see its `CLAUDE.md` entry under
  `Helpers\APIHelper.cs`): the blanket `response.Replace("null", "")` also ran inside JSON
  string values, so `"annulled"` became `"aned"`. Replaced with `RemoveNullLiterals`, which
  removes `null` only outside string values. Behavior for real JSON nulls is unchanged.
  **Status: applied on `11.1.2` only (per request). Build-verified (`GLSense.sln` under
  `AIPowered\GLSense`, full solution, Debug, `/p:SignAssembly=false` for this local
  verification build only).** Reflection on the compiled DLL isn't possible outside Excel
  (`ApiHelper`'s static constructor needs `ServiceLocator.Initialize`), so the exact
  `RemoveNullLiterals` + `CleanResponse` source text was compiled standalone and run against
  the same 8 cases as FinalWorkingCode: 8/8 pass. Not yet verified against a live server response.

## 80. `GLSense.Addin.Core\Drilldowns\DDDatatoWorksheet.cs` (honor `enabledFlag` in locally saved drilldown metadata)

- **Columns disabled in the drilldown customization were still written to the drilldown
  table.** With "Overwrite drilldown metadata with locally saved" on, `ResolveMetadataSource`
  uses the metadata saved via `GLDrilldownCustomization`'s "Save Locally" (see section 52's
  store), but nothing read its `enabledFlag`. And since records are keyed by `displayName`,
  `IncludeMissingRecordKeys` would have re-added a column even if its metadata entry were
  dropped.
  Fixed: new `FilterDisabledLocalColumns` drops entries whose `enabledFlag` is present and not
  `Y` (case-insensitive). A missing or empty flag still shows the column. The dropped entries'
  `displayName`/`columnName` go into `_disabledLocalColumns` (cleared at the start of each
  `ExtractMetadata`), which `IncludeMissingRecordKeys` skips. A name that an enabled entry
  also uses is never added to that set. Scope, user-confirmed: **local metadata only**;
  server metadata is unchanged. Non-metadata record keys (`DRILL_DOWN1-3`) and keys that
  appear only in some records still come through exactly as before.
  **Status: fixed in AIPowered on `11.1.2`, and in FinalWorkingCode on `11.1.0`, `11.1.1`
  and `11.1.2`.** Build-verified (`GLSense.Addin.Core.csproj`, Debug,
  `/p:SignAssembly=false` for this local build only). Behavior verified by a reflection
  harness on both compiled DLLs, using a real BALANCE response (15 metadata columns, 110
  records; same `CleanResponse` the add-in applies):
  - All `Y`: same 18 columns as the old path.
  - `N`/`n` flags dropped, while empty, missing and `y` are kept (16 columns).
  - Records with uneven keys, plus a disabled column: the union still works.
  - All `N`: only the hidden `DRILL_DOWN1-3` columns are written.
  - Every case keeps display/actual lockstep, and every cell sits under its own header.
  Not yet verified in a live Excel drilldown.

## 81. Mouse-pointer-missing-after-login: diagnostic logging (follow-up to section 77)

- Ported the VB.NET build's diagnostic commit (`69ca2ab`, `FormLogin.vb`) so a customer's
  log shows **which** of section 77's two mechanisms they hit, without Debug mode on.
  All lines below use `LogInfo`, which isn't gated by the ribbon Debug toggle:
  - `BaseWindow.RestoreOwnerFocusOnClosed`: logs only when something is wrong, so normal
    closes stay quiet:
    - `GetCapture()` before `ReleaseCapture()`, logging the capturing hWnd and `IsWindow`
      if anything held capture.
    - Whether the `ShowCursor(true)` loop had to restore a negative counter (the WebView2
      152.x regression).
  - `GLLogin`: the WebView2 `BrowserVersion` (was `LogDebug`). Also "login window opened"
    (`GLLogin_Loaded`), "login success detected, hiding WebView2 control"
    (`WebView_NavigationCompleted`) and "closing login window" (`SuccessCube`).
  - `GLDrilldownCustomization`: the WebView2 `BrowserVersion` (was `LogDebug`).
  **Status: AIPowered `11.1.2`; FinalWorkingCode `11.1.0`, `11.1.1` and `11.1.2`.**
  Build-verified. Logging only, so there's no behavior change.

## 82. Multi-ledger FSG templates: period UDFs, Periods Discoverer and period windows (OISR-22700)

- **Reported: the template of an FSG report scheduled with several ledgers kept showing
  "Click Refresh..." after Sheet Refresh.** The template carries the ledgers as one `;`-joined
  Ledger value (e.g. `Vision Operations (USA);Vision Brazil SL (USD)`). The period UDFs looked
  that whole string up as one ledger, failed, and returned the error sentinel. Every
  `GLSense_GetBalance` taking its Period from those cells then built a cache key that never
  matched the balances the server returned (keyed by the real period), so it showed "Click
  Refresh...". `GLSense_GetBalance` itself needed no change: the server already handles the
  multi-ledger string.
- **Rule:** split on `;` and check the ledgers in order. Use the first ledger whose cached
  periods (local DB, per cube + ledger) contain the requested period; later ledgers are only
  checked when an earlier one has no period data or lacks the period. If none has it, use the
  first ledger that had data, so "period not found" behaves as for a single ledger. A value
  without `;` is unchanged.
- **`Udf\UdfDispatcher.cs`**: new `PModel(string, Func<PeriodModel, bool> periodMatch)`; all 8
  period handlers pass their own match (period name; year + number for ByYear; date
  containment for ByDate, whose date parsing now runs before the period load). The unused
  `GetPeriods` helper was removed.
- **`Utilities\PeriodsDiscoverer.cs`**: same overload, matching the active cell's period name.
- **Period windows** (`GLGetPeriod`, `GLGetPeriodByDate`, `GLGetPeriodByYear`,
  `GLGetPeriodDetails`, `GLGetPeriodStartEnd`): new `CommonFunctions.ResolveMultiLedger`
  picks the ledger by the same rule (then the first ledger that exists in the cube), and each
  `ValidateLedgerFromFormula` writes it back into `funcValues` for the ViewModel's
  `ApplyFormulaParams`. `GLGetPeriodByDate` also replaces `funcArgs[1]`, since its ViewModel
  would otherwise re-read a `$C$7`-style reference and reject the multi-ledger value.
  **Status: ported from FinalWorkingCode `11.1.1` (user-verified in Excel there) to AIPowered
  `11.1.2`; build-verified only (built with `SignAssembly=false`, since the
  `GLSense.Contracts.pfx` key can't be imported in this environment).**

## Deployment note (important when a fix "doesn't seem to work")

`GLSense.Addin.Core` loads into a separate, shadow-copied AppDomain
(`GLSense.Loader.Core\AddinDomainLoader.cs`) from a **timestamp-keyed deployment
folder** under `GLSense\bin\{Config}\AddinCore\Versions\v{version}_{releaseDateSafe}\`
(lowercase `v` - see section 75; colocated with `GLSense.dll` itself since section 45 -
NOT under
`%LOCALAPPDATA%\ORBIT\Excel_Logs\GLSense_Logs_New\` any more), populated at runtime by
`UpdateBootstrapper` extracting whatever zip+manifest.json it finds in
`GLSense\bin\{Config}\AddinCore\Manifest\` (see section 45 for how that folder gets
populated at build time, and section 40 for the extraction mechanism itself). Saving a
`.xaml`/`.cs` file does **not** update the deployed copy - only an actual Rebuild does,
and per section 45's accepted trade-off, rebuilding `GLSense.Addin.Core` alone isn't
enough either - `GLSense` (or `GLSense.Build`) must also rebuild so its post-build can
copy the fresh manifest+zip into place. And because the AppDomain is created once when
Excel starts, **a running Excel session won't pick up a fresh build either** - Excel
itself must be fully closed and relaunched after rebuilding (or use the Reload button,
which re-runs `UpdateBootstrapper`). When a fix appears not to have taken effect, rule
this out before re-investigating the code.

## 83. Online Reload wired to the real ORBIT server endpoints (OISR-22460 / OISR-22759)

Section 76 shipped Online mode against placeholder URLs. The server now exists
(orbitbootapp `GLSenseAddinController`, PR #1042 + layout fix PR #1044, merge `efc81d0`
on `development`), so `GLReloadSourcePicker.xaml.cs` now calls:

| Call | URL (relative to `LoginUrl`, which already ends at `/reporting`) |
|---|---|
| Release index | `GET /rest/secure/glsense-addin/manifests` |
| One release's manifest | `GET /rest/secure/glsense-addin/versions/{folderName}/manifest` |
| One release's zip | `GET /rest/secure/glsense-addin/versions/{folderName}/zip` |

Same `Authorization: Bearer <LoginToken>` as the finance calls. The zip is now fetched
by `folderName`, not `fileName`. A row whose index entry has no `folderName` is skipped
with a logged failure, since the server can't serve it.

**Server layout.** The server reads from
`ORBIT_HOME\download-artifacts\addons\glsense\updates\`:
- `glsenseManifests.json`: the index, a JSON array with the same 8-field schema as the local `manifest.json`.
- `{folderName}\manifest.json`: the release's own manifest.
- `{folderName}\{fileName}`: the release zip.

There is **no** `Contents\` folder. OISR-22759's description and the first PR still
show it, but PR #1044 removed it. To publish a release, copy the folder from
`post_build.cmd`'s output (its `manifest.json` and zip) into `updates\` and add its
entry to `glsenseManifests.json`. The server never checks the checksum. The client
already does this in `ExtractAndCatalog`.

`GetCheckedAsync` turns a 401 into "session expired, log in again" and a 404 into "not
listed in glsenseManifests.json, or the file is missing". Other status codes are
reported with their number. The fetch client's timeout is raised from 100s to 5 min
for larger zips.

- **Status**: implemented and build-verified (`GLSense.csproj`, Debug). **Not yet
  live-tested** against a real ORBIT server. Work through section 2 of
  `docs/superpowers/plans/2026-09-18-online-reload-multiversion-followup.md`.

## 84. Ribbon Ledger box blank after picking a cube (Office 16.0.20527.20088): two real fixes, display issue unresolved

**Symptom:** after Login → pick a cube → OK without clicking a ledger, the ribbon's
Ledger box (`Ribledger`) shows blank, though the first ledger is selected internally.
FinalWorkingCode 11.1.1 and 11.1.2 show the same thing on this machine, and 11.1.1
used to work.

**Proven with a host-side `Ribledger.PropertyChanging` trace and UI Automation:**
- Excel asks Add-in Express for the text and gets `'GASB34 Secondary Ledger'`, but
  doesn't draw it.
- Excel never loads the item list until someone opens the dropdown. The text only ever
  appeared after the dropdown had been opened in that session, and even then not always.

**Tried and ruled out (all reverted):**
- enabling the box before filling it;
- running every ribbon call on Excel's main thread;
- refreshing the box by its real RibbonX id;
- a delayed re-send, and a full-ribbon refresh;
- hiding and re-showing the box;
- `Ribledger`/`RibSegS` as `ADXRibbonDropDown` instead of combo boxes (same blank);
- a fresh `Excel15.xlb` (the old one is `Excel15.xlb.bak` in `%APPDATA%\Microsoft\Excel`).

The `ItemID`s of the combo items are empty. That rules out item-id matching: the box
displayed in one run with the ids still empty.

**Cause:** an Office bug, most likely introduced by the update to 16.0.20527.20088
(Current Channel) installed 21-Oct-2026. Reproduced without Add-in Express (see 84.3).
Add-in Express couldn't reproduce it on 16.0.20430.20182, an older build.

**Committed `c827497`, two real fixes found along the way:**
- `RibbonController.Invalidate` passed the field name (`"Ribledger"`) to
  `IRibbonUI.InvalidateControl`, so every per-control refresh did nothing. It now
  resolves the name to the control's RibbonX `Id` first. Section 3's "InvalidateControl"
  entries never actually took effect.
- `AddinEntry.Logout` resumed on a ThreadPool (MTA) thread after its API `await` and
  updated ribbon controls from there. Those updates now run on Excel's main thread via
  `WpfAppManager.InvokeOnWpfThread`. Logout cleared the ledger correctly in the runs
  checked afterwards.

**Useful for next time:** UI Automation's Value for a ribbon combo can differ from what
is drawn (in one run it read the right ledger while the box looked blank), so always
confirm by eye. Section 3's `[RibbonDiagnostic]` dump (click Debug) shows only the Add-in
Express control's state, not what Excel displays.

**84.1 Workaround implemented and verified (AIPowered 11.1.2, committed `3d246f9`):**
`Helpers\RibbonComboPrimer.cs` opens and closes the ribbon Ledger box once per Excel
window, through UI Automation on a worker thread. It's called from
`AddinEntry.PrimeLedgerComboIfNeeded()` right after the Cube dialog closes. Afterwards it
re-applies the selected ledger (clear, set, then `Invalidate("Ribledger")`) on Excel's
main thread. Only Ledger is primed. Verified: the first cube shows its ledger after one
dropdown flash, and later cubes show theirs with no flash. Priming at ribbon load was
rejected: Excel is on the Home tab then, where UI Automation can't see GLSense's
controls. Full write-up: `docs\office-ribbon-combobox-display-bug.md`. Remove the
workaround once Microsoft ships a fixed Office build.

**84.2 FinalWorkingCode port (OISR-22762):** the same workaround is in FinalWorkingCode (`Helpers\RibbonComboPrimer.cs`, `AddinModule.PrimeLedgerComboIfNeeded` called from `RibGetCube_OnClick`, `RibbonStateHelper.InvalidateControl`). Committed on `11.1.1` (`956915b`) and `11.1.2` (`851ce15`). 11.1.1 released as the signed 27OCT2026 MSI (orbitbootapp `development` `c35211b143`, `release/ORBIT11.1.1` `adf40f1d0c`); ticket moved to QA Review. The ticket mentions 11.1.1 only - AIPowered 11.1.2 is still in development, so keep it out of the ticket.

**84.3 Add-in Express's reply, and a repro without Add-in Express (27-Oct-2026):**
- Andrei Smolin (Add-in Express) couldn't reproduce it on Excel Version 2609, build
  16.0.20430.20182. He said it's an Office issue that Add-in Express can't fix, and
  suggested a Microsoft support case using a plain VSTO add-in.
- Built that add-in in `D:\SQLLite_Test\RibbonComboRepro` (outside this repo). It's made
  from Visual Studio 2022's own VSTO templates and uses only `RibbonComboBox.Items`,
  `.Text` and `.Enabled`. It signs with a self-signed certificate, "CN=RibbonComboRepro
  Test", in `CurrentUser\My`, and its build registers it in HKCU. Run
  `MSBuild /t:Clean` on the project to unregister it.
- Tested on 16.0.20527.20088 with GLSense turned off: it reproduces the same behavior.
  Text set from code isn't drawn, though `RibbonComboBox.Text` returns it and an edit
  box and label set at the same moment show it. A second set before the dropdown has
  been opened is also not drawn. After the dropdown has been opened once, every set
  displays until Excel restarts.
- Prepared for the Microsoft case:
  - `D:\SQLLite_Test\RibbonComboRepro_ForMicrosoft.zip`: source, README and a sample log.
  - `D:\SQLLite_Test\RibbonComboRepro_CaseText.txt`: the case text and the reply to Andrei.
- Keep the priming workaround (84.1/84.2) until Microsoft ships a fixed build. Then
  remove `RibbonComboPrimer` and its callers in both codebases.

## 85. Segment box not cleared after changing the Ledger (OISR-22789)

Picking a segment in the ribbon (e.g. Account), then changing the Ledger, left the old segment
showing in the Segment box. `AddinEntry.UpdateRibbonAndSelectionForLedger` (run by
`LedgerChanged`) cleared and reloaded `RibSegS`'s items but never cleared its text, and it
deliberately kept `AppState.DefaultSegment`/`SegmentPickedIndex`. A segment picked for the
previous ledger may not exist in the new ledger's chart of accounts, so Discover could act on a
stale segment name and index.

**Fix**: `UpdateRibbonAndSelectionForLedger` now also calls `SetComboText("RibSegS", "")` and
resets `DefaultSegment = ""` and `SegmentPickedIndex = -1`, matching FinalWorkingCode's
`UpdateRibbonUI` (where only the text clear was missing, fixed in the same ticket).
`LedgerChanged`'s doc comment, which said these fields were deliberately left alone, is updated.

**Status**: fixed in AIPowered on `11.1.3` only (FinalWorkingCode on `11.1.1`, `11.1.2`,
`11.1.3`). Build-verified.

## 86. Account Type / Segment DFF showed "#Empty Response" (OISR-22785)

`GLSense_GetAccountType` and `GLSense_GetSegmentDFF` both parse the server reply through
`UdfDispatcher.ParseSegmentsApiResponse`, which returned the literal text `#Empty Response` when
the server had no value (e.g. an account with no account type). It now returns an empty string,
so the cell shows blank, matching FinalWorkingCode. Nothing else checked for that text; the blank
result is cached like any other value.

**Status**: fixed in AIPowered on `11.1.3` only (FinalWorkingCode on `11.1.1`, `11.1.2`,
`11.1.3`). Build-verified.

## 87. Journal drilldown for PJTD (`DD_JL.cs` / `DDDatatoWorksheet.cs`, OISR-22795)

Same change as FinalWorkingCode: `GetDrilldownType` maps `PROJECT_TO_DATE_NET` / `PJTD_NET` (with
or without underscores or spaces, any case) to `PJTD`; `GetSearchTerms` maps `PJTD` to
`DRILL_DOWN4`/`DRILLDOWN4`; `IsInternalHeader` hides `DRILL_DOWN4`/`DRILLDOWN4`; the "Invalid
selection" message lists `PROJECT_TO_DATE_NET`. The server returns these for PJTD since
orbitbootapp PR #798 (parent OISR-19531).

**Status**: fixed in AIPowered on `11.1.3` only (FinalWorkingCode on `11.1.1`, `11.1.2`,
`11.1.3`). Build-verified.

## 88. Local customization ignored a calculation column's display sequence (`DDDatatoWorksheet.cs`, OISR-22802)

Same change as FinalWorkingCode: `TryGetLocalMetadata` now passes the locally saved metadata
through new `SortByDisplaySequence` (stable sort on `displaySequence`; missing/non-numeric last).
The saved `drilldown-metadata` response lists personalized calc columns after every other column,
so a locally saved calc column always landed last. Server metadata path unchanged.

**Status**: fixed in AIPowered on `11.1.3` only (FinalWorkingCode on `11.1.1`, `11.1.2`,
`11.1.3`). Build-verified.

## 89. Confirm before Save overwrites the workbook's local customization (`GLDrilldownCustomization.xaml.cs`, OISR-22815)

Same change as FinalWorkingCode: `BtnSaveLocally_ClickCore` now checks
`DrilldownMetadataXmlStore.GetSavedTypeSummaries` (any type with at least one column saved) before
fetching and saving the cube's drilldown metadata, and if a local customization already exists asks
via `AppOverlayControl.ShowConfirmAsync`. Anything other than Yes returns without calling the API or
touching the store. `webView` is hidden while the confirm is shown (WebView2 airspace). A first save
is unchanged. Issue 1 of the ticket and OISR-22650 are proposed as a separate enhancement.

**Status**: fixed in AIPowered on `11.1.3` only (FinalWorkingCode on `11.1.2`, `11.1.3`). Build-verified.

## 90. Broadcast button on the Logon ribbon group (`AddinModule.cs` / `RibbonControlIds.cs` / `AddinEntry.cs`, OISR-22777)

Broadcast messages were only shown once, by `GLLogin.SuccessCube` right before the login window
closed. Added `RibBroadcast` ("Broadcast", ScreenTip "Broadcast Messages", SuperTip "Click to view
the latest broadcast messages") after Logout, using `broadcastmessage.png` at `ImageList_32X32`
index 35 (appended to the ImageStream blob in `AddinModule.resx`; the existing 35 images verified
pixel-identical). The host's `RibBroadcast_OnClick` calls `ExecuteAction("ShowBroadcast")`, which
falls through to `AddinEntry.OnRibbonAction`; `ShowBroadcastMessages()` reuses
`GLLogin.BroadcastMessageFromApi` (now `internal`) and shows the result via
`CommonFunctions.GLSenseMessage`, or "No broadcast messages available.". `RibBroadcast` is in
`CommonDisabledControls` (logged out) and `PartialLoginEnabledControls` / `LoggedInEnabledControls`;
`Enabled = false` in the designer.

**Status**: fixed in AIPowered on `11.1.3` only (FinalWorkingCode on `11.1.2`, `11.1.3`). Build-verified.

## 91. `AddinModule.cs` / `AddinEntry.cs`: XLEdge -> GLSense login/logout sync failed silently (GetGLCubeInformation / LogoutSession missing - ported from FinalWorkingCode)

XLEdge (11.1.2, and the XLEdge AIPowered twin) tells GLSense about its own logins and logouts by calling, late-bound
through `COMAddIns("GLSense.AddinModule").Object`, `GetGLCubeInformation(token, url, userName)` and `LogoutSession()`.
FinalWorkingCode has both on its `AddinModule`; this codebase had neither, so `InvokeMember` failed with
DISP_E_UNKNOWNNAME, XLEdge logged it and carried on, and GLSense never followed an XLEdge login or logout. (The other
direction - GLSense calling XLEdge's `InvokedFromGLSense` / `LogoffFromAddin` - was already in place.)

**Fix**: the shell's `AddinModule` gets the two public methods; each only forwards to the core through the existing
`OnRibbonAction` dispatch (no contract change, so an older core loaded from Release History just logs an unknown action):
- `GetGLCubeInformation` -> `OnRibbonAction("LoginFromXLEdge", new object[] { token, url, userName })`. The arguments go
  as one `object[]` so `OnRibbonAction`'s entry log (`parameter='...'`) prints `System.Object[]`, never the token.
- `LogoutSession` -> `OnRibbonAction("LogoutFromXLEdge", null)`.

In `AddinEntry`:
- `LoginFromXLEdge` is FinalWorkingCode's `GetGLCubeInformation` on this codebase's types: blank token/URL -> ignored;
  `LoginToken` / `LoginUrl` set; POST `{LoginUrl}/rest/secure/finance/finance-cubes`; cubes into `CubeCache.AllCubes`
  (sorted by name) and `CubeDataRepository.InsertCubeDataAsync()`; `LoginUserName`; ribbon `PartialLoggedIn` (the user
  picks a cube next, as after GLSense's own login). Two deliberate differences from FinalWorkingCode:
  - it is fire-and-forget like `Logout` (awaited inside, not `Task.Wait`ed with a 30-minute limit inside XLEdge's COM
    call - Excel stays responsive and XLEdge's call returns at once);
  - no cubes / an empty or unparseable response leaves GLSense `LoggedOut` (FinalWorkingCode applied `NoCubes`, a state
    this codebase does not have, which disabled even Login).
  - its ribbon calls after the awaits (`PartialLoggedIn`, or the logged-out reset) go through
    `WpfAppManager.InvokeOnWpfThread`: an await resumes on a ThreadPool thread in this host, and Add-in Express ribbon
    controls may only be touched on Excel's main thread (as `Logout` since OISR-22460; `ResetLoginState` keeps that marshalling).
- `LogoutFromXLEdge` is FinalWorkingCode's `LogoutSession` -> `LoggOff()`: the reset part of `Logout()` only, now
  shared as `ResetLoginState()` (`AppState.Reset()`, RibGetCube label, Ribledger/RibSegS combos, `LoggedOut`). No call
  back to XLEdge, no `applogout` (XLEdge already ended the server session), no message box.

Two races the sync opens, both guarded:
- **Logout ping-pong.** GLSense's own `Logout()` calls XLEdge's `LogoffFromAddin`; XLEdge's logoff then calls
  `LogoutSession` back - possibly re-entrantly, before `Logout()` has built its `applogout` URL (XLEdge has no pane, its
  wait window failed to show). A reset there would clear `LoginUrl`/`LoginToken` under `Logout()` (a bare
  `/web/secure/applogout`, or a retry with an empty bearer - `ApiHelper` re-reads the token per attempt). So
  `_ownLogoutRunning` (set for the whole of `Logout()`) makes `LogoutFromXLEdge` leave the state alone; `Logout()` resets
  at its end as before - one message box, from `Logout()`. (FinalWorkingCode captured `loginUrlAtLogout` for the same
  reason.)
- **Logout during the cube call.** XLEdge logs in, then out while `finance-cubes` is still running: the reset happens
  first, then the late answer would set `PartialLoggedIn` with no session. `LoginFromXLEdge` drops an answer whose
  `LoginToken` is no longer the one it was given.

Not yet tested in Excel with XLEdge loaded (compile-verified only: Debug + Release, no new warnings).

## 92. Full Journal Entry drilldown from the Journals sheet (OISR-22823, parent OISR-19286)

The server now returns two extra journal-drilldown columns: `VIEW_FULL_JOURNAL_ENTRY` (shown)
and `FJE_DD_PARAMETERS` (`ledgerId~~headerId`, to be hidden). Clicking a full-journal link
returns every line of that journal header.

- `DDDatatoWorksheet.cs`: on JL / BL_JL sheets, `ApplyFullJournalEntryHyperlinks` adds a
  hyperlink to each non-empty `VIEW_FULL_JOURNAL_ENTRY` cell, matched on display or actual
  name, with ScreenTip `"View Full Journal Entry"` (`FullJournalEntryScreenTip`).
  `FJE_DD_PARAMETERS` is added to `IsInternalHeader`, so the column is hidden.
- Host `GLSense\AddinModule.cs`: `SheetFollowHyperlink` recognises that ScreenTip **before** the
  journal-attachment fallback, which treats any other link as a header id and would throw on
  this text. It sends the cell's external address via `OnRibbonAction("RunFullJournalEntry", …)`.
  The ScreenTip string is duplicated host-side, because the host never references Addin.Core.
- `AddinEntry.cs`: the `RunFullJournalEntry` case runs `RunFullJournalEntryDrilldown`.
- New `Drilldowns\DD_FJE.cs` (`DrilldownFje`), modelled on `DD_SL.cs`:
  - Finds `FJE_DD_PARAMETERS` in header row 5, then row 4, and reads it on the clicked row.
  - Parses `ledgerId~~headerId`; both must be whole numbers, otherwise it shows an error.
  - Sends `POST {LoginUrl}/rest/secure/finance/journal-entry-drilldown?cubeId=…`, with **only**
    `cubeId` (user decision) and body
    `{"journalEntries":[{"ledgerId":n,"headerId":n}],"metadata":[…]}`. `metadata` is the JOURNAL
    metadata saved locally for the cube when "Overwrite drilldown metadata with locally saved" is
    on, otherwise `[]`.
  - The result follows the subledger protocol (user decision): ddType `SL`, sheet
    `{sheet}_SL_{cell}`, consolidated object `…*SL*{title}`.
  - Title `"{link text} ({FJE_DD_PARAMETERS})"`, e.g. `View Full Journal Entry (1~~4396146)`,
    goes on the progress window and on A3 of the new sheet (A3 = 5th consolidated part).
  - One click is one journal entry, so `journalEntries` always has one element.
- The SL result sheet gets no full-journal links, since links are added on JL / BL_JL only.

**Status**: AIPowered `11.1.3` only (user decision; not released yet, so the host change needs no
delivery handling). Build-verified unsigned (`GLSense.Addin.Core`, `GLSense`: 0 errors, 0
warnings). Reflection on the compiled DLL confirmed the parameter parsing and the exact request
JSON. Not yet tested in Excel against a server that returns the new columns.

### 92.1 Correction: the result is its own "Full Journal Entry" sheet, not a subledger sheet

The first version misread the design. The result is the whole journal entry (all lines of that
header), i.e. journal data at a finer level, not subledger data. Changed:
- New `DrilldownType.JE` ("Full Journal Entry"), local metadata key `JOURNAL`. Tab color
  `(255, 230, 128)`, a deeper shade of the journals yellow `(255, 255, 192)`.
- `DD_FJE.cs` writes ddType `JE`: sheet `{sheet}_JE_{cell}`, A1 `Full Journal Entry`, A3 the
  `FJE_DD_PARAMETERS` value (e.g. `1~~4396146`), consolidated object `…*JE*{params}`. The progress
  window title is `Full Journal Entry`.
- `DDDatatoWorksheet.IsJournalOrSubledger` includes `JE`, so the sheet gets subledger link styling
  and attachment links. Full-journal links are not added on a `JE` sheet itself.
- Host `IsJournalsDrilldown` also returns true for A1 `FULL JOURNAL ENTRY`, or a name/marker with
  `_JE_` and no `_SL_`. That enables `RibSubledgerDD` on the sheet and makes a double-click there
  resolve to a subledger drilldown. A1 is the reliable check: `SanitizeSheetName` cuts names at
  29 chars, which can drop `_JE_`.
- A submitted (background) FJE job comes back with ddType `JE` from the description and is
  written the same way.

**Status**: AIPowered `11.1.3`. Build-verified unsigned (Debug, 0 errors, 0 warnings). Not yet
tested in Excel.

## 93. `ViewModels\GLSubmittedJobsViewModel.cs` / `Views\GLSegmentDiscovery.xaml.cs` / `Views\GLLOVs.xaml.cs` / `Drilldowns\DDDatatoWorksheet.cs` (Cancel did not stop the work, OISR-22828)

- **Reported:** cancelling a Download outputs job on the Process screen left Excel hanging. The
  log showed that Cancel only hid the busy overlay: the `drilldown-data` request carried on, its
  response arrived after the user had moved on, and the sheet was then written with no progress
  window. Writing a large sheet took over a minute.
- **Root cause:** `GLSubmittedJobsViewModel.ShowBusyAsync` gave the overlay a no-op cancel action
  (`await Task.CompletedTask`). Every request used its own private `CancellationTokenSource`
  (300 s or 3600 s), which the Cancel button never reached. Log and snapshot downloads used an
  HttpClient with no token and no timeout.
- **Fix (Process screen):**
  - `ShowBusyAsync` now creates `_busyCts` and the overlay Cancel cancels it.
  - `BusyToken` is linked into the jobs-list call (300 s) and the drilldown-data call (3600 s).
    It is also passed to the file downloads (`GetAsync`, `CopyToAsync`); a partly written file is
    deleted.
  - The job loops check it, and it is checked again after the response, before any sheet is
    written.
  - A user cancel shows "<Task> task cancelled." (Loading jobs / Download logs / Download
    outputs). A real timeout keeps the old messages.
  - `catch (OperationCanceledException) when (UserCancelled) { throw; }` sits ahead of the
    existing generic catches, so a user cancel isn't logged as an error or turned into
    "Error downloading ...".
- **Same bug, fixed in the same change (audit of every Cancel in the add-in):**
  - **Segment Discovery Insert:** the overlay had no cancel action, so the write loop ignored
    Cancel. The loops now stop at the next dispatcher pump or yield, and the user sees
    "Insert cancelled. N of M value(s) were written." Cells already written, and rows/columns
    already inserted in Insert mode, stay.
  - **LOVs Copy LOV:** the cancel token was never checked, so the validation list and comment
    were still applied and "LOV copied successfully" was shown. It is now checked after the LOV
    sheet is prepared and after the name clean-up, before the target range is touched. The
    existing "Operation cancelled by user." message is shown.
  - **`DDDatatoWorksheet`:** each stage swallows `OperationCanceledException`, so a cancel
    mid-write left a half-built sheet. `PrepareWorksheet` now records a sheet it adds itself
    (`_createdSheet`). On cancel, the `finally` block deletes it before `DisplayAlerts` is
    restored, and sets `WasCancelled` for the caller. A reused existing sheet can't be
    restored: it was already cleared, as before.
- **Audit result, not changed:** every `GLWaitWindow` operation already passes its token
  through. Remaining lower-impact gaps were left for separate tickets: Balance Configurator
  reload (`CancellationToken.None`), the AIPowered cube commit before `LoadCubeLedgers`, the
  "Loading periods" fetch, single-sheet Reset, and the login post-steps.
- **Status:** 11.1.3 only (FinalWorkingCode and AIPowered), per developer. Build-verified.
  Not yet tested in Excel.

## 94. `ViewModels\GLSubmittedJobsViewModel.cs` / `Drilldowns\DDDatatoWorksheet.cs` (Process screen: Excel froze downloading a huge output, OISR-22830)

- **Reported:** Download outputs for process 2348724 (an SL drilldown over 5,681 journal lines)
  froze Excel and the overlay timer stopped. The log shows the `drilldown-data` body took 90 s
  (643,673,049 characters, ~1.3 GB as a .NET string; the server file is 647 MB). Nothing was
  logged after that.
- **Root cause:** everything after the download ran synchronously on Excel's UI thread over that
  one string:
  - `LogUtility.LogDebug(response)` copied the whole body into a log line (Debug was on). This is
    where the log stops. FWC only.
  - Then a full `ApiResponseHelper.Parse<JsonElement>`, and a second full deserialize in
    `DDDatatoWorksheet.TryDeserializeDrillData`.
- **Fix:**
  - `DownloadDrilldownAsync` no longer uses `ApiHelper.ServerAPI`. New `DownloadToFileAsync`
    streams the body to `GLSense_Logs\Temp\<timestamp>_drilldown-data_<processId>.json`: same HttpClient setup
    as `DownloadFileAsync`, the busy token linked with the 3600 s timeout, and -1 returned on an
    HTTP error status.
  - The file is deserialized with `JsonSerializer.DeserializeAsync<DrillDownQueryData>` inside
    `Task.Run`, so Excel stays responsive while it parses. No giant string is built, nothing is
    parsed twice, and the body is never logged.
  - A `status` other than "success" shows the server `msg`.
  - The parsed object goes to `DDDatatoWorksheet`. `TryDeserializeDrillData` has a new case 0:
    it returns an already-parsed `DrillDownQueryData` as is.
  - In `finally` the file is deleted (success, error and cancel) unless Debug is on. With Debug
    on it is kept and its path is logged.
  - Per the developer: no size prompt and no record limit. The writer's existing Excel-row check
    (more than 1,048,576 rows) still applies; it now runs after a background parse instead of a
    UI-thread one.
  - (An earlier draft of this fix had a 300 MB "continue?" prompt and a string-based record
    counter. Both were removed before commit.)
- **Large texts out of the main log (all API calls), per developer:** new `LargeLogText` (FWC
  `Utilities\LargeLogText.cs`, AIPowered `GLSense.Shared\LargeLogText.cs`).
  - Text over 100 KB (102,400 chars) is written in full to `GLSense_Logs\Temp\<timestamp>_<name>.json`.
    The main log gets the first 1,000 characters plus `[N chars - full text saved to <path>]`.
  - Used by `ApiHelper.LogResponseDetails` (Debug-only response logging; it used to write every
    body in full, by design) and by `LogRawJson` (written even with Debug off).
  - `LargeLogText.CleanUp` runs at add-in start (FWC `AddinModule_AddinInitialize`, AIPowered
    `AddinEntry.Initialize`). See the temp-folder bullet below.
  - Verified on the compiled DLL: a small text is unchanged; a 209,014-char text becomes a
    1,168-char log line plus a saved file identical to the input; an 8-day-old file is cleaned up
    while a new one stays.
- **Measured on 03-Nov after the file/background-parse change (process 2348724):**
  - Output: 273,117 records x 95 columns.
  - Download: 3 m 19 s; background parse: ~70 s. Excel was responsive throughout both.
  - Sheet write: 1 m 46 s "Not Responding", peak ~9 GB. That broke down as 56 s building the
    cell array, 9 s column formats, 28 s for one `Range.Value2` call, and 12 s post-formatting.
- **Large outputs (more than 50,000 rows), `DDDatatoWorksheet`, all drilldown types (per developer):**
  - `RunOnWorkerWhilePumping` builds the cell array (`PrepareDataArray`, pure .NET) on a worker
    thread. Meanwhile the calling thread pumps its own message loop (`DispatcherFrame`) and
    resumes on the same thread, with no `await` and so no thread switch before the Excel writes.
  - The parsed records are released after the build (`drillsData.records = null`).
  - `WriteInBlocks` writes 20,000 rows per `Range.Value2` call to the captured worksheet (never
    `ActiveSheet`). Between blocks it shows "Writing rows N of M", checks Cancel and pumps
    messages.
  - A cancelled build no longer shows "Error in copying data to array".
  - At 50,000 rows or fewer, the original single-pass path is unchanged.
  - Still blocking: column formats and post-formatting (~20 s for this job).
- **One temp folder, `GLSense_Logs\Temp`:**
  - FWC `AppPaths.TempFilesPath` now points to `Temp` (was `TempFiles`), the same folder as
    AIPowered's `PathProvider.Temp`. An old `TempFiles` folder is no longer used.
  - `LargeLogText` takes that folder directly (no more `Logs\Temp`).
  - `CleanUp` creates the folder at add-in load and deletes only its own timestamped files
    (`yyyyMMdd_HHmmss_fff_*`) older than 7 days. Refresh working files are left alone.
- **Retest after option 2 (20:07):**
  - Excel responded at every 3 s sample. The sheet write took 62 s (was 1 m 46 s).
  - Developer saw the modal Process screen freeze around the parse end (~8.6 GB of memory, i.e.
    full-GC pauses), then drop behind Excel. Excel stayed disabled under the hidden dialog (busy
    cursor) until clicked.
- **Low-memory parse:** `DownloadDrilldownAsync` deserializes into `StreamedDrillDownData`.
  - Its records are `TextRecord` (`TextRecordConverter`): each value is kept as its text, exactly
    what `JsonElement.ToString()` gives (all `FillDataRows` uses). Column names are interned.
    `ToQueryData()` hands the writer a normal `DrillDownQueryData`.
  - Verified on the compiled DLL: 0 differences against the old path over 400,636 real cells
    (5,220 records) plus tricky values (escapes, Unicode, exponents, true/false, null, nested,
    null record).
  - Memory held for 24,605 real records: 128 MB vs 543 MB (4.2x less, ~1.4 GB vs ~6 GB for the
    full job).
- **`GLJobsMonitor.BringToFront`** (called in `BtnDownloadOutputs_Click`'s `finally`): restores and
  activates the window and toggles Topmost, so Excel is never left disabled under a hidden
  dialog.
- **Step line on the busy overlay** (developer request): `AppOverlay` has a new optional `BusyStep`
  line between the message and the timer, set via `SetBusyStep` (thread-safe; hidden on every
  `ShowBusyasyn`, so the other 23 windows using the overlay are unchanged).
  - Process screen: `BusyStepAction` shows "waiting for the server", "Downloading: X of Y MB"
    (every ~5 MB), "Reading the downloaded data" and "Writing N record(s) to Excel".
  - `DDDatatoWorksheet.StatusCallback` adds the writer steps: preparing rows, creating the sheet,
    column formats, "Writing rows N of M", links/table/formats, finishing.
- **Process screen failed to open right after a drilldown (AIPowered only):** `InvalidCastException: Unable to
  cast __ComObject to WorkbookClass` in `get_ActiveWorkbook` (`DrillDownJobsExists`). It works again about a
  minute later, or after Refresh.
  - Cause: .NET keeps one COM wrapper per object per AppDomain. A drilldown (e.g. `Workbook.Names.Add` for
    `GLSense_DD_<job>`) leaves a generic `__ComObject` wrapper for the active workbook in Addin.Core. The
    `ActiveWorkbook` reply crossing from the host is typed as the class `WorkbookClass`, and the existing
    generic wrapper can't be cast to it until it is garbage-collected. Same family as 24.2/25.
  - Fix: the view model reads names via `Application.Names` (the active workbook's names), whose type is the
    interface `Names` - no coclass, so it can't hit the cast.
  - A first attempt that moved these calls to the window's thread (`RunOnUiThread`) did not help (the error
    recurred with it in the build) and was reverted.
  - Residual risk, not changed: `DDDatatoWorksheet` still reads `ActiveWorkbook`, so a Download outputs
    started right after a drilldown could hit the same cast.
- **Excel stayed in Task Manager after closing, after a drilldown (found during OISR-22830 testing):**
  - The debug trace showed GLSense's shutdown completing at 22:50:32 (Addin.Core unloaded, "teardown complete").
  - Excel stayed alive with no window. It started `splwow64.exe` 6 s later, but ending it didn't help.
  - The Save prompt appeared, so DisplayAlerts was restored.
  - Most likely cause: the host's own leftover Excel COM wrappers (ribbon, double-click and sheet-event
    objects). Unloading Addin.Core doesn't release them, and nothing finalizes them in an idle process.
  - `AddinModule_AddinBeginShutdown` now ends with a double `GC.Collect()`/`WaitForPendingFinalizers()`, as
    FinalWorkingCode's shutdown does.
  - Not proven yet - needs a retest of the drilldown -> close case.
- **Status:** 11.1.3 only (FinalWorkingCode and AIPowered). Build-verified; not yet tested in
  Excel.

## 95. Excel stays running (no window) after closing, once a drilldown sheet was written - async flows now resume on Excel's main thread

- **Symptom:** after any drilldown to a worksheet (live, or submitted as a job), closing Excel left
  `EXCEL.EXE` running with no window indefinitely. Excel always started `splwow64.exe` 1-6 s after
  the close. Opening a new Excel while that one lived could make the add-in not show.
- **Isolation (03/04-Nov):**
  - Excel exits cleanly after open, login, opening windows, or writing segment values (with Save or
    No). It sticks after any drilldown sheet write, with Save or No.
  - GLSense's own shutdown completed every time ("teardown complete").
  - Ending `splwow64.exe`, the save prompt, Adobe PDFMaker, Bitdefender (section 71) and a bisect to
    `81d2b52` (also sticks) were all ruled out. **FinalWorkingCode 11.1.3 exits cleanly** with the
    same steps.
- **What the debuggers showed in the stuck Excel** (ClrMD + `cdb`/SOS, WinDbg from winget):
  - Excel's main thread was idle in its normal message loop (`EXCEL!IdleLoop::MainLoopWaitMessage`).
    It wasn't hung; it was waiting, as an automation server, for outstanding COM references.
  - The Addin.Core AppDomain was unloaded. The only .NET COM wrappers left were Add-in Express's own
    (`_Application`, `ICOMAddIn`), the same as FinalWorkingCode, so the extra reference was not a
    .NET object.
- **Ruled out by experiment** (all reverted):
  - Addin.Core using its own Excel object instead of the host's cross-AppDomain proxy
    (`IGLSenseContext.AcquireExcelUnknown`).
  - 20 garbage collections in the host after shutdown.
  - Running only `Enable/DisableExcelSettings` on the main thread. This stays in as a safety net,
    see below.
- **Cause:** the host calls `AddinEntry.OnRibbonAction`/`OnExcelEvent` on Excel's main thread across
  the AppDomain boundary, where no `SynchronizationContext` is installed.
  - Every async flow they start (drilldowns, refresh, reset...) resumed after its first `await` on a
    ThreadPool (MTA) thread and kept calling Excel from there.
  - A temporary diagnostic confirmed it: `DD_DatetoWorksheet` ran on a pool MTA thread, and the
    drilldown's `finally` called `EnableExcelSettings` from one.
  - Those cross-apartment calls leave COM proxies to Excel in the process MTA, which never shuts
    down, so Excel can't quit.
  - FinalWorkingCode runs these flows with a `SynchronizationContext` on Excel's main thread, so its
    awaits resume there. This is the same root as the dispatcher-thread-loss notes (2.4/2.5).
- **Fix:**
  - `AddinEntry.EnsureExcelSynchronizationContext()`, called at the start of `OnRibbonAction` and
    `OnExcelEvent`, installs a `DispatcherSynchronizationContext` for the WPF Dispatcher. That
    Dispatcher is on Excel's main thread: `WpfAppManager.EnsureApplication` runs in
    `AddinEntry.Initialize`. It only does this when on that thread and no Dispatcher context is set.
  - Safety net: `CommonMethods.Enable/DisableExcelSettings` run on Excel's main thread via
    `RunOnExcelThread` (synchronous `Dispatcher.Invoke`) if called from another thread.
  - Blocking waits checked for deadlock risk: every `.Wait()`/`.Result` in Addin.Core waits on a
    `Task.Run` body, or runs on BulkRefresh's own STA thread.
  - Effect: work after an `await` in these flows now runs on Excel's main thread, as in
    FinalWorkingCode. Long CPU work after an await now blocks Excel's UI where it didn't before.
- **Verified:** drilldown then close: the sheet is written on thread 1 (STA) and Excel exits within
  ~3 s (04-Nov 01:35). Needs a regression pass: other drilldowns (JL/SL/FJE/custom), Sheet/Book
  Refresh, Reset, Process screen downloads, Reload (hot reload).
- **Follow-up after the regression pass (04-Nov):**
  - **Drilldown after Reload failed** with `InvalidCastException: __ComObject to WorkbookClass` in
    `DDDatatoWorksheet` (`_Application.get_ActiveWorkbook()` through `RealProxy`). Cause: same family
    as 24.2/25/94 - `ServiceLocator.ExcelApp` was the host's Excel object reached across the
    AppDomain boundary, so every Excel object Addin.Core got back was a remoting copy. 35
    `ActiveWorkbook` calls are exposed to it.
  - Fix: restored Addin.Core's own Excel object.
    - `IGLSenseContext.AcquireExcelUnknown()` (host `GLSenseContext`:
      `Marshal.GetIUnknownForObject(ExcelApp)`).
    - `ServiceLocator.Initialize` (on Excel's main thread) turns the pointer into a local Excel
      object (`Marshal.GetObjectForIUnknown`, then `Marshal.Release`).
    - `ServiceLocator.ExcelApp` returns it. If the host can't provide the pointer (e.g. a newer
      Addin.Core from Online Reload on an older host), it falls back to the host's object with a
      warning.
    - `ServiceLocator.Reset()` (shutdown and reload) does `FinalReleaseComObject` plus a double
      `GC.Collect`/`WaitForPendingFinalizers` in Addin.Core's domain before it unloads.
    - It was also in the build of the successful stuck-Excel run.
  - **Reload left the old cube/ledger on the ribbon** while logging out: the ribbon belongs to the
    host and survives the reload, but `AddinEntry.Initialize` only set the `LoggedOut` state. It now
    calls `ResetLoginState()` (clears the RibGetCube caption, Ribledger and RibSegS, then
    `LoggedOut`), like Logout.

## 96. Manifest `release` flag controls the Online Reload list (GLSense and XLEdge AIPowered 11.1.3)

- **Rule (user-confirmed):** a server release is offered in Online Reload only when its `release` is `true`, `"true"`/`"TRUE"` (any case), blank, or missing. `false`, `"false"` or any other value hides it. Several fix builds can be published, with only the last one, the build users actually get, set to `true`.
- **Code:** `GLSense\Views\OnlineReleaseFilter.cs` (called in `GLReloadSourcePicker.LoadOnlineReleasesAsync`) and `XLEdge\Online\OnlineReleaseFilter.cs` (called in `OnlineReleaseClient.GetReleasesAsync`).
  - The flag is read from the raw index JSON, not from `VersionInfo`. `VersionInfo` crosses the AppDomain boundary, so a new field could break an older core loaded from Release History.
  - Offline mode and Release History are not filtered, so a specific build can still be tested by hand.
- **Defaults:** both build scripts now write `"release": true` (`GLSense.Addin.Core\post_build.cmd`, `XLEdge.Addin.Core\post_build.ps1`). To hide a release, set it to `false` by hand in the server's `glsenseManifests.json` / `xledgeManifests.json`.
- **Manifest alignment:** XLEdge's `manifest.json` now matches GLSense's fields, order and layout: three-part version, `release`, default notes "Published by the XLEdge build process". It also keeps `contractVersion`, which the XLEdge loader requires. That change is XLEdge commit `6079cd6`.
- **Verification:**
  - GLSense: built unsigned; the filter was run against the compiled DLL over 10 cases.
  - XLEdge: a new `Client_ListsOnlyReleasesMarkedForRelease` test passes. The full suite has the same 3 failures as before (comparisons with the XLEdge 11.1.2 worktree).
  - Not yet tested against the live server.

## 97. 11.1.3 deployed to ORBIT `development` (05-Nov-2026) - QA testing pending

GLSense and XLEdge AIPowered 11.1.3 went to orbitbootapp `development` (`ddc6442acb`). The build commits were GLSense `e4aee8e` and XLEdge `3566997`.

**Read `docs/releases/11.1.3-development.md` first when resuming.** It lists:
- what was deployed: MSI codes, core release folders, checksums;
- the ticket and Jira state;
- the changes made during the release;
- what to do for each kind of QA result, including the DLL-only follow-up release.

The procedure itself is in `docs/DEPLOYMENT.md`.

## 98. Formula builders left `&`/`$`/`!` literals unquoted (OISR-22864, ported from FinalWorkingCode 11.1.1 `dcacf99`)

Segment value `XG&O` from the Account Assignment window went into `GLSense_GetBalance` unquoted
(`@XG&@O`, `#NAME?`), so Sheet Refresh left "Click Refresh...". All 7 `FormatFormulaArg` copies
(`GLConfiguratorViewModel`, `GLSegmentFuncsViewModel`, `GLDailyRatesViewModel`, the 4 period models)
returned values containing `!`/`$`/`&` raw; they now leave a value unquoted only if
`ExcelRangeHelper.IsRealRange` says it is a real reference. `GetFinalPeriodValue` returns the period
already formatted so the CTD/JED `period&"~"&endPeriod` isn't re-formatted. `ExcelRefEditControl` and
both Discoverers double `'` in sheet names, `SegmentDiscoverer` doubles `"` in its literals, and
`ClsFormulaParser.ExtractArguments` accepts `)` inside quoted literals. Not changed: the per-window
address builders in `GLDailyRates`/`GLLOVs`/`GLRollerGroups`/`GLSegmentValues` code-behind still don't
double `'` in sheet names. DLL-only release to `development`. Build-verified.

## 99. Typed segment value containing `$` dropped from drilldowns (OISR-22860, ported from FinalWorkingCode 11.1.1 `b9ddb1b`)

- **Reported:** after the server fix (orbitbootapp PR 1075) a formula with a segment value typed as
  text containing `$` (e.g. `"11$9"`) refreshed, but Balance drilldown from it failed with "Server
  encountered an error": the add-in sent the drilldown with no segments (`Account: ~`).
- **Cause:** `Helpers\ClsFormulaParser.cs` treated any argument containing `$` as a cell reference.
  `FormulaArgs_Values` / `ExtractArguments_WithValues` / `ResolveArgument` / `TrySplitArguments` sent
  `"11$9"` to `ValueFromReference` -> `RangeVal`; `IsRealRange("11$9")` is false so it returned a lone
  `"`, `BalanceDtoModel` normalised it to empty and `CreateSegment` dropped it. Literal ranges/lists
  (`"11$9~11$12"`, `|`, `;`) too, and a literal shaped like an address (`"AB$12"`) was replaced by that
  cell's value.
- **Fix:** new `IsQuotedLiteral` (whole argument is one Excel text constant, `""` escapes allowed);
  such arguments are never resolved as references. `TrySplitArguments` takes the flag from the raw
  quoted argument so a `;` literal still splits. References, `INDIRECT(...)` and `&` concatenations
  resolve as before. `"$E$5"` in quotes is text, as in Excel and on the server.
- **Not changed:** a literal concatenated with a reference (`"11$9~"&$E$6`), `Formula_ArgsCount`,
  `SegmentSelectorViewModel.IsExcelReference`.
- **Status:** AIPowered `11.1.3` (FinalWorkingCode fix on `11.1.1`/`11.1.2`). Compile-checked; same
  code as FinalWorkingCode, which was verified by reflection (19 cases). Shipped to `development` as a
  DLL-only release together with OISR-22864, replacing the 22864-only release `v11.1.3_2026-11-06T15-32-11`.

## 100. Balance Configurator pane empty / missing after a hot reload (`GLSense\GLConfiguratorPane.cs`)

- **Reported:** after Reload / Release History, the Balance Configurator task pane showed no
  controls (or nothing). Fine after a fresh MSI install. Reproduced, then verified fixed, in two
  test runs on 06-Nov-2026.
- **Cause:** the host pane survives the reload, but embedded the core's WPF window only once, in
  `HandleCreated`. The outgoing core's `Shutdown()` -> `ConfiguratorPaneHost.Close()` destroys that
  window; the pane kept the dead handle and never asked the new core for content again, so
  `RelaunchPane` reached a new core with `_content == null` and did nothing.
- **Fix:** `EnsureContentEmbedded()` re-runs `EmbedContent()` when `_contentHwnd` is zero or not a
  live window (`IsWindow`); `RelaunchPane()` calls it first (Balance toggle and selection-change
  refresh). Log line: `GLConfiguratorPane.EnsureContentEmbedded: content window missing (hot
  reload?) - re-embedding.`
- **Not covered:** a pane already open during the reload stays blank until a cell click or toggle.
- **Delivery:** host DLL change, needs an MSI release (hot reload doesn't replace the host).
- **Open:** in the Debug-on test reload, ~21 s passed with nothing logged between the logout and
  the old core's shutdown (progress-window show, then the first 180 ms stage). Not yet known
  whether Debug causes it; needs timing lines and a Debug-off comparison.

## 101. Login window closed silently: WebView2 0x800700AA "resource in use" (`Helpers\WebView2InitRetry.cs`)

- **Reported (09-Nov-2026, OL-TEJASWIP, 11.1.3):** every Login click from 11:22:47 opened and
  immediately closed the window. The log showed `WebView2 initialization failed in GLLogin`,
  `COMException 0x800700AA` (ERROR_BUSY) from `CreateCoreWebView2ControllerAsync`, for about 30 s,
  until Excel was restarted. The browser profile folder (`GLSense_Logs\BrowserLogs\Login`) was
  still held by something, most likely a WebView2 browser process that hadn't finished exiting.
  Not proven: no Debug log or process list from that moment.
- The earlier "Operation cancelled by user: Connecting to server..." lines come only from the
  busy overlay's Cancel button firing (mouse, or Enter/Space while it has focus). The user says she
  didn't press Cancel; unresolved. "Navigation was cancelled by the user." is also written when a
  new server pick cancels a running connect in code.
- **Fix:** new `WebView2InitRetry.EnsureAsync` creates a fresh environment and initializes the
  control, retrying every 1 s for up to 15 s on 0x800700AA, showing "Waiting for the browser
  component to become available..." on the overlay. Verified from the WPF control's IL that
  `EnsureCoreWebView2Async` re-runs init when the previous attempt faulted. Used by `GLLogin` and
  `GLDrilldownCustomization`. If init still fails, both now show a warning ("Unable to start the
  browser component... close Excel completely and reopen it") instead of closing/blanking silently.
- **Status:** 11.1.3 (also FinalWorkingCode 11.1.3, via `WebView2Warmup`). Build-verified only;
  the busy case itself wasn't reproduced.
- **Same-issue sweep (pattern: WebView2 init on a busy profile folder fails and the window closes or
  blanks silently):** every `CoreWebView2Environment.CreateAsync`/`EnsureCoreWebView2Async` in both
  trees and XLEdge. Covered: GLLogin, GLDrilldownCustomization (both trees). `WebView2PopupWindow`
  reuses its parent's already-running environment, so it can't hit a busy folder. XLEdge's task pane
  keeps one environment per session and already drops a failed one and retries on the next attempt.
  Nothing left open.

## 102. No GLSense window opens after using Excel for a while: stale Excel window handle (OISR-22873)

- **Reported (09-Nov-2026, 11.1.3):** after some time, every GLSense window (Broadcast, Rollup
  Groups, function windows...) failed to open. Log: `Win32Exception: Invalid window handle` from
  `CreateWindowEx` in `BaseWindow.ShowDialog`.
- **Cause:** the host read `ExcelApp.Hwnd` once at ribbon load (`AddinModule.cs`) and every window
  used it as its owner (`ServiceLocator.ExcelHandle`). `Application.Hwnd` is the active workbook's
  window; once that workbook window is closed (e.g. the Book1 Excel started with), the handle is
  dead and every dialog fails until Excel restarts. FinalWorkingCode reads `ExcelApp.Hwnd` per
  window open, so it isn't affected.
- **Fix:** `ServiceLocator.ExcelHandle` (core, DLL-only) and `GLSenseContext.ExcelHandle` (host,
  needs an MSI; Reload picker, Release History, reload progress window, task pane focus) read
  `Application.Hwnd` live, falling back to the cached handle if that fails or returns 0.
- **Status:** 11.1.3, build-verified. Repro not yet run (open Book1 + a second workbook, close
  Book1, open any GLSense window).
- **Same-issue sweep (pattern: an Excel window handle read once and reused later):** every
  `.Hwnd`/`ExcelHandle`/`IntPtr` field or static in both GLSense trees and XLEdge. GLSense: all
  remaining uses read `Application.Hwnd` live or go through the now-live `ExcelHandle`
  (`BaseWindow` reads it per window instance; `WindowLoadingPlaceholder`/`RibbonComboPrimer` get it
  from callers; `GLConfiguratorPane._contentHwnd` is the pane's own content, handled in §100).
  FinalWorkingCode passes `ExcelApp.Hwnd` on every open. XLEdge reads it live everywhere
  (`ReadExcelHandle`, `XLEdgeAppState.ExcelHandle`). Nothing left open.

## 103. Closing Excel while a GLSense dialog is open: ThreadAbortException in AddinBeginShutdown (from XLEdge OISR-22874)

- **Found in XLEdge (OISR-22874), same design here:** Excel closed while a core dialog was open runs
  `AddinBeginShutdown` inside that dialog's message loop. Unloading the core's AppDomain from there
  aborts the current thread (it still has core frames on its stack); the `ThreadAbortException`
  reaches Add-in Express ("Thread was being aborted" box) and Office disables the add-in, so the
  ribbon is gone on the next start.
- **Fix (host, needs an MSI):** `AddinModule_AddinBeginShutdown` checks, before shutting the core
  down, whether Excel's window is disabled (`IsWindowEnabled(ExcelHandle)`) - a modal WPF dialog
  disables every window on its thread, Excel's included (verified with a WinForms + WPF
  `ShowDialog` script). If so, it still calls `Addin.Shutdown()` but skips `Loader.Unload` (Excel is
  exiting anyway). Normal closes are unchanged. No contract change.
- **Status:** 11.1.3, build-verified; not reproduced in Excel.
- **Same-issue sweep (pattern: unloading the core's AppDomain while the current thread is inside a
  core call):** every `Loader.Unload` caller in GLSense and XLEdge. GLSense `ReloadAddinCore` runs
  from a ribbon click or a host window, never inside a core dialog (Excel is disabled while one is
  open). XLEdge `CoreHost.Reload` already refuses while the core is busy; `CoreHost.Shutdown` is fixed
  under OISR-22874. FinalWorkingCode has no AppDomain. Nothing left open.

## 104. Account Assignment: a typed value containing `$` or `!` reopened as a cell reference (OISR-22875)

- **Reported (09-Nov-2026, 11.1.3):** values picked directly in the Account Assignment window (Account
  `11$9`) showed in that segment's Reference box when the configurator was reopened.
- **Cause:** `SegmentSelectorViewModel.IsExcelReference` treated any part containing `$` or `!`, or
  starting with "Sheet", as a reference (left alone by OISR-22860, section 99).
- **Fix:** it now uses `ExcelRangeHelper.IsRealRange` (regex only, no Excel call), the same test as
  OISR-22864. Checked on the compiled DLL: `11$9`, `11$9~11$12`, `--11$9`, `11$9,12$3`, `!@#2`,
  `Sheet1` -> value; `QA!$E$3`, `$E$3`, `'QA'!$E$3`, `QA!F$1` -> reference. Limitation: a typed value
  that is itself a valid address (`AB$12`) still reopens as a reference - the formula text can't tell.
- **Same-issue sweep (pattern: "contains `$`/`!` means reference"):** `ClsFormulaParser` was handled
  by OISR-22860; the `$` tests in `PeriodsDiscoverer` and the date view models only see periods/dates.
  FinalWorkingCode has the same method - fixed on 11.1.1, 11.1.2, 11.1.3. **Open:** FinalWorkingCode
  `11.1.3` never got OISR-22864/22860 (its `FormatFormulaArg` copies still use the old `$`/`!` test);
  they're only on FinalWorkingCode 11.1.1/11.1.2 and AIPowered 11.1.3.
- **Status:** build-verified; not yet tested in Excel.

## 105. Windows opened at the screen's top-left: centering on a minimized Excel window (OISR-22877)

- **Reported (09-Nov-2026, 11.1.3, same machine/session as OISR-22873):** suddenly every GLSense
  window opened at the top-left corner. Nothing in the log.
- **Cause (inferred from code + symptom):** `BaseWindow.CenterOverExcelOnce` centers on the Excel
  handle (cached at ribbon load before the OISR-22873 fix). A minimized window reports about
  (-32000,-32000), and `PositionAroundCenter`'s work-area clamp turns that into the top-left corner.
  If that window is closed instead, you get OISR-22873.
- **Fix:** `CenterOverExcelOnce` and `WindowLoadingPlaceholder` skip a minimized (`IsIconic`) or
  off-screen (`Left`/`Top` <= -30000) Excel window and center on the work area instead. With the
  OISR-22873 live-handle change the handle is normally the active, visible window.
- **Same-issue sweep (pattern: centering on Excel's window rect):** `GLConfiguratorPane` uses
  `GetWindowRect` only for pane sizing; host windows use WPF owner centering. FinalWorkingCode reads
  `ExcelApp.Hwnd` per open with native centering - not changed. XLEdge not checked here.
- **Status:** AIPowered `11.1.3`, build-verified; not reproduced in Excel (minimize the workbook that
  was active when GLSense loaded, activate another, open any GLSense window).

## 106. Reload / Version History windows: QA review (OISR-22872, ported to XLEdge)

- **Issue 1 - dates:** new `GLSense\Views\VersionDateText.Format` shows version dates like the About window's Build Date
  ("dd-MMM-yyyy hh:mm tt"); display only - storage and comparisons keep the raw "yyyy-MM-ddTHH:mm:ss". Used in the Version
  History grid (sorted on the raw value), its loaded-version line and Remove prompt, the Online list and details, and the
  Offline/no-update messages.
- **Issue 2:** ribbon ScreenTip "GLSense Version History" (was "Release History"); the open-failure box title too.
- **Issue 3:** a 404 on the release index (no `glsenseManifests.json` published) or no new version now logs "No updates
  found." and shows a "No Updates Found" box, not "Failed to load the release list: Not available (404)...". The step log no
  longer shows the server URL (it goes to the debug log).
- **Issue 4 - notes:** Version History has a read-only notes box for the selected version (long notes no longer only in a
  tooltip). `ReleaseNotes.txt` line 1 reworded without the customer code and internal terms; `docs/DEPLOYMENT.md` and the
  file's own header now say to write a plain summary, not the Jira title. Notes already deployed on the server (11.1.3
  `development`) keep the old text until the next release.
- **Issue 5 / Point 6:** user-visible "GLSense.Addin.Core" wording removed: RibReload / RibReleaseHistory SuperTips, the
  startup and reload "no usable version" messages, and the picker's login-status lines. Point 6: users never rebuild
  anything - "Rebuild GLSense.Addin.Core" was a developer note in the RibReload SuperTip.
- **Point 7:** Source header and cell tooltips explain Install (came with the installer, set up at Excel start), Online
  (downloaded with Reload > Online) and Offline (loaded from a folder with Reload > Offline). Those are the only values.
- **Point 8:** Remove deletes the version's `Versions\` folder and its `ReleaseHistory.json` entry on this computer only
  (`ReleaseHistoryStore.Delete`); never the running version; the server is untouched, so Online lists it again as New.
  Tooltip and confirmation now say so.
- Same in XLEdge (AIPoweredXLEdge.md, OISR-22872), which also drops "core version" from its host messages.
- **Same-issue sweep (pattern: internal names / raw ISO dates in user-facing text):** host `AddinModule.cs` messages and
  both windows covered; `GLReloadProgressWindow` has neither. Core windows already format dates (About). Nothing left open.
- **Status:** host changes - need an MSI. Build-verified; date/source helpers checked on the compiled DLL.
- **Tested live (10-Nov-2026, Debug build registered per-user, Excel on OL-RAMAM, driven by UI Automation):** all pass.
  - Logged out:
    - Version History title and dates ("10-Nov-2026 01:33 PM"), the notes panel and the "Currently loaded" line.
    - Source, header and Remove tooltips; Remove refused on the running version.
    - Ribbon SuperTips with no internal names.
    - Online disabled with "Log in to GLSense to check for online updates."
    - Offline with the same version: "No Updates Found". Offline with an empty folder: the "no manifest.json + zip pair" warning.
  - After logging in to QA01 (`http://orbqa01.orbit8.com:6060/reporting`): Online is enabled. The index call (`.../orbit-addons/manifests?type=glsense`) returned 404, shown as the "No Updates Found" box with a readable date, and the step log has no server URL.
  - Not tested: the list of newer versions (no server with a GLSense release published).
- **Follow-up (11-Nov-2026, developer):** Version History no longer shows notes - the NOTES column and the notes box
  were removed (both add-ins); SOURCE takes the spare width. Notes are still stored in ReleaseHistory.json.
- **QA retest (19-Nov-2026, qa02):**
  - Version History SuperTip reworded to QA's text, without "date, source and notes" (notes are gone).
  - Remove button tooltip shortened to QA's text (both add-ins).
  - Check for Updates failed with "An error occurred while sending the request" (inner: "Unable to connect to the
    remote server"), not a 404. The Reload window's HttpClient used the Windows system proxy; every core call
    (`ApiHelper`) uses `UseProxy = false`, and so does XLEdge's `OnlineReleaseClient`. `GLReloadSourcePicker`
    now builds both its HttpClients via `CreateHttpClient` (TLS 1.2/1.3, no proxy).
  - Same-issue sweep (pattern: a host-side HttpClient on the default proxy): GLSense `UpdateManager` has one too, but
    it has no callers left (section 17). XLEdge's shell client is already correct. Core HttpClients in
    `BulkRefreshProcess`, `JournalAttachments`, `GLSubmittedJobsViewModel` and `GLAbout` also keep the default
    proxy. They were left as they are: they work on QA's machine, and changing them wasn't part of this ticket.

## 107. Discover Segments formulas: quotes in names doubled (OISR-22856 follow-up)

`GLSegmentDiscovery.BuildFormula` (ledger added by OISR-22856, `c633773`) put the segment and ledger names
in quotes without doubling `"`, and the sheet name in `'...'!` without doubling `'`; a name containing one
broke the formula. It now doubles them, like `SegmentDiscoverer`'s Segment Properties formulas.
Same-issue sweep: Segment Properties and Period Discover already pass the ledger; Expand/Explode write values only.
**Status:** FinalWorkingCode `11.1.1`, `11.1.2`, `11.1.3`; AIPowered `11.1.3`. Build-verified.

## 108. Balance Configurator pane empty in 32-bit Excel (`GLSense\GLConfiguratorPane.cs`, no OISR)

- **Reported (11-Nov-2026, colleague's machine, 32-bit Excel, 125%):** the task pane was empty and the configurator
  controls floated outside it as a borderless window that could not be closed. Fine on 64-bit Excel.
- **Cause (log):** `EmbedContent` threw `EntryPointNotFoundException` for `GetWindowLongPtr` right after the content
  window was created: 32-bit `user32.dll` exports only `GetWindowLong`/`SetWindowLong`. The window was never restyled
  to `WS_CHILD` or reparented. A second 32-bit trap on the same line: a sign-extended `WS_POPUP` style would overflow
  `new IntPtr(long)`.
- **Fix:** `GetWindowStyle`/`SetWindowStyle` pick the 64-bit or 32-bit export by `IntPtr.Size` and keep the style in
  32 bits on 32-bit. Host change (needs an MSI).
- **Same-issue sweep (pattern: 64-bit-only user32 imports):** GLSense `WindowChromeHelper`, XLEdge `PaneEmbedding` and
  `WindowChromeHelper` already switch by `IntPtr.Size`; FinalWorkingCode has none. Nothing else open.
- **Status:** build-verified; the 32-bit path's style arithmetic checked; needs a retest on 32-bit Excel.

## 109. Discover > Periods By Date was never in AIPowered (OISR-19533 port)

- OISR-19533 (`77420a4`, 01-Sep) was implemented only in FinalWorkingCode; the shipped 11.1.3 had no Periods By Date
  button and no `FillPeriodsByDate`, though its release notes listed the ticket.
- **Ported:** `RibDiscoverPeriodByDate` in the Discover menu (host Designer/AddinModule, `RibbonControlIds` lists),
  `AddinEntry` action, `PeriodsDiscoverer.FillPeriodsByDate` (date resolved from the active cell, or read back from an
  existing `GLSense_GetPeriodByDate` formula with its offset; matcher passed to the multi-ledger `PModel`).
  `UdfDispatcher.ParsePeriodDate` made `internal`.
- **Also fixed (same as FinalWorkingCode):** `DataRepository` period dates use `UtcDateTime` (midnight-UTC epoch;
  `LocalDateTime` moved the boundary by the UTC offset, so a 1st-of-month date gave `#GETTING_DATA`); `FindPeriodName`
  compares `.Date`.
- **Same-issue sweep:** the date reference doubles `'` in the sheet name (OISR-22864 rule); FinalWorkingCode's own
  `TryResolveBaseDate` didn't - fixed there too (11.1.3).
- **Status:** build-verified; tested in Excel by the developer (G9 = 01-Jun-2001, G9:L9, As Formula: Jul-01..Nov-01,
  `L9 = GLSense_GetPeriodByDate(Sheet1!$G$9, "Vision Operations (USA)", 5)`). Host change (needs an MSI).

## 110. FIXED (15-Nov-2026, not committed): the ribbon was unusable for up to 60 s after login while the broadcast toast showed

- **Seen:** VM test 13-Nov-2026 (QA02, which has a broadcast "Maintenance Alert"); the developer confirmed it by hand.
- `GLLogin.SuccessCube` (`Views\GLLogin.xaml.cs`) awaited `AppOverlayControl.ShowInfoAsync(broadcastMsg)` - a 60 s toast
  - before `Close()`. Until the toast timed out, the modal login window stayed open, so Excel's ribbon (GLSense, XLEdge
  and Excel's own) ignored clicks.
- **Fix:** `SuccessCube` closes the window first, then posts (`Dispatcher.BeginInvoke`) `CommonFunctions.GLSenseMessage`
  with the broadcast - the OK box the Broadcast button uses (section 90). This also fixes 111 B.
- **Verified (VM, Debug build, QA02):** login window closes 1 s after login (was 63-67 s); the broadcast shows in the
  OK box; Excel exits in 4.8 s after login + logout + Quit (was a crash, see 111 B).
- **Same-issue sweep:** XLEdge's login broadcast is already an OK message box (no toast). `GLDrilldownDeleteCustomization`
  awaits a 60 s success toast and then `Close()`s when no types are left - same shape, left open (not reproduced, not
  login-related). FinalWorkingCode `GLLogin.SuccessCube` has the identical toast-then-Close - open, not ported (11.1.2 was
  just released; developer to decide).

## 111. Two bugs found by the VM login tests (parked 14-Nov, resolved 15-Nov-2026)

**Outcome 15-Nov (VM, 11.1.3 MSIs then a Debug build, QA02):**
- **A - not reproducible.** `Tests\BugA-GLSenseRibbonAfterXLEdge.ps1`: right after an XLEdge login the GLSense tab is
  drawn logged in (Logout, Broadcast, "Cube : Select Cube"), also after a tab switch and minimize/restore (screenshots,
  not only UIA). The VM's Office is now 16.0.20527.20196; the symptom matched the section 84 Office redraw bug.
- **B - a crash, not a hang; fixed by the section 110 change.** Excel crashes on Quit (access violation 0xc0000005,
  `EXCEL!FOutspaceVisible+0x9b`, event 1000) and Windows Error Reporting relaunches an empty Excel ~15 s later (no
  arguments, parent = exited WerFault) - that relaunched Excel is the "Excel still running". Stack (cdb attached by
  `Close-Excel.ps1`, full dump): `CloseMain -> DestroyFinal -> TerminateTSU -> TBS::Delete -> ... TBCWP::DestroyAll ->
  NUIDocument::~NUIDocument -> DestroyWindow` -> `WM_ACTIVATE` to XLMAIN -> `_MainWndProc2 -> CurUiFrameInternal ->
  FOutspaceVisible` (Excel's UI frame already torn down). GLSense's own shutdown log is identical in crashing and clean
  runs and finishes before this. Isolation: GLSense alone crashes (XLEdge not involved); login window opened and closed
  without login -> clean; focus on the sheet instead of the ribbon at Quit -> still crashes; closing the login window
  at once and showing the broadcast afterwards (110 fix) -> clean exit 4.8 s. The 60 s toast inside the login window
  is the trigger; the exact Excel-side mechanism is not proven (the toast is pure WPF inside the login window).
  FinalWorkingCode 11.1.2 showed the same relaunch on 14-Nov (same toast-then-Close).
- Harness: `Close-Excel.ps1` now prints Excel's GUI-thread state, any Excel started after Quit (with parent), crash/WER
  events, and attaches cdb when `D:\VM-Stage\Debugger` is copied in. `Run-VMTest.ps1` turns on WER LocalDumps (Office
  bypasses them; cdb is what worked).

Original notes (14-Nov):

Both reproduced by the developer by hand in the VM. Resume when QA02 is reachable: VM tests `Tests\Login-GLSense.ps1`,
`Tests\Login-XLEdge.ps1`, `Tests\LoggedIn-GLSense.ps1` (ExcelSmoke), account via `Host\Set-VMTestAccounts.ps1`.

**A. GLSense ribbon stays "logged out" after an XLEdge login.** XLEdge -> `GetGLCubeInformation` -> `LoginFromXLEdge`
loads the cubes and applies `PartialLoggedIn` (log: RibLogout enabled, RibLogin hidden, RibGetCube enabled), all on
Excel's UI thread (STA, DispatcherSynchronizationContext - checked with temporary thread logging, since removed). GLSense's
own login runs the same `SetState` the same way and Excel redraws; after the XLEdge login Excel keeps drawing the old
state, even after switching tabs. Nothing sets the controls back. Suspect: Excel not re-reading the Add-in Express
callbacks (cf. section 84's Office 16.0.20527 ribbon redraw bug). Next: developer check - after an XLEdge login,
minimize/restore Excel - does GLSense's tab then show Logout?

**B. EXCEL.EXE keeps running after Quit once a GLSense login happened** (GLSense alone, no XLEdge):
no login / Debug only / login window opened and closed -> exits in 3-5 s; real login (then quit logged in, or logout then
quit) -> still running after 120 s, window gone, responding. Ruled out: XLEdge, the test harness's UIA/COM references,
background-thread COM calls (whole login flow is on Excel's UI thread). Dump of a stuck Excel
(`D:\VM-Out\run-20261113-225706\EXCEL-stuck-9176.dmp`, WinDbg installed on the laptop, cdb under
`C:\Program Files\WindowsApps\Microsoft.WinDbg_*\amd64`): main thread idle in `EXCEL!IdleLoop::MainLoopWaitMessage`
(waiting for COM references), and the `GLSenseDomain_11.1.3` AppDomain still listed with live handles (2 WPF
Dispatchers, `ComMessageFilter+Filter`, 2 COM wrappers held by its statics) although the log said it unloaded. But the
dump's process uptime (1:52) suggests it may be a second Excel started ~11 s after the first quit. `Close-Excel.ps1` now
prints the stuck Excel's command line/parent and dumps it - one clean logged-in run settles which.

## 112. Sheet/Book Refresh progress window froze (17-Nov-2026, branch ribbon-compact, not committed)
Symptom: after clicking Sheet Refresh the loading placeholder showed, then a lag before the progress window drew, and the
progress window froze (no step text, no elapsed time) until the formula write-back finished.
Root cause: `WpfAppManager.EnsureApplication` runs on Excel's main thread (from `AddinEntry.Initialize`), so the "WPF
thread" IS Excel's thread. Every `RunExcelAsync` block (formula collection, JSON extraction, step 5 `Dirty()`/`Calculate()`)
blocks the window's dispatcher; `BaseWindow`'s placeholder also waits for a `ContentRendered` that cannot happen while
Excel's thread is busy.
Fix: `BalanceRefresh.CreateAndShowProgressWindow` hosts the `GLWaitWindow` on its own STA thread + dispatcher
(`ShowActivated=false`, so showing it never waits on the busy Excel owner; dispatcher shut down on `Closed`). All callers
already used `Win.Dispatcher`. `BaseWindow` shows the shared placeholder only for windows on the main WPF dispatcher.
`BulkRefreshProcess.MessageProgressWindowAsync` is fire-and-forget and skips a shut-down dispatcher;
`SafelyCloseWindowAsync` skips it too. The PARITY check after write-back runs only with Debug logs on.
Known limit: the window is owned by Excel's window across threads, which attaches input queues - painting and timers keep
running while Excel is busy, but a click (e.g. Cancel) is processed only when Excel pumps again.
Same-issue sweep: every other `new GLWaitWindow` caller still creates it on the main (Excel) thread and freezes the same
way during long Excel work - BalanceHighlighter, CustomDrilldown, DD_BL, DD_EP, DD_FJE, DD_JL, DD_SL,
DrillCellHighlighter, RangeRefresher, RowVisibilityProcessor, PeriodsDiscoverer, SegmentDiscoverer, AddinEntry (2).
Open: not changed, pending the user's test of this fix; the same CreateAndShowProgressWindow pattern applies.

## 113. Debug logging held a whole refresh's lines in RAM (17-Nov-2026, branch ribbon-compact, not committed)

**Symptom/risk:** with Debug on, a Sheet/Book Refresh wrote ~7 debug lines per GLSense_GetBalance
call (host wrapper "called" + "ExecuteUdf returned", AddinEntry.ExecuteUdf in/out, UdfDispatcher
params/dispatch/resolved): 187,782 formulas -> ~1.3M lines, 160 MB. `Logger.LogDebug` buffers lines
per action (AsyncLocal ActionBuffer; the UDF calls inherit the refresh's scope because Calculate runs
inside it) and flushed only at scope end, on warn/error, or after 30 s (sweep every 15 s), so up to
~45 s of lines sat in memory, then the flush copied the list and built one giant string (2-3x again).
Large enough to risk OutOfMemory in 32-bit Excel.

**Fix:**
- `GLSense.Shared\Logger.cs`:
  - the buffer also flushes when it reaches 2,000 lines or 512K chars (`MaxBufferedLines`/`MaxBufferedChars`);
  - the flush swaps the list instead of copying it and writes it in 500-line chunks, never one huge string;
    a per-buffer `FlushLock` keeps chunks in order when the timer and a writer flush at once;
    the block header now shows the line count;
  - LogWarn/LogError/LogException flush the buffered debug context BEFORE writing the warning/error,
    so the lines leading up to it appear above it (they used to appear after);
  - LogException logs the whole inner-exception chain (all AggregateException inners, up to 10), not one level.
- GetBalance now writes ONE debug line per call: `GLSense_GetBalance [batch|cache|single refresh|not logged in]
  cell=... ledger=... activity=... period=... balanceType=... currency=... segmentsSet=n -> result`;
  when no number comes back it adds the raw result and the full formula text. Removed: the host
  "called" line, the AddinEntry.ExecuteUdf in/out lines (GetBalance only, other UDFs unchanged), the
  host "ExecuteUdf returned" line (GetBalance only, still logged when the sentinel is translated), and
  the per-call "Formula:" line in HandleCachedResult. Added a debug line when the host's input
  validation rejects a GetBalance call (it used to be silent once the "called" line went).
  All exception/warning logging is unchanged.

**Verified:** solution builds; standalone test against real NLog (scratchpad logtest\LoggerTest.cs): 5,000 lines
written once and in order with the buffer never above 2,000; warn and exception appear after their
context; full inner chain logged; 8 threads x 3,000 lines in one scope all present with per-thread
order; a 600K-char line written intact; Debug off writes nothing. Not yet run in Excel.

**Same-issue sweep:** the identical per-action buffer (unbounded until scope end/30 s, copy + one big
string on flush, flush after the warning) exists in `FinalWorkingCode\GLSense\Utilities\LogUtility.cs`,
`XLEdge\BusinessLayers\11.1.3\AIPowered\XLEdge\XLEdge.Shared\Logger.cs`,
`XLEdge\BusinessLayers\11.1.3\XLEdge\Utilities\LogUtility.cs`, the XLEdge SingleLayer 11.1.0/11.1.2
worktrees, and the GLSense 11.1.0/11.1.1/11.1.2/floating-balance-configurator worktrees and main
checkout. OPEN - not changed (other branches/products; port after this one is confirmed in Excel).
Other per-cell UDFs (GetPeriod*, GetSegment*) still log 4+ lines per call; low volume in practice, left as is.

## 114. Every GLWaitWindow progress window now runs on one shared progress UI thread (17-Nov-2026, branch ribbon-compact, not committed)

**Report (user, after testing 112):** the Sheet/Book Refresh window now opens at once, but Reset Sheet's
window still opens late/freezes; every progress window should open immediately after its validations.
Same root cause as 112: the other 14 creation sites built GLWaitWindow on the main WPF dispatcher, which
is Excel's own thread, then ran their Excel work on that same thread (Reset: BalancesReset Dirty/Calculate).

**Fix:** new `Utilities\ProgressWindowHost.Show(cts, title?, message?)` - creates the window on ONE
long-lived background STA thread (started on first use, DPI context set like the main WPF thread),
shows it un-activated and asynchronously, returns null on failure (logged). Unlike 112's thread per window,
the thread does NOT stop when a window closes: a caller's late `await win.Dispatcher.InvokeAsync(RequestClose)`
(e.g. in a finally after Cancel already closed it) would otherwise be aborted and throw TaskCanceledException.
It is shut down on AppDomain.DomainUnload (hot reload / Excel exit; a thread blocked in Dispatcher.Run
would make AppDomain.Unload fail). All 15 sites use it: BalanceRefresh (replaces 112's per-window thread),
AddinEntry LedgerChanged + ResetBalances, BalanceHighlighter, CustomDrilldown, DD_BL, DD_EP, DD_FJE, DD_JL,
DD_SL, DrillCellHighlighter, RangeRefresher, RowVisibilityProcessor, PeriodsDiscoverer, SegmentDiscoverer.
Audit before moving: every later access in these files already goes through win.Dispatcher (directly or via
InitializeWaitWindowAsync/MessageWaitWindowAsync/SafelyClose*/DDDatatoWorksheet/SnapshotDialogHelper/
ShowConfirmToastAsync), none uses the window as an Owner or touches it from the main dispatcher.
Null-safety added where a site assumed creation never fails: AddinEntry LedgerChanged's message update,
DD_EP.UpdateProgressWindow. Reset now also shows "Resetting worksheet "<name>"." per sheet.

**Also (same report, item 2):** the JSON refresh said "Requesting balances for 1 worksheet(s)" on a 3-sheet
Book Refresh. Correct behaviour, misleading text: requests group each distinct balance under the FIRST
worksheet using it, and the test book's 3 sheets repeat the same 62,068 formulas (186,204 calls, 62,068
distinct) -> one request. Message now: "Requesting <distinct> balances for <formulas> formulas on <sheets>
worksheet(s). Repeated formulas are requested once. Sending N requests, up to 4 at a time." (the last two
parts only when they apply); progress "Balances received for x of N requests (last: worksheet 'S', n balances)";
debug line "RefreshPerf: J4 scope = ...". BalanceDto.CreateFromXllParameters no longer logs its per-call
"started" line inside BeginBatchLookupCache (62k useless lines per refresh; failures/counts still logged).

**Known limit (unchanged from 112):** the window stays owned by Excel's window, so Cancel clicks are handled
only when Excel's thread pumps again; painting/timer/step text are unaffected.

**Same-issue sweep:** `new GLWaitWindow` now appears only in ProgressWindowHost. Other windows created on the
main dispatcher are modal dialogs (ShowDialog: GLLogin, GLCubeDetails, configurators...) that run no Excel
work while open - not affected. FinalWorkingCode/XLEdge progress windows: OPEN, not checked in this change.
Status: builds; not yet tested in Excel.

## 115. Refresh responses saved to Temp again (17-Nov-2026, branch ribbon-compact, not committed)

User noticed refresh API responses no longer went to a file. Cause: the RefreshPerf work replaced the
file path's full inline "Server response data" log with a 2,000-char cap (full response lost), and the new
JSON path logged only sizes - both bypassed OISR-22830's `GLSense.Shared.LargeLogText.ToLogText`.
Fix: both now use it with Debug on (same rule as ApiHelper): over 100K chars -> full text in
`GLSense_Logs\Temp\<yyyyMMdd_HHmmss_fff>_sheet-balances_response.json` /
`..._sheet-balances-json_<n-N 'Sheet'>.json`, log keeps a 1,000-char preview + the path; timed as
"RefreshPerf: 4a2 / J4 ... save response to Temp (debug only)" so it's visible apart from server time.
A FAILED JSON request's response is logged as WARN (inline or saved) even with Debug off.
Sweep: every other API response log already goes through ApiHelper (LargeLogText) or Logger.LogRawJson
(LargeLogText) - no other bypass found. Files are kept 7 days (LargeLogText.CleanUp at add-in start);
an 89 MB response per worksheet per Debug run adds up quickly.
- 114 follow-up (user wording): the JSON refresh progress text is now per request, shown when that request
  starts: "Worksheet <i> of <N>[ (part p of q)]: Requesting <balances> balances for <formulas> formulas.
  Duplicate formulas are requested only once." (<formulas> = all formula cells those balances serve, across
  sheets; "Duplicate formulas are requested only once." removed per user), then "Balances received for <formulas> formulas."
  (one request) / "Balances received for x of N requests (last: worksheet 'S', n formulas)." (several).
- 114 follow-up (17-Nov 21:13): two Reloads after this change logged "AppDomain.Unload did not complete within
  5s" (no older logs left to say whether that predates it). A thread blocked in Dispatcher.Run can stall
  AppDomain.Unload, and the DomainUnload hook evidently isn't always enough, so the progress thread now
  stops itself: each window holds a lease until its operation's CancellationHelper is disposed (new
  `CancellationHelper.OnDisposed`; without a helper, until the window closes); 10 s after the last lease ends
  the thread shuts down, and the next Show starts a fresh one. Leasing on the helper, not the window, keeps a
  late `await win.Dispatcher.InvokeAsync(RequestClose)` after Cancel (window already closed, Excel still
  calculating) from hitting a stopped dispatcher. DD_JL never disposes its _ctsHelper, so a JL drilldown keeps
  the thread alive (old behaviour, safe). Verified outside Excel with the real GLWaitWindow (harness via
  reflection): 2 concurrent operations, late RequestClose after close, idle stop, fresh restart - all pass.
  Still to confirm in Excel: Reload no longer logs the unload timeout.

## 116. Cached balances shown as text when not logged in - number format looked reset to General (17-Nov-2026, branch ribbon-compact, not committed)

**Report (user):** balance cells lost their number format (showed as General) after inserting/deleting rows
or columns, or after F2+Enter - but only when NOT logged in; logged in, formats stayed. Log proof:
`GLSense_GetBalance [not logged in] ... -> '15964242.66'` (text) vs `[cache] ... -> 15964242.66` (number).
**Cause:** `UdfDispatcher.HandleNotLoggedIn` returns the cache entry's stored TEXT as-is; the logged-in cache
path (`HandleCachedResult`/`GetCachedFormulaResultOrError`) and the refresh path (PreComputedBalances) convert
it with `GetResultValue`. Excel shows a text result left-aligned and ignores the cell's number format. Any
recalculation while logged out (insert/delete shifting formulas, F2+Enter, F9...) triggered it.
**Fix:** `GetResultValue(HandleNotLoggedIn(...))` at the two numeric UDFs' call sites: GLSense_GetBalance and
GLSense_GetDailyRate (same bug). HandleNotLoggedIn itself is unchanged because GetSegmentDFF/GetAccountType
share it and must keep text (a DFF value like "001" must not become 1).
**Same-issue sweep:** every other cache read in UdfDispatcher already goes through GetResultValue
(GetCachedFormulaResultOrError, HandleCachedResult, BulkRefreshProcess PreComputedBalances). Text UDFs
(GetPeriod*, GetSegment*) return text by design. FinalWorkingCode/XLEdge not checked: OPEN.
Status: builds; not yet tested in Excel.

## 117. Snapshot (sheet/book) moved to the JSON path + faster, safer write into the copy (17-Nov-2026, branch ribbon-compact, not committed)

**Before:** SaveCopyAs to Temp -> File.Copy to the snapshot path -> zip -> upload the WHOLE workbook to
/sheet-balances -> server returns per cell inputFormula + balanceValue..balanceValue24 -> ExcelFormulaGenerator
(1-2 debug lines per cell) -> hidden Excel opens the copy -> ONE cross-process COM call per balance cell ->
RemoveGlSenseFormulasFastAsync -> delete other sheets (sheet snapshot) -> save.
**Now (BulkRefreshProcess.StartAsync):** snapshot S1 = SaveCopyAs straight to the snapshot file (no Temp copy, no
zip, no upload) -> the same JSON steps J1-J4 as Refresh (dedupe across sheets, one request per worksheet, 4 in
parallel, 100k split) -> J5 snapshot: per GetBalance cell `ExcelFormulaGenerator.BuildSnapshotCell(formula,
values)` (J1 records each cell's formula + its calls, snapshot only) -> step 5 in the hidden Excel:
`WriteSnapshotBalancesAsync` writes through `WriteCellsInBlocks` (cells merged into rectangles, one
Range.Formula = object[,] per rectangle; a rectangle Excel refuses, e.g. part of an array formula, falls back to
cell-by-cell and skips only failing cells, logged) -> RemoveGlSense... -> delete other sheets -> save.
Timers: "RefreshPerf: snapshot S1 save copy", "J5 build snapshot cell contents", "5a/5b/5c snapshot ...".
**Behaviour fixes riding along (all snapshot-only):**
- Arithmetic around a single balance call was dropped: =GetBalance(..)/1000 with no other references was written as
  the raw balance (server sends no "value", generator fell back to balanceValue) - same bug as server OISR-22530.
  BuildSnapshotCell keeps the formula with values whenever anything but a number is left.
- Values were written as strings (cell.Value = "123.45" - locale-dependent parse); now doubles.
- RemoveGlSenseFormulasFastAsync rewrote whole formula AREAS through ToTextArray, which prefixed "'" to EVERY
  entry: any ordinary formula sharing an area with a GLSense formula (e.g. =SUM next to GetPeriod) became text.
  Now only the GLSense cells are written (blocks); numeric/boolean results stay numbers (GetPeriodNum,
  GetDailyRate were text, ignoring the cell format - cf. 116), text stays text ("'"), errors -> "#GETTING_DATA"
  as before (all Value2 int error codes, not only #N/A). ToTextValue/ToTextArray deleted.
- The hidden instance's thread no longer calls into the user's Excel for the sheet name (_worksheetName captured).
- A balance cell with an unresolvable call (or no balance returned) shows "Click Refresh..." in the snapshot, with a
  WARN listing up to 5 cells (old path: whatever the server sent).
**Now unused (kept for rollback, delete once snapshot is confirmed):** Step_SaveAndZipWorkbook/
Step_UploadZipToServer/Step_ExtractZipFile/Step_BalancesToDataTable (+ BalancestoDTAsync's snapshot branch,
_snapshotJsonArray, ExcelFormulaGenerator.GenerateExcelOutput).
**Verified:** builds; BuildSnapshotCell 7/7 cases (single call, /1000, two calls, reference, _xll + E notation,
text balance, count mismatch). NOT verified: WriteCellsInBlocks / RemoveGlSense in Excel - a test process here
can't drive an out-of-process Excel via typed interop (TYPE_E_CANTLOADLIBRARY on _Application although the
typelib loads fine via oleaut32 from PowerShell; unresolved). First real check = the user's snapshot run.
**Same-issue sweep:** ToTextArray had no other callers. Known, left as is: ExcelFormulaGenerator.CleanFormula
strips every "@" (breaks Table[@Col] references kept in a snapshot formula); a sheet snapshot deletes the other
sheets after writing, so kept formulas referring to them become #REF! (unchanged from before).
- 117 follow-up (user's own spec of snapshot, 17-Nov): "copy the workbook, open it, refresh it (formulas
  recalculated), convert all GLSense formulas to values; Sheet = only that sheet kept, Book = all sheets kept".
  OpenXML editing without opening the workbook was tried by the user and corrupted files - keep the hidden Excel.
  Gap found vs that spec (also in the old code): the hidden instance runs Manual and never calculated, so formulas
  depending on balances (totals) kept stale values, and the file was saved in Manual mode. Added step
  "5d snapshot recalculate" as the LAST step (after GLSense formulas are values and other sheets deleted, so no
  GLSense UDF is evaluated): Application.Calculate() then Calculation = Automatic before Save.
- 117 follow-up 2: the 5d recalculate step was REMOVED again at the user's request - by design snapshot refreshes
  only the GLSense cells (dirty-cell calculation), never the whole sheet/workbook. Do not re-add it. (Known
  consequence, accepted: the hidden instance stays Manual, so ordinary formulas depending on balances keep the
  values the copy had, and the file is saved with the calc mode the hidden instance had.)

## 118. Snapshot progress window never appeared on the first snapshot after Excel starts (18-Nov-2026, branch ribbon-compact, not committed)

**Report (user):** first Sheet/Book Snapshot after opening a workbook: no progress window at all, only the
"Snapshot completed" message at the end; repeatable. After one Sheet Refresh (which shows its window) the snapshot
window appeared too. Log (00:04:58): window created + loaded, then ~60 ms later SnapshotDialogHelper hid it
(Visibility=Hidden) for the save dialog, before it had painted (no ContentRendered), and set it Visible after the
dialog - it never showed. GLWaitWindow is AllowsTransparency=True (a layered window); hidden before its first paint
it stays invisible when re-shown. "First time only" because the first window after Excel starts paints slowly
(cold JIT/resources); warm windows paint within the 60 ms, so hide/show worked.
**Fix (BalanceRefresh.RefreshBalancesInternalAsync):** order is now: saved check -> formulas exist -> broken links
-> snapshot save dialog -> THEN the progress window (shown once, never hidden). SnapshotDialogHelper gets a null
window, so its hide/show are no-ops. Same "validations before the window" order applied to
SubmitSnapshotInternalAsync (formulas exist + broken links before the window; the VCheck step stays after
because its confirm toast lives inside the window).
**Same-issue sweep:** PromptSnapshotAsync was the only code hiding/re-showing a progress window
(grep "Visibility = ...Hidden" / ".Hide()" - others are WebView/placeholder/inner panels). Other progress windows
are shown once and closed. Not tested in Excel yet.

## 119. Snapshot results verified; hidden Excel lingering after snapshot; unload timeout at Excel exit (18-Nov-2026, branch ribbon-compact, not committed)

**User's snapshot run (00:19, small test book):** Sheet 25.4 s / Book 28.8 s total incl. save dialog; JSON server
time 14-16 s (fixed per-request cost, 78-156 formulas); write 0.02-0.07 s (1 block per sheet), replace other
GLSense 0.06-0.10 s, failed 0, unresolved 0. Files checked (sheetSnapshot1/bookSnapshot1.xlsx in Temp): no GLSense
formula left; T(00) arithmetic kept and calculated (29838012.64/1000, -1500*(-100), x+SUM(10,20,30)); SUM totals
match the balances; calcMode=manual (accepted, see 117).
**Hidden Excel stayed in Task Manager:** the runner Save/Close/Quit'd in the try, then the finally closed the book
AGAIN (logged RPC_E_DISCONNECTED on every snapshot) and ran ONE GC pass; RCWs the snapshot steps leave to the
finalizer kept EXCEL.EXE alive. Fix (RunSnapshotInIsolatedExcelAsync): book closed + released once and nulled;
pid read from app.Hwnd (GetWindowThreadProcessId) before Quit; two GC passes; `EnsureIsolatedExcelExited(pid)`
waits 5 s, then ends that pid only if it still has no visible window (logged either way).
**Unload timeout at Excel exit (00:20:06):** Excel closed 5 s after the snapshot, while the progress UI thread was in
its 10 s idle window; the DomainUnload hook didn't stop it in time. Fix: `ProgressWindowHost.Shutdown()` (stops
the thread, joins up to 2 s) called from AddinEntry.Shutdown right after WpfAppManager.Shutdown (also Reload);
leases carry a generation so a release arriving after Shutdown doesn't corrupt the next thread's count (found by
the test). Harness 11/11 pass (incl. Shutdown while busy: 278-337 ms).
Not yet confirmed in Excel: process gone right after snapshot; no unload timeout on exit.
- 119 follow-up (00:37 run): the hidden Excel still didn't exit by itself - log "did not exit 5 s after Quit -
  ending it" - so it vanished only when the 5 s safety net killed it. Cause: objects taken from the hidden Excel
  and never released (app.Workbooks; workbook.Worksheets collections + foreach enumerators; sheet.Cells per cell
  access in WriteCellsInBlocks; formulaCells.Areas + enumerator). Fix: all released explicitly (indexed loops
  instead of foreach over Sheets/Areas; one Cells object per sheet in WriteCellsInBlocks). Safety net 5 s -> 3 s;
  the debug log now says how many ms after Quit it exited. Rule for this code: anything read from the hidden
  Excel's object model gets its own variable and a Marshal.ReleaseComObject.
- 119 follow-up 2 (10:51 run): still "did not exit 3 s after Quit - ending it". Measured with a VBScript-started
  Excel that holds NO references: it takes ~3 s to exit on this machine, because third-party COM add-ins load in
  automation instances (PDFMaker.OfficeAddin, TFCOfficeShim.Connect.16, VS15ExcelAdaptor = Connect True;
  GLSense.AddinModule = Connect False, i.e. GLSense does NOT load in the hidden instance). So the 3 s cutoff was
  killing a normally-exiting Excel mid-shutdown (risk to its settings files). Safety net now 10 s; the exit time is
  logged at INFO ("Snapshot: hidden Excel (pid N) exited X ms after Quit") so it shows without Debug. Expect ~3 s
  of EXCEL.EXE in Task Manager after a snapshot on machines with such add-ins - that is Excel's own shutdown.

## 120. GLSense tab "disappeared" after snapshots: the hidden Excel switched the add-in off (18-Nov-2026, branch ribbon-compact, not committed)

**Symptom (twice, 17-Nov ~22:05 and 18-Nov 10:51):** GLSense tab gone on the next Excel start;
HKCU\Software\Microsoft\Office\Excel\Addins\GLSense.AddinModule LoadBehavior 3 -> 2; no Resiliency/Disabled Items.
**Root cause, reproduced without GLSense code or any kill:** an Excel started from code (the snapshot's isolated
instance, or a plain VBScript CreateObject) does not load GLSense (registered CommandLineSafe=0 -> Connect=False),
and when that instance quits Office saves GLSense as not loaded: LoadBehavior 2. Probe: LoadBehavior 3 -> start
hidden Excel -> Quit -> 2. Pre-existing since snapshot uses an isolated instance; noticed now because snapshots were
run repeatedly. (My kills were not the cause.)
**Fix (RunSnapshotInIsolatedExcelAsync):** `ReadStartupExcelAddins()` (HKCU add-ins with LoadBehavior 3) before
the hidden Excel starts; `RestoreStartupExcelAddins()` after it has exited (EnsureIsolatedExcelExited) sets 3 back
for any of them that changed, with a WARN naming it. Verified end to end (harness calling the real helpers around a
script-started Excel: 3 -> 2 on exit -> 3 after restore; exit took 2,985 ms, matching 119's ~3 s).
**Open:** only HKCU registrations are covered; a per-machine (HKLM) install may get the same flip as an HKCU
override - check with an MSI install. Alternatives considered: CommandLineSafe=1 (GLSense would then load and log
in inside every hidden snapshot Excel - heavy), or opening the copy in the user's own instance (gives up the
isolation the snapshot design relies on).
- 120 follow-up: user's run 13:41 - "hidden Excel (pid 30848) exited 2471 ms after Quit" (on its own, no kill, no
  add-in restore needed). That line went back to LogDebug at the user's request (it was INFO).

## 121. GetNextSegment/GetPreviousSegment wrong for segment values with symbols ("~118") (18-Nov-2026, branch ribbon-compact, not committed)

**Report:** last segment value "~118": GLSense_GetNextSegment("~118") returned the FIRST value (1000) instead of
#GETTING_DATA; plain last values (T, E, 1900, 1DT) worked.
**Cause:** UdfDispatcher.GetFilteredSegments sorted with `.OrderBy(sv => sv.SegmentValue)` = culture comparison,
which puts symbols BEFORE digits/letters: "~118, 1000, 1100, ..., T" - so "~118" was first, Next = 1000 and
Previous = #GETTING_DATA. Fix: `StringComparer.Ordinal` (binary order: digits < capitals < lower case < "~", the
order the user expects and Oracle's default BINARY sort). Checked with the user's sample values: old order reproduces
Next(~118)=1000, new gives #GETTING_DATA and Previous(~118)=T.
Other segment functions (Desc, Enabled/Summary flag, DFF, AccountType) look the value up by exact match - a leading
"~" works there. Note: CleanSegmentValue still strips a TRAILING "~" and a leading "--" (GLSense markers), so a
real value like "118~" would be looked up as "118" - not reported, left as is.
**Same-issue sweep (OPEN):** FinalWorkingCode\GLSense\GLSenseExcelFunctions.cs:432 has the identical culture
OrderBy (same bug). SegmentSelectorViewModel.cs:525 (both codebases) sorts the picker list the same culture way, so
the picker shows "~118" first while Next/Previous now treat it as last - align if the user wants the picker in the
same order. Not yet tested in Excel.

## 122. Research: snapshot via OpenXML (edit the copy without opening Excel) - prototype verified, NOT integrated (18-Nov-2026)

User asked for a deep dive (their own earlier OpenXML attempt gave "corrupted / repaired, content lost").
Prototype: docs/perf/OxmlSnapshotPrototype.cs.txt (+ oxml_check_open.vbs, oxml_open_save_time.vbs). Plain
System.IO.Compression + text scan of each sheet part (no new dependency): cells without <f> copied byte for byte,
formula cells rebuilt as text. Verified by opening every output in a script-started hidden Excel with repair
detection (window caption "[Repaired]" + new %TEMP%\error*.xml repair log; an unrepairable file fails to open).
**Corruption causes found / handled:**
1. calcChain.xml still listing cells whose formula was removed -> Excel cannot open it (reproduced: "OPEN FAILED").
   Fix: delete xl/calcChain.xml + its workbook relationship + its [Content_Types] Override; Excel rebuilds it.
2. Shared formulas: dependents are <f t="shared" si="n"/> with NO text - a GLSense master's dependents must be
   converted too (tracked by si; masters precede dependents in document order). Non-GLSense shared groups
   (Sheet1 SUM D7:AB7, si=0) left intact - verified.
3. Cell type after removing <f>: t="str" (formula string) -> t="inlineStr" <is><t>; t="e" -> text "#GETTING_DATA"
   (same as the Excel path); bool -> t="b"; numbers -> plain <v> (InvariantCulture "R"). Style s= kept -> formats kept.
4. cm= (dynamic-array cell metadata) removed with the formula.
5. Sheet snapshot sheet deletion: workbook.xml <sheet>, its relationship, Content_Types Override, the part and its
   _rels; definedNames: sheet-scoped (localSheetId) names of deleted sheets dropped, others renumbered;
   workbookView activeTab -> 0, firstSheet removed. Ordinary formulas referring to a deleted sheet were turned
   into their cached VALUE (Excel's own delete makes them #REF!) - behaviour choice to confirm with the user.
6. Mixed GLSense formulas (=GetBalance()/1000) written as formula WITHOUT cached <v>: Excel calculated them on open
   (calc mode automatic) - not tested with the user's Excel in Manual mode.
**Results (all opened with repaired=False, 0 GLSense formulas left, formats kept):**
| file | OpenXML | hidden-Excel path |
| test.xlsx book (3 sheets, 241 formulas) | 0.14 s | ~1.7 s start/open + writes + save + ~2.5-3 s exit |
| test.xlsx sheet (keep Sheet1) | 0.09 s | same |
| HugeFormulas book (13.5 MB, 23 sheets, 1.44M GLSense formulas) | 24.7 s (cell rewrite 11.2 s, zip I/O rest) | 108 s just to start+open (32 s), save (58 s), exit - before writing anything |
| HugeFormulas sheet (keep Sheet1, 22 deleted) | 4.3 s | same ~108 s (opens the whole book) |
Also removes: the LoadBehavior 3->2 flip (120), the hidden EXCEL.EXE lifetime issues (119).
**Not covered yet (would need handling before shipping):** global defined names / print titles that refer to a
deleted sheet by NAME (would be invalid -> likely repair; must become #REF!), charts/pivots/tables on or referring
to deleted sheets (their parts are left unreferenced), table calculatedColumnFormula / conditional formatting /
data validation containing GLSense, files whose sheet XML uses a prefixed namespace (<x:c>) or a cell without
attributes ("<c>"), Manual-calc display of mixed formulas without <v>. Further speed: ZipArchive Update mode buffers
the whole package; streaming to a new archive and rewriting sheets in parallel would cut the 13 s zip part.

## 123. Snapshot now written with OpenXML (no hidden Excel); sheet snapshot keeps referenced sheets; segment values used as given (18-Nov-2026, branch ribbon-compact, not committed)

**User decision:** OpenXML takes over the snapshot write (research 122). Sheet snapshot should keep the other sheets
the snapshot sheet refers to ("only if not overload").
**New `Drilldowns\SnapshotOpenXml.cs`** (`Apply(path, balances, keepSheet, token)`), called from
BulkRefreshProcess.Step_FinalRefresh (timer "RefreshPerf: 5 snapshot write (OpenXML)"); writes a new package next
to the saved copy and swaps it in. Rules: see the file header. Key points beyond the prototype:
- Balances come from the JSON step per cell AND per call (J5 `BuildSnapshotBalances` -> `_snapshotBalances`); the
  mixed formula is rebuilt from the FILE's formula text (keeps `_xlfn.`/`_xll.` prefixes of other functions - the
  text Excel shows lacks them and would give #NAME?); negative literals wrapped in ( ).
- Shared GetBalance formulas (filled down): dependents (no text) take their own balance when the master is a single
  call; a mixed shared shape keeps its current value (can't rebuild without shifting references).
- Sheet snapshot keeps: the sheet + sheets referred to by kept sheets' formulas ('Name'! / Name! with a name-char
  boundary) + sheets reached through defined names used in those formulas (breadth-first). GetBalance cells on
  the extra sheets are NOT requested - they keep their current value (debug count "balance cells on referenced
  sheets -> current value"). Deleted sheets: part + its _rels + the parts it references (one level) + overrides;
  sheet-scoped names dropped/renumbered; names referring to a deleted sheet -> #REF!; activeTab = the snapshot
  sheet; tabSelected only on it.
- Removed (dead): RunSnapshotInIsolatedExcelAsync, WriteSnapshotBalancesAsync, RemoveGlSenseFormulasFastAsync,
  DeleteOtherSheetsIfWorksheetSnapshotAsync, WriteCellsInBlocks, EnsureIsolatedExcelExited, Read/Restore
  StartupExcelAddins (120's guard is unnecessary - no second Excel any more), ExcelFormulaGenerator.BuildSnapshotCell.
  Entries 117-120 describe the replaced hidden-Excel step.
**Verified (harness calling the real Apply on test2.xlsx = test.xlsx + H20='T(00)'!C3, H21=MyName (->T(01)), sheet
Extra + ExtraName + Extra print area, filled-down GetBalance C30:C33), each output opened in Excel: repaired=False
for sheet snapshot of Sheet1 (kept Sheet1, T(00), T(01); deleted Extra; ExtraName=#REF!; H20/H21 still correct),
sheet snapshot of T(01) (1 sheet), book snapshot (4 sheets; mixed =(-1500)*(-100) etc. calculated; C30:C33
shared dependents -> 555). Not yet run from the ribbon in Excel.
**Segment values (OISR-22901 follow-up, user: "anything in a string is text"):** UdfDispatcher
`ResolveSegmentValueText` - segment functions (Desc, Enabled/Summary flag, DFF, AccountType) look the value up
EXACTLY as given; only when that exact value doesn't exist are the GetBalance markers stripped (leading "--",
trailing "~", written by the Segment Values window). Values without a marker: no extra work. 8/8 cases pass
("118~", "--X" kept; "1000~", "--1000" stripped; "~118" unchanged). Next/Previous already compare all characters
by code (121). GetBalance segment ARGUMENTS still use the marker syntax (|, ',', ';', trailing ~, leading --) -
a real value containing those can't be told apart there; open for OISR-22901.
- 123 follow-up (user, 18-Nov): REVERTED "sheet snapshot keeps referenced sheets" - a kept referenced sheet would
  still hold live GLSense formulas, defeating the snapshot. Sheet snapshot keeps ONLY its sheet again (SheetsToKeep
  and helpers deleted). New instead: ordinary formulas on the kept sheet that refer to a deleted sheet get the
  reference replaced by #REF! and the cell's stored value set to the #REF! error (shared dependents follow their
  master) - what Excel's own delete produced on the old hidden-Excel path; left as is, Excel takes the unknown sheet
  for another workbook and asks for it on the next recalculation. Defined names referring to a deleted sheet ->
  #REF! (cells using them keep their last value until Excel recalculates, as after a manual delete).
  Verified: sheet snapshot of test2 Sheet1 -> only Sheet1, H20 "=#REF!" (#REF!), repaired=False; book snapshot
  unchanged, repaired=False.

## 124. Windows not owned by Excel (Alt+Tab / z-order); book snapshot progress text stuck on "Worksheet 1 of 3" (18-Nov-2026, branch ribbon-compact, not committed)

**Report:** with a GLSense window open (progress window and others), Alt+Tab listed it separately from Excel and
clicking Excel put Excel in front of it. Wanted: Excel and its GLSense windows behave as one set, everywhere.
**Cause:** BaseWindow set Excel as owner only `if (helper.Owner == IntPtr.Zero)`. For ShowInTaskbar="False"
windows (GLWaitWindow, GLMessageWindow, AttachmentsDialog, and everything shown with ShowInTaskbar=false from
AddinEntry/CommonFunctions/JournalAttachments) WPF has already set ITS OWN hidden window as owner (that's how it keeps
them off the taskbar), so the Excel owner was never set -> unowned by Excel. Also: the progress window is built on
its own thread, where reading Application.Hwnd is unreliable; the host's Reload picker / release history / reload
progress used the handle cached at ribbon load (not the active workbook's window in multi-workbook/SDI Excel).
**Fix:** BaseWindow.OnSourceInitialized + ShowDialog: owner = Excel window whenever the window has no WPF `Owner`
(a real WPF owner, e.g. WebView2PopupWindow's parent, is respected); debug log "[Window] owner = 0x.. (Excel
window 0x..)". New `BaseWindow.ExcelOwnerHandle`; ProgressWindowHost reads ServiceLocator.ExcelHandle (live
Application.Hwnd) on Excel's thread and passes it in. Host AddinModule.CurrentExcelHandle() (live Application.Hwnd,
cached fallback) for the three host windows. ConfiguratorPaneHost is a child of the task pane - not affected;
WindowLoadingPlaceholder (brief) not changed.
Note: an owned window stays with the workbook window that was active when it opened.
**Progress text:** with sheets repeating the same formulas, one request serves several sheets (de-duplication),
and the text said "Worksheet 1 of 3" for the whole ~2-min server wait. Now names every sheet the request's balances
serve: "Worksheets 1-3 of 3: Requesting 62,068 balances for 186,204 formulas." (`SheetsText`: runs collapsed,
max 6 items then "+n more"; 5/5 cases pass).
**Sheet snapshot "slower" (17:32 vs book 17:29, Debug off):** both sent ONE request for the same 62,068 balances;
server 2.80 min vs 2.17 min, client side ~0.7 min both incl. save dialog -> server variance, not the snapshot code.
Status: builds (v11.1.3_2026-11-18T17-42-15); ownership not yet checked in Excel.

## 125. Copy marquee missing after editing a cell referenced by GetBalance formulas - investigating (19-Nov-2026, branch ribbon-compact, not committed)

**Report:** Ctrl+C shows Excel's copy marquee normally, also after F2+Enter on a balance cell; but after editing a
cell that balance formulas REFER to (e.g. B1), Ctrl+C copies without showing the marquee.
**Ruled out (log 19-Nov 12:09-12:10, Debug on):** late async results - the B1 edit (12:10:12.54) triggered 78
GetBalance cache hits that all finished by 12:10:12.51/12:10:12.6; the copies came 1-10 s later with NO GLSense
activity at all (no cell writes, no ribbon refresh). GLSense handles no calculation events; SelectionChange only acts
when the Balance Configurator pane is visible.
**Diagnostic added:** host AddinModule.ExcelStateForLog() appends [calcState, calcMode, cutCopyMode, ready] to the
SheetSelectionChange / SheetChange debug lines (Debug only; read-only property reads). Hypothesis to check: after a
burst of async UDF results Excel still reports a calculation pending/in progress, which suppresses copy mode.
Next: user repro with Debug on (edit B1 -> select a cell -> Ctrl+C -> select another cell) and read the states.
- 125 update (19-Nov): reproduced by the user on FinalWorkingCode 11.1.2, AIP 11.1.2 and AIP 11.1.3 -> pre-existing.
  12:14 log: after the edit Excel reports cutCopyMode=xlCopy and calcState=xlDone - copy mode is ON, only the
  marquee isn't drawn; no GLSense code runs between edit and copy. Finding: Add-in Express
  ADXExcelFunctionDescriptor.IsMacro defaults to TRUE (read from AddinExpress.MSO.2005.dll), so every GLSense UDF is
  registered macro-sheet-equivalent ("#"); GetBalance calls back into Excel (xlfCaller via CallWorksheetFunction).
  EXPERIMENT built (v11.1.3_2026-11-19T13-07-29, ribbon-compact, registered): GLSenseExcelFunctions.Designer.cs
  adxExcelFunctionDescriptor16 (GetBalance) IsMacro = false. Check: marquee after editing a referenced cell, and
  that the debug line still shows cell=R?C? (xlfCaller works as a non-macro function). Revert or extend to the
  other UDFs depending on the result.
- 125 experiment RESULT (19-Nov 13:11): NEGATIVE. With GetBalance registered IsMacro=false the marquee still
  didn't appear after editing B1; only GetBalance recalculated on that edit (78 cache hits, cell=R?C? still correct,
  so xlfCaller works as a non-macro function); cutCopyMode=xlCopy afterwards. Macro-type registration is NOT the
  cause. Reverted (Designer.cs back to original; rebuilt v11.1.3_2026-11-19T13-12-38).
  Remaining lead: GetBalance is an ASYNCHRONOUS UDF (ADXExcelAsyncCallObject -> xlAsyncReturn); after an async
  recalculation triggered by a precedent edit, Excel keeps copy mode but doesn't draw the marquee; editing the balance
  cell itself is followed by a ribbon refresh (SetState LoggedIn), which may be what makes it draw again. To test:
  (a) built-in async function in plain Excel (e.g. STOCKHISTORY referring to a cell) - same symptom?;
  (b) after editing B1, click a ribbon tab / Alt then Esc, then Ctrl+C - marquee back?
- 125 (19-Nov 13:15): user checked a built-in async function in plain Excel (STOCKHISTORY referring to B1): the
  marquee DOES show after editing B1 -> not Excel's general async behaviour; GLSense-specific.
  EXPERIMENT 2 build (v11.1.3_2026-11-19T13-18-33): switches in the GetBalance host wrapper (GLSenseExcelFunctions.cs,
  MarqueeTestFlags, read once at load from %LOCALAPPDATA%\ORBIT\Excel_Logs\GLSense_Logs\marquee-test.txt, logged as
  WARN "MARQUEE EXPERIMENT active"): "constant" = ReturnResult(1.0) immediately (bare ADX async), "nocaller" = skip
  GetCellCallerAddress/xlfCaller, "inline" = CrossToExecuteUdf + ReturnResult on Excel's thread (no Task.Run).
  REMOVE the switches and the file after the investigation.

  RESULT: "constant" -> marquee shows (values 1). "inline" -> marquee shows with real values. Switches, the
  marquee-test.txt file and the ExcelStateForLog diagnostic are removed. Fix in 126.

## 126. Copy marquee fix: GetBalance returns on Excel's thread unless it needs the server (19-Nov-2026, branch ribbon-compact, not committed)

Root cause (from the 125 experiments): the GetBalance host wrapper always handed the work to Task.Run and called
asyncCallObject.ReturnResult from a background thread, even for a cache hit. When a referenced cell is edited, Excel
recalculates the dependent async formulas; results that come back from another thread leave Excel unable to draw the
Ctrl+C marquee afterwards (the copy itself still works; CutCopyMode stays xlCopy, calcState xlDone). Returning the same
result on Excel's thread (inside the UDF call) keeps the marquee. Plain-Excel async functions (STOCKHISTORY) are fine, and
so was a bare ReturnResult(1.0) - only the off-thread return breaks it. Present since the async rewrite (also in
FinalWorkingCode 11.1.2, which uses the same Task.Run pattern).

Fix:
- GLSenseExcelFunctions.GLSense_GetBalance: calls CrossToExecuteUdf on Excel's thread first, with an extra trailing
  arg (args[32] = true, "don't call the server"), and returns the result directly. Only if that returns
  UdfSentinels.NeedsServerCall does it repeat the call on Task.Run with args[32] = false (old behavior).
- UdfDispatcher.HandleGetBalance: in the single-refresh branch (the only route that calls the server), returns
  NeedsServerCall when args[32] is true. Cache / batch (PreComputedBalances lookup) / not logged in / ResetFormulas
  all run inline - they are dictionary lookups, no I/O. Log line unchanged (written once, by the call that does the work).
- GLSense.Contracts.UdfSentinels: NeedsServerCall + OnExcelThread constants (never reach Excel).
- Generalized the same day (user-confirmed fix): host helper ReturnAsyncResult(asyncCallObject, fn, args, errorValue)
  used by all 4 async UDFs. It appends UdfSentinels.OnExcelThread; UdfDispatcher.Execute strips it and sets a
  [ThreadStatic] _onExcelThread flag (so cache keys / arg indexes are unchanged); a handler that would call the server
  returns NeedsServerCall while the flag is set, and the helper repeats the call on Task.Run. GetBalance: single refresh
  only. GetSegmentDFF / GetAccountType / GetDailyRate: logged-in results always come from the server, so only their
  logged-out (cache) result is now returned on Excel's thread - after a server call the marquee can still be lost
  for those three (inherent: the value has to come back later). Their per-call debug line is written twice when logged
  in (inline probe + background call) - debug only.
- Cost: none for the common path (one cross-domain call, as before); a server call pays one extra cheap call.

Same-issue sweep:
- AIPowered: all 4 async UDFs covered (above). The 13 synchronous UDFs return inline already.
- FinalWorkingCode 11.1.2: GLSense_GetBalance ported (cache/batch returned inline, Task.Run only for single refresh);
  its DFF/AccountType/DailyRate already return the logged-out result inline. Build-verified. See its CLAUDE.md.
  FWC 11.1.0 / 11.1.1 / 11.1.3: same code, NOT ported (not requested). OPEN.
- XLEdge: not checked for async UDFs in this pass. OPEN.

## 127. Entries 112-126 ported from branch ribbon-compact to 11.1.3 (19-Nov-2026, not committed)

Both branches were at 8020571, so the ribbon-compact working-tree diff was applied as-is (git apply --check clean)
plus the 3 new files (BulkRefreshProcess.Json.cs, SnapshotOpenXml.cs, ProgressWindowHost.cs) and docs/perf.
Verified: every changed/new file identical to ribbon-compact (CR-insensitive compare), whole source tree identical
apart from ignored build output; full Rebuild of GLSense.sln (Debug) 0 errors, only the existing CS8602 warning
(SegmentDiscoverer.cs line 356, unchanged line).
Known limit (126): the host appends UdfSentinels.OnExcelThread to async UDF calls. If an OLDER GLSense.Addin.Core
release is loaded into this host (release history / reload source picker), its dispatcher doesn't strip it: async
UDFs then run fully on Excel's thread (live single refresh blocks Excel while the server answers) and
GLSense_GetDailyRate's cache key includes the marker. Host and Addin.Core from the same build are unaffected.
## 128. Ledger switch and Sheet/Book Refresh called Excel from a ThreadPool thread (threading audit, 20-Nov-2026, not committed)

Found by a six-area threading audit (loading, ribbon, ribbon actions, drilldowns/windows, Excel events/UDFs, COM
release). Same class as section 95: Excel COM from a ThreadPool (MTA) thread leaves cross-apartment proxies that can
keep EXCEL.EXE alive after close.
- **`AddinEntry.LedgerChanged`:** the whole body ran inside `Task.Run`, i.e. on a pool thread: `ActiveSheet.Cells.Clear()`,
  `UpdateRibbonAndSelectionForLedger` (RibSegS combo) and `RelaunchConfiguratorPaneIfVisible`. Its comment ("COM will
  marshal... safe") was the reasoning section 95 disproved. Now only `FillResponsibilitiesAsync` (HTTP + SQLite, no
  Excel) runs on a worker; the sheet clear and the ribbon/pane calls go through `WpfAppManager.InvokeOnWpfThread`
  (inline on Excel's thread, else synchronous Invoke; it rethrows, so the existing catch still shows the error).
- **`BulkRefreshProcess`:** `RefreshSheetAsync` read `sheet.Name` and `ReactivateOriginalSheet` read `_worksheet.Name`
  outside `RunExcelAsync`, from inside `RunLongRunningTask` (pool thread), on every Sheet/Book Refresh. Both reads now run
  inside `RunExcelAsync`.
- **Verified (VM, Debug build v11.1.3_2026-11-20T13-42-15, QA02, `ExcelSmoke\Tests\Threading-LedgerRefresh.ps1`):** pick
  cube "102 EBS to Blaze", switch IAS Reporting Vision Ops -> Vision Belgium, "Clear sheet?" Yes: sheet cleared, Segment
  combo refilled with Belgium's chart of accounts (6 segments). Sheet then Book Refresh on a saved 2-sheet book: both
  write-backs ran (RefreshPerf 5a-5d logged), values written, original sheet reactivated. No ERROR/Exception in the log;
  Excel exited 9.5 s after Quit.
- **Same-issue sweep (pattern: Excel COM or ribbon calls inside a `Task.Run` body / after `ConfigureAwait(false)`):** all
  46 `Task.Run` calls in GLSense.Addin.Core checked; the only other one near a ribbon call (`GLCubeDetails.LoadCubeLedgers`)
  already marshals via `Dispatcher.InvokeAsync`. Remaining audit findings (busy guard, RCW release in `SheetExistsAsync`,
  double-click login check, batch-cache overwrite, load hardening) are listed for later batches, not fixed here.
  FinalWorkingCode has no AppDomain/MTA split: its `PerformLedgerChangeAsync` Task.Run pattern was not changed.

## 129. JE-type (JED/JEDP/JEDU) formula reopened with blank Start/End dates in the Balance Configurator (OISR-22998)

- **Reported (QA02, 11.1.3-SNAPSHOT-5):** write a JEDU formula, select the cell: Start and End period (date) fields blank.
- **Log:** `InvalidOperationException: The calling thread cannot access this object` from
  `UpdateParameterSummary <- ValidateDates <- set_StartDateSelected <- ProcessBalanceTypeAndPeriod`, during
  `ReLoadConfigurator` (pane relaunch on selection change). The reload aborted right after Start Date, so both
  stayed blank (and every field after it - Currency, Actual Flag, Account Assignment - was never filled).
- **Cause:** `ProcessBalanceTypeAndPeriod`'s JED branch set `StartDateField`/`StartDateSelected`/`EndDate...` directly
  after `await` calls; the pane relaunch path has no dispatcher sync context, so it ran on a ThreadPool thread
  (same family as 2.4/2.5/21.2). The CTD and single-Period branches already went through `_dispatcher.InvokeAsync`.
- **Fix:** the JED start/end parsing moved inside the branch's existing `_dispatcher.InvokeAsync` block.
- **Same-issue sweep (pattern: field/date setters after an await outside the dispatcher in the formula re-hydration
  path):** every `StartDateSelected`/`EndDateSelected`/`SelectedPeriod` assignment in `GLConfiguratorViewModel.cs`:
  ResetWindowAsync (inside InvokeAsync), ProcessStartDate/EndDate (InvokeAsync), field-clear handler (UI event),
  ProcessPeriodPart (InvokeAsync). No other match. FinalWorkingCode: no AppDomain split, its awaits resume on Excel's
  thread (section 95) - not affected.
- **Status:** AIPowered 11.1.3, build-verified (Debug, unsigned). Not yet tested in Excel.

## 130. Insert LOVs / refresh diagnostic released Excel objects other code still held (K1/K2, threading audit, 24-Nov-2026)

Code commit `d22ab78` (branch threading-audit). Same class as section 34: .NET keeps one COM wrapper per
Excel object per AppDomain, so `FinalReleaseComObject` on an enumerated sheet/workbook detaches the same
wrapper every other holder of that object uses ("COM object that has been separated from its underlying RCW").
- **K1, `CommonFunctions.SheetExistsAsync`:** released every sheet it looped over. `GLLOVs.CreateLOVSheetAsync`
  then re-fetched the existing `<ledgerId>_LOV` sheet by name and got the detached wrapper, so a second
  Insert LOVs for the same ledger was at risk; a refresh/drilldown holding a sheet could also be hit. Removed.
- **K2, `CommonMethods.CanAccessWorksheet`:** released `ActiveWorkbook`. Removed; a missing sheet is now caught
  as `COMException` and returns false. Its only caller is the `Get_GLSense_MultiFormulas` diagnostic, so a
  missing sheet now skips that diagnostic instead of aborting the refresh (intended).
- **Verified (VM, Debug build v11.1.3_2026-11-20T15-31-10, QA02, `ExcelSmoke\Tests\Threading-LedgerRefresh.ps1`,
  run 22, 24-Nov):** Sheet + Book Refresh OK; Insert LOVs twice for the same ledger: run 1 created `1_LOV` (D5),
  run 2 reused the existing sheet (no new sheet created) and wrote D6; both "LOV copied successfully" with list
  validation (type 3) on the target cell. No ERROR/Exception/"separated" in the log; Excel exited 9 s after Quit.
  (Run 21 failed in the harness only: `Worksheets.Add()` puts the LOV sheet first, so the script read the wrong sheet.)
- **Same-issue sweep (pattern: `FinalReleaseComObject`/`SafeRelease` on an object the code did not create):**
  the remaining `SafeRelease` calls in `CommonMethods` (`rngFind`, `cell`) release ranges the method obtained
  itself and doesn't hand out - fine. Section 34 already removed the same pattern from `SegmentDiscoverer`.
  FinalWorkingCode not checked in this pass: OPEN.

## 131. Installer packaged an unsigned GLSense.dll (`OrbitGLSense.vdproj`)

(130 is reserved for the threading-audit K1/K2 entry.)

- **Found (23-Nov-2026)** while building the OISR-22975 test MSI: the `GLSense.dll` unpacked from the MSI
  (`msiexec /a`) was NotSigned. The 15-Nov-2026 MSI was the same.
- **Cause:** section 53 moved host DLL signing into the installer's PreBuildEvent, which signs
  `bin\Release\GLSense.dll`. The installer packages "Primary output from GLSense", which comes from
  `obj\Release\GLSense.dll` (hash of the MSI's copy = the obj copy). The adxloader files are fine: they're
  plain File entries from `bin\Release`.
- **Fix:** the PreBuildEvent also signs `$(ProjectDir)..\obj\Release\GLSense.dll`. Primary Output is kept (section 74).
- **Verified:** rebuilt MSI unpacked - GLSense.dll, GLSense.Contracts/Shared/Loader.Core Authenticode Valid and
  strong-name OK; adxloader files Valid.
- **Same-issue sweep (pattern: installer signs one copy, packages another):** the other packaged host files
  (Contracts/Shared/Loader.Core, signed by their own post-build in `bin\Release`, copied in) are Valid in the MSI;
  the Addin.Core zip is built from the signed `bin\Release` output. XLEdge's installer already signs
  `obj\Release\XLEdge.dll` and runs `verify-signed.ps1`; its 14-Nov-2026 MSI unpacked all Valid - not affected.
- **Build note:** a fresh worktree has no `adxloader*.GLSense.dll` in `GLSense\bin\Release`, so the installer fails
  pre-build validation; copy them from `GLSense\Loader\` first. A signed Release build needs an admin shell (the
  machine-wide strong-name key containers are only readable elevated).

## 132. Sheet/Book Refresh and Snapshot: gzip request and response on `/sheet-balances-json` (OISR-22975)

- **Why:** a 62,068-balance request is ~62 MB of JSON up and ~89 MB down; gzip makes it ~2-4 MB each way (ticket
  has the measurements). Mainly helps remote/VPN users; server calculation time is unchanged.
- **Change (`Drilldowns\BulkRefreshProcess.Json.cs` only):**
  - `CreateJsonHttpClient`: `AutomaticDecompression = GZip | Deflate` (sends `Accept-Encoding`, unzips the reply;
    a plain reply still works).
  - `SendJsonBatchAsync`: body serialized to UTF-8 bytes, gzipped (`CompressionLevel.Fastest`) and sent with
    `Content-Encoding: gzip` (new `Gzip`/`PostJsonAsync` helpers).
  - Fallback: HTTP 400/415 to a gzip request -> WARN, resend that request as plain JSON, and `_gzipRequests = false`
    for the rest of that refresh. A server without request decompression that answers anything else (e.g. 500)
    fails the refresh.
  - Debug log shows JSON and gzip size per request.
- **Server side:** needs the matching server change (request decompression on `/sheet-balances-json`, response
  compression), done by another engineer; not on any shared server yet.
- **To undo:** revert this commit - the request goes back to plain `StringContent` JSON with no Accept-Encoding.
- **Same-issue sweep:** `/sheet-balances-json` is the only call Sheet/Book Refresh and Snapshot make (the old
  `/sheet-balances` upload steps are dead code since `506a5e0`). Other API calls (`ApiHelper`) left uncompressed -
  not in scope. FinalWorkingCode still uses the old upload path - not changed.
- **Status:** committed before server confirmation, at the developer's request. Test MSI (23-Nov 22:39) built
  from this code; build-verified, MSI contents checked. Not yet tested against the engineer's server.

## 133. Buttons flicker / need several clicks after a display-scale change with Excel open (OISR-23017)

- **Reported (FinalWorkingCode 11.1.1, Mortenson, 150%):** hover flickered and buttons needed several clicks.
  Reproduced only when the display scale changes while Excel is open. Fixed there first (FinalWorkingCode
  `CLAUDE.md`, OISR-23017 section); this is the port.
- **Same root cause here:** WPF runs on Excel's own thread (`WpfAppManager.EnsureApplication` runs on the calling
  thread; it sets Per-Monitor-V2 once and leaves it, but Office switches the thread's DPI context back around every
  add-in call). The HWND is created in `ShowDialog()`/`Show()`, so windows came out System-aware at Excel's start-up DPI.
- **Changes:**
  - `BaseWindow.ShowDialog`: `base.ShowDialog()` runs inside `DpiAwarenessHelper.SetPerMonitorAware()`. Every
    `BaseWindow` dialog goes through it (GLMessageWindow, AttachmentsDialog, GLCubeDetails...). The non-modal
    `WebView2PopupWindow.Show()` and `WindowLoadingPlaceholder`'s one-time `Show()` are wrapped directly.
  - `DpiAwarenessHelper.EnableWpfPerMonitorScaling()` (`Switch.System.Windows.DoNotScaleForDpiChanges=false`) is
    called first in `AddinEntry.Initialize` (backstop in `WpfAppManager.EnsureApplication`), so WPF rescales the
    windows itself. `BaseWindow.WndProc` no longer handles `WM_DPICHANGED` (`AdjustForDpiChange`'s newDpi/96
    LayoutTransform would double-scale). It only refreshes the scale factor and re-fits afterwards.
  - Work area from the window's own monitor (`GetWorkAreaDip` -> `DpiAwarenessHelper.GetMonitorWorkAreaDip`) in
    place of the 5 `SystemParameters.WorkArea` uses. Excel's rect for centring is read under Per-Monitor-V2
    (`GetExcelRectPerMonitor`).
  - `DpiAwarenessHelper.LogIfDpiChanged`: one WARN line per scale change (`Display scale changed: 96 DPI (100%) ->
    144 DPI (150%), detected by <window>`), on `WM_DPICHANGED` and when a window opens.
  - `ExcelRefEditControl.xaml`: text centred vertically (`Padding="8,0"`), as in FinalWorkingCode.
- **Same-issue sweep:** every `Show()`/`ShowDialog()` in `GLSense.Addin.Core` checked. `ProgressWindowHost` runs
  its window on its own thread that stays Per-Monitor-V2 (Office never switches it), so it was left. **Not changed:**
  `ConfiguratorPaneHost` (Balance Configurator). Its WPF window is re-parented (`SetParent`/WS_CHILD) into the Add-in
  Express pane, and a child with a different DPI awareness from its parent can make `SetParent` fail. It needs its
  own fix and test.
  **Status: AIPowered `11.1.3` and `threading-audit`.** Compile-checked (unsigned); not run in Excel.
- **Section 81 diagnostics removed (25-Nov-2026, as in FinalWorkingCode 11.1.1):** the two always-on `LogInfo` lines in
  `BaseWindow.RestoreOwnerFocusOnClosed` (mouse capture held / cursor counter negative) and their `GetCapture`/`IsWindow`
  imports are gone; stale "LogInfo" comments in `GLLogin`/`GLDrilldownCustomization` corrected (those lines were
  already `LogDebug`). `ReleaseCapture()` and the bounded `ShowCursor(true)` loop are unchanged.

## 134. Long cube names: limit 25 characters, as in FinalWorkingCode 11.1.1 (OISR-22854)

- `RibbonController.TruncateCubeCaption` (from 9a00c07) cut the whole caption at 40 characters with a single "\u2026".
  Aligned with FinalWorkingCode 11.1.1 (user's call, 25-Nov-2026): only the cube name counts (the "Cube : " prefix is not
  counted); a name over 25 characters shows its first 25 characters (trailing space trimmed) + "...". The SuperTip still has
  the full caption; "Cube : Select Cube" keeps the default tooltip. Logic checked with a harness (25 chars unchanged,
  26 -> 25 + "...").
  **Status: AIPowered `11.1.3` and `threading-audit`.** Compile-checked (unsigned).

## 135. Balance Configurator pane: trimmed on the right, and wrong size after a display-scale change (OISR-23017)

- **Reproduced on an 11.1.3 Debug build (25-Nov-2026), before the fix:**
  - Fresh Excel at 100%, with Add-in Express's saved docking width narrow (`Right_SizeP` = 36000, about 480 px):
    the pane was cut off on the right (X, reference column, Insert/Close off-screen).
  - 100% -> 150% with the pane open: the content stayed at the 100% size, too small.
  - 150% -> 100% with the pane open: the content stayed at the 150% size, and the pane stuck at 952 px (its 150%
    minimum) with the right side cut off.
- **Causes, the same three as FinalWorkingCode 11.1.1 (its `CLAUDE.md` OISR-23017 section):**
  - Add-in Express saves the docking width when Excel closes, in
    `HKCU\Software\Microsoft\Office\Excel\Addins\ADXXLForm\Right_SizeP` (points x 100), and restores it after
    `ADXBeforeTaskPaneShow`. The form's forced minimum width then pushed the pane past the docking area.
  - The content window keeps its creation DPI. Re-parented as a child, it never gets `WM_DPICHANGED`.
  - `MinimumSize` stayed in the old DPI's pixels, because a docked pane gets no `DpiChanged`.
- **Fix:**
  - `ConfiguratorPaneHost.SyncContentScale` (core, on the content window's `SizeChanged`, which follows every pane
    resize): `LayoutTransform` = monitor DPI / WPF DPI, and `LogIfDpiChanged`. The window's DPI awareness is left
    alone, because `SetParent` between windows of different awareness can fail.
  - `GLConfiguratorPane` (host):
    - Monitor DPI is read under Per-Monitor-V2 (`GetMonitorDpi`).
    - No form minimum width (`ApplyDpiAwareSizing`, `SetBoundsCore`). The Resize and `RecomputeWidthBounds` clamps
      cap at the max only.
    - Resize re-applies the sizing when the DPI changed.
    - `QueueWidenIfNarrowerThanContent` widens the pane to the default width when it is narrower than the content,
      after `ADXAfterTaskPaneShow` and after a scale change.
    - The per-mouse-move `ADXSplitterMove` debug line is removed.
- **Verified (11.1.3 Debug, automated):**
  - Narrow saved width: "widening 478 -> 650", whole pane visible.
  - 100 -> 150: content scale 1.5, "widening 703 -> 975", whole pane visible, at the right size.
  - 150 -> 100: content scale 0.667, pane 735 px, whole pane visible.
  - Fresh 150%: unchanged, no rescale.
  - The WARN "Display scale changed" line is logged once per switch.
  **Status: AIPowered `11.1.3` and `threading-audit`.** This replaces the "ConfiguratorPaneHost not changed" note in 133.

## 136. Second long operation could start while one was running (C1 busy guard, threading audit, 24-Nov-2026; section 133 on threading-audit)

Refresh, reset, snapshot, drilldowns, discover, highlight and hide/unhide rows are started fire-and-forget from
`AddinEntry.OnRibbonAction` and share static fields (progress window, cancel token, worksheet). A second click while
one ran started another that overwrote them.
- **Fix:** `AddinEntry.RunExclusive(name, op)` (`Interlocked.CompareExchange` on `_operationRunning`, released in
  `finally`) wraps the 27 fire-and-forget long-operation dispatches in `OnRibbonAction` plus `GLExpandOptions`'
  `SegmentAction`. A refused click logs WARN `RunExclusive: '<name>' ignored` and shows "Another GLSense operation is
  still running. Please wait for it to finish, or cancel it, and try again."
- **Verified (VM, Debug build v11.1.3_2026-11-24T08-52-33, QA02, `ExcelSmoke\Tests\Threading-LedgerRefresh.ps1`,
  24-Nov):** Sheet + Book Refresh; Book Refresh then Sheet 0.8 s later -> message shown, WARN logged, Book Refresh
  finished; a following Sheet Refresh ran normally (guard released); Insert LOVs twice OK. No ERROR/Exception in the
  log; Excel exited 10 s after Quit.
- **Re-verified on 11.1.3 (25-Nov-2026, `99ce7dc`, runs 4-6):** second refresh refused with the message, guard released.
- **Same-issue sweep (pattern: fire-and-forget long operation with no re-entry guard):** all `_ =` dispatches in
  `OnRibbonAction` checked; Login/Logout/window-opening actions are modal or short and left out. Window-level guards

## 137. Logged-out double-click started a drilldown (E1, threading audit, 24-Nov-2026; section 134 on threading-audit)

- **Cause:** the host's `SheetBeforeDoubleClick` called `DrillDownsStart` without checking the login state, so
  a double-click while logged out could start a (precedents) drilldown instead of Excel's normal in-cell edit.
  FinalWorkingCode checks `IsLoginCompleted` first.
- **Fix (host `AddinModule.cs`, needs an MSI):** return before `DrillDownsStart` unless
  `_ribbonController.IsLoggedIn`.
- **Test:** `ExcelSmoke\Tests\Threading-LedgerRefresh.ps1` step 5 (logged-out double-click: no message, no new
  sheet).
- **Same-issue sweep (pattern: an Excel event starting server work while logged out):** `SheetFollowHyperlink`
  (journal attachments / full journal entry) checked; ribbon actions are disabled while logged out.
  FinalWorkingCode already has the check.
- **Status: VM-verified (25-Nov-2026, GLSense 11.1.3 `99ce7dc`, Debug v11.1.3_2026-11-25T11-57-44, QA02, runs 4 and 6 of
  `ExcelSmoke\Tests\Threading-LedgerRefresh.ps1`):** logged out, a double-click on a GetBalance cell entered Excel's
  in-cell edit (status bar "Cell Mode Edit"); no drilldown in the log, no message, no new sheet, formula intact.
  Host change: reaches users only through an MSI.

## 138. Batch refresh cached "Click Refresh..." over the last good balance (E7, threading audit, 24-Nov-2026; section 135 on threading-audit)

- **Cause:** `UdfDispatcher.HandleBatchCalculation` stored whatever `GetBatchResult` returned, including
  "Click Refresh..." for a formula the batch had no balance for. That overwrote the last good value in the
  formula cache, which the logged-out and cache paths then showed.
- **Fix:** don't cache the "Click Refresh..." result. The cell still shows it for that refresh.
- **Same-issue sweep (pattern: a "no data" result written into the formula cache):** `CacheResult` (single
  refresh) caches only a real server reply (a non-numeric reply is stored as empty, by design - the server
  answered); `UpdateFormulaCache` (Next/Previous segment) stores resolved output only. FinalWorkingCode not
  checked: OPEN.
- **Status:** build-verified (Debug, unsigned). **VM test added but the case was not reproduced** (25-Nov-2026, runs 5-6):
  after Book Refresh, Sheet2!B2 marked dirty and a Sheet Refresh of Sheet1 - the batch answered it with its balance (0),
  not "Click Refresh...", so the "don't cache Click Refresh..." path never ran. A full recalc kept 0 (no regression).
  Still needs a way to make the batch miss a formula that already has a cached balance.

## 139. Load hardening: bad staged zip, OnRibbonLoaded exceptions, GetTypes (L1/L3/L10, threading audit, 24-Nov-2026; section 136 on threading-audit)

- **L1, `UpdateBootstrapper.ResolveVersionToLoad` (Loader.Core):** a staged zip in `Manifest\` that failed to
  extract (corrupt, checksum mismatch, unreadable) returned null, so GLSense didn't load even with a good
  release installed. It is now logged (WARN) and the newest installed release from the catalog is used. The
  zip stays in `Manifest\`. The first-run seed path is unchanged (no catalog to fall back to).
- **L3, host `AddinModule_OnRibbonLoaded`:** no try/catch, so an exception went back to Office, which can
  disable the add-in. The body moved to `LoadOnRibbonLoaded`; the handler logs the exception and shows
  "GLSense could not start in this Excel session".
- **L10, `RemoteLoader.Create` (Loader.Core):** `asm.GetTypes()` throws `ReflectionTypeLoadException` if any
  type in GLSense.Addin.Core can't load. It now uses `asm.GetType("GLSense.Addin.Core.AddinEntry", true)` and
  checks that it implements `IGLSenseAddin`.
- **Delivery:** ship all three in the MSI. L3 is a host change; L1 runs from the GLSense.Loader.Core.dll the MSI
  installs next to GLSense.dll.
- **Same-issue sweep (pattern: an Office-facing host handler without try/catch):** `AddinBeginShutdown`
  already has one; ribbon OnClick handlers call into the core, which catches. Nothing else open.
- **Status: L1 VM-verified (25-Nov-2026, run 6, `ExcelSmoke\Tests\Threading-StagedZip.ps1`):** a manifest + corrupt zip
  staged for a newer release in `AddinCore\Manifest` -> ERROR "checksum mismatch", WARN "could not be used ... falling
  back to the newest installed release", and GLSense loaded (Login enabled, no "could not start"). **L3/L10:** every VM
  load in runs 1-6 started normally (no regression); their failure paths were not forced. L3 is a host change (MSI).

## 140. WpfAppManager left Excel's thread Per-Monitor-V2 (L8, threading audit, 25-Nov-2026)

- **Audit item L8**, first marked a false positive (the code comment said leaving it set was intentional).
  OISR-23017 (section 133) showed the comment's premise was wrong: `EnsureApplication` set Per-Monitor-V2 on Excel's
  thread and never restored it so that later windows would be Per-Monitor-V2. Office switches the thread's DPI
  context back around every add-in call, so it never held for those windows. All it did was leave Excel's own
  thread in a mode Excel did not set for the rest of that call.
- **Fix:** the context is set only while the WPF `Application`/Dispatcher starts (its hidden windows) and restored
  afterwards (`using`). Every window is created Per-Monitor-V2 where its HWND is made since OISR-23017:
  `BaseWindow.ShowDialog`, the WebView2 popup, `WindowLoadingPlaceholder`, and the progress window's own thread.
- **Same-issue sweep (pattern: thread DPI context changed without restoring it):** `SetPerMonitorAware()` call sites in
  GLSense.Addin.Core are all `using` scopes now, except `ProgressWindowHost` (its own dedicated thread, set once at
  thread start - correct). FinalWorkingCode `WpfAppManager` has the same unscoped call: not changed (11.1.1-11.1.3
  FinalWorkingCode were tested with it; OISR-23017 covers its windows the same way). OPEN for a later port.
- **Also:** E7 (section 138): two more VM attempts (dirty cell under manual calculation; a second workbook recalculated
  by another workbook's Book Refresh) - Excel recalculated the dirty cell at once through the cache path, so the batch
  never answered a cached formula with "Click Refresh...". The fix is a one-condition change, verified by review; no
  run showed a regression.
- **Status: VM-verified (25-Nov-2026, run 8, Debug v11.1.3_2026-11-25T14-15-04):** Threading-LedgerRefresh (login, cube,
  ledger switch, Sheet/Book Refresh, busy guard, Insert LOVs x2, E1) and Threading-StagedZip (restart, L1) PASS; no
  unexpected ERROR/Exception. Excel took 36.9 s to exit after the E1 step (in-cell edit was left open), 2.6 s at the end.

## 141. Balance Configurator flooded the log ("Not a legal OleAut date") and read numbers as dates (OISR-23022)

- **Reported (QA, new MSI, many-sheet workbook):** slow refresh, no response, black screen while testing. QA's
  `GLSense_Logs_25-Nov-2026.log` has 24,003 of its 27,779 lines as one WARN, `GetRangeValueSafe: failed to convert
  OADate to DateTime (falling back): Not a legal OleAut date.`, about 10,000 a minute (11:28-11:31) while the Balance
  Configurator was open.
- **Cause:** `GLConfiguratorViewModel.GetRangeValueSafe` read every number in a referenced cell as an Excel date
  (`DateTime.FromOADate`). A number outside Excel's date range, such as an account code like 11520000, threw. Each
  throw logged a WARN, and a WARN also flushes the log to disk. The function runs from `GetFieldValue`, which the
  field-state getters (`IsComboEnabled`/`IsRefEnabled`, Journal validation) call every time WPF re-reads them, so
  this was a hot loop on Excel's thread. Numbers inside the date range were wrong too: 1110 in an account
  reference came back as "1903-01-15".
- **Fix:** new `asDate` parameter. Only a date-type field (Start Date / End Date only; new `IsDateField`)
  converts a number, and only within Excel's date range (-657435 <= d < 2958466), so nothing throws. Every other
  number is returned as text. Callers: `GetFieldValue` and `OnRefEditTextChanged` pass `IsDateField(field)`;
  `ResolveSavedField` passes `asDate: true` for StartDate/EndDate. Balance type and account
  assignment keep the default. Date fields keep the same yyyy-MM-dd result. Period / End Period are text period names
  ("Jan-24") matched by name, not dates (developer, 25-Nov-2026), so a number there stays text. A date in a Period cell is the user's
  mistake and the reference stays invalid. Cell text is now trimmed (`GetRangeValueSafe` returns `s.Trim()`): single-value
  fields compared it untrimmed, so " Jan-24 " never matched; multi-value fields already trimmed each part.
- **Verified:** build. A .NET check of the conversion: 11520000 -> "11520000" (the old code throws exactly "Not a
  legal OleAut date."), 1110 -> "1110", 45306 as a date field -> "2024-01-15", 45306 otherwise -> "45306",
  "Jan-24" unchanged. Local Excel check (25-Nov-2026, Debug v11.1.3_2026-11-25T14-46-12, GA01, `ExcelSmoke/Tests/OISR-23022.ps1 -PaneOnly`):
  Balance Configurator open 60 s on a formula whose Activity is a cell holding 11520000 - 0 OADate warnings.
- **Same-issue sweep (pattern: number -> FromOADate without a range check, logged per call):** all `FromOADate`
  uses in both trees. `GLDailyRatesViewModel`/`GLPeriodByDateModel` try it only on date input and catch silently;
  `GLGetPeriodByDate` already has `TryFromOADate`; the date UDF helpers convert a date argument once per formula
  call. None of them loops. FinalWorkingCode's `GetRangeValueSafe` had the same flaw, fixed the same way.
- **Also in the ticket, not code:** QA's MSI predates the refresh changes (gzip OISR-22975, Excel-thread refresh,
  busy guard); refresh/drilldown timings are being measured on the current build.

## 142. GetBalance segment values with special characters: backslash/apostrophe changed, markers lost in the ";" form (OISR-22901)

- **Reported part (GetBalance, GLSense Online vs MSI):** QA's screenshots show the add-in correct for `!@#2`, `~118`
  and `11$9` (direct and by reference); GLSense Online shows #VALUE!/"Missing Segment value"/"No Data!!!". That part
  is on the Online side. Reviewing every add-in path that parses GetBalance arguments found three data errors:
  1. `BalanceDto.NormalizeStrings` (and the copy in `DD_BL`) ran `Regex.Unescape` on every argument: `100\200` ->
     `100`, `\118` -> `8`, `C:\1000` -> `C:@0`, and `A\B` threw, so that formula got no balance at all.
  2. The same function trimmed apostrophes at either end: `'118` -> `118`.
  3. All segments in one argument (`"01;--1000;1000~"`): `UdfDispatcher.NormalizeCombinedSegment` ran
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
- **Same-issue sweep (pattern: argument text rewritten before it is read):** FinalWorkingCode has the same three
  (fixed the same way in 11.1.1/11.1.2/11.1.3). Still open, in the formula-text parser `ClsFormulaParser` used by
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

## 143. Progress windows said "Creating balance dto..." while the server took 13 minutes (OISR-23022)

- **Seen (QA02, 26-Nov-2026):** a Balances drilldown showed "Creating balance dto..." for 13 minutes. The DTO is
  built in milliseconds; inside it `BalanceDto.EnsureLedgerDataLoaded` fetched `/ledger-setup-data` for the
  formula's ledger and the server did not answer. Users read that as GLSense being slow.
- **Fix:** every server request now says so where the user is looking.
  - `ProgressWindowHost` remembers the progress window shown last (cleared on Closed) and `ReportStep(message)` sets
    its step text; `AppOverlay` remembers the busy overlay that is up and `ReportStep` also sets that overlay's
    step line (under the window's own message - Login, Cube details, Process window...). No window/overlay: no-op.
  - `ApiHelper.ServerAPI` (all drilldowns, ledger/segment/period fetches, login, cube, jobs, UDF single refresh):
    "Waiting for the server: <endpoint>..." before sending, "Receiving the server's response: <endpoint>..." once
    the headers are in, "Response received from the server: <endpoint>." after the body (endpoint = last URL
    segment, "ledger-setup-data" -> "ledger setup data"). `HttpUploadFileAsync` (snapshot As Job): same three.
  - Requests outside ApiHelper: job output downloads (`GLSubmittedJobsViewModel`, both paths - the busy step then
    shows "Downloading: n MB"), journal attachment download, old zip upload ("Uploading the workbook and waiting
    for the server..."), Sheet/Book Refresh JSON ("...: waiting for the server to return n balances for m
    formulas."). `GLAbout`'s version check has no progress UI - unchanged.
  - `DD_BL`: "Creating balance dto..." -> "Preparing the balance request...".
- **Verified:** build; QA02 Balances drilldown on QA's Sheet3!J13 (ledger-setup-data for ledgerId 1 still pending):
  the window showed "Waiting for the server: ledger setup data..." at 3 min (screenshot), Excel answered in <= 168 ms.
- **Open (same run):** ApiHelper's 5-minute HttpClient.Timeout did not end that request in 13 minutes, and Cancel
  cannot interrupt a stalled response read (no token passed to the read). Fix proposed, not made.

## 144. Drilldown "hung" on ledger-setup-data: sync-over-async deadlock on Excel's thread (OISR-23022)

- **Seen (QA02, 26-Nov-2026):** Balances drilldown on a formula whose ledger ("Vision Operations (USA)", ledgerId 1)
  had no SEGMENTS rows in the local SQLite cache: `/ledger-setup-data?ledgerId=1` sent, then nothing - no response,
  no 5-minute timeout, no error - for 8 to 13+ minutes. The same request from the cube window answered in 0.7 s,
  and once the cube window had cached the ledger the drilldown finished in 24 s (it skips the fetch).
- **Root cause:** `BalanceDto.EnsureLedgerDataLoaded` blocked its caller with
  `FillResponsibilitiesAsync(...).GetAwaiter().GetResult()`. For a drilldown the caller is Excel's thread, which is
  also the WPF dispatcher thread; `ApiHelper.ExecuteApiCall` (`await SendRequestAsync`) and
  `ApiOperationHelper.ExecuteWithRetry` (`await apiCall`) had no `ConfigureAwait(false)`, so their continuations were
  posted back to that blocked thread: the response (and the timeout's cancellation) could never be processed.
  Excel still answered outside COM calls (a blocked STA wait pumps COM), so it looked alive.
- **Fix:** `EnsureLedgerDataLoaded` runs the fetch with `Task.Run(...)` (its continuation only writes SQLite - same
  pattern as `LoadSegmentValues`); `ConfigureAwait(false)` on those awaits in ApiHelper/ApiOperationHelper (callers
  that await ServerAPI still resume on their own context).
- **Verified (QA02):** ledger-1 cache cleared, default ledger selected: the Balances drilldown fetched ledger 1 and
  finished in 10 s (2,808 rows); was 8+ min hang on the same setup before the fix.
- **Sweep (sync-over-async on a server call):** UdfDispatcher's `.GetAwaiter().GetResult()` calls run inside the
  host's Task.Run (no context); `LoadSegmentValues/LoadSegments`, `DD_BL` 744, `SegmentDiscoverer` 1358 use
  Task.Run + Wait. No other blocking wait on Excel's thread found.
- **Also measured (same run, current build):** Balances to Journals 47,754 rows: server 12.5 s, writing rows 8 s,
  per-row "View Full Journal Entry" hyperlinks 4 min 12 s (Hyperlinks.Add ~5.3 ms each in-process; reading values
  once/building addresses locally did not help in-process - out-of-process it was 2.2x). Balances to Sub-Ledgers
  (CTD Jan-08~Dec-09, account 1000): server 5 min to first byte, 318 MB JSON in 52 s, 119,613 rows x ~104 columns;
  Excel memory 1.3 -> 5.0 GB (response held as one string, then parsed and copied), still formatting after 13 min.
  `JavaDateConv` posted a progress message per date value (95,508 for the journal drilldown) - now once.
## 145. "View Full Journal Entry" links: 4 minutes of hyperlinks replaced by link-styled cells + double-click (OISR-23022)
- **Seen (QA02, 26-Nov-2026):** Balances to Journals, 47,754 rows: one `Hyperlinks.Add` per row took 4 min 12 s, and a
  sheet holds at most 66,530 hyperlinks. HYPERLINK formulas were rejected (a link back to its own cell is a circular
  reference, and that many formulas add calculation).
- **Fix:** `DDDatatoWorksheet.ApplyFullJournalEntryHyperlinks` now only calls `StyleAsLink(range)` (underline +
  colour 0xC16305) on the VIEW_FULL_JOURNAL_ENTRY column; the SUBLEDGER_DRILL_DOWN column gets the same style (its
  blue was showing differently). The host's `AddinModule.ResolveDrilldownType` returns "JE" for a double-click on a
  non-empty cell under a VIEW_FULL_JOURNAL_ENTRY header (row 4 or 5, data row > 5, drilldown sheet) - checked before
  the journals -> subledger rule - and `AddinEntry.RunDrilldownByExternalAddress` runs `DrilldownFje` for "JE", so it
  is a drilldown like the others (no event handler). The old early double-click block was removed.
  `JavaDateConv` posts its progress message once instead of per date value.
- **Verified:** 47,754 rows: links step 310 s -> 13-18 s in total for the sheet; double-click opens the full journal
  entry (checked by hand on QA02).
- **Same-issue sweep (per-row Hyperlinks.Add):** attachments and custom drilldown keep real hyperlinks (few rows) via
  the shared `AddSelfHyperlinks` helper; no other per-row link loop found.
## 146. Post-login add-in update check (login -> update check -> broadcast message)
- **Request:** after a successful login, before the broadcast message, check the server for a newer GLSense release
  and ask "Add-in updates are available... Do you wish to reload the add-in?". Yes = download the newest, log out,
  reload; No = carry on. Any failure of the check is only logged - it never stops the login.
- **Change:** `GLLogin.SuccessCube` (after `Close()`) calls `PostLoginUpdateCheck.Run` instead of posting the broadcast.
  It asks the host on a background thread (`IRibbonController.FindNewerAddinRelease`, 10 s) and then, on Excel's
  thread, shows the prompt and the broadcast. The host (`AddinModule.FindNewerAddinRelease`, `OnlineUpdateCheck`)
  reads the release index (`/rest/secure/orbit-addons/manifests?type=glsense`; 404 = no updates), keeps released
  entries newer (release date) than the loaded one, and remembers the newest. `ReloadToNewerAddinRelease` is posted
  to Excel's thread (the core's stack must unwind first, OISR-22874), downloads with a progress window, checks it is
  the same build, then `ReloadAddinCore` (open-window confirm, logout, reload). A failed download: one message, the
  current version stays. Only the add-in the user logged into checks (a synced login does not).
  An older host without the two members: MissingMethodException is caught and logged; the broadcast follows.
- **XLEdge:** same flow in BusinessLayers 11.1.3 (ADXExcelTaskPane1.CheckForAddinUpdateAsync, contract 6).
- **Both add-ins installed (follow-up, 26-Nov-2026):** the add-in the user logged into owns the one prompt and checks
  both at the same time (10 s each): `IRibbonController.FindNewerPartnerAddinRelease` -> the host looks the other add-in
  up on Excel's thread (COMAddIns, as the login sync does) and calls its public `CheckAddinUpdate(url, token, timeout)`
  late-bound - the other add-in judges its own release (loaded version, history, contract). Both have updates:
  "Update both" / "Update GLSense only" / "Not now" (GLMessageWindow button captions); one: the Yes/No prompt with
  that product's name. `ReloadToNewerAddinRelease(includePartner)` posts: the other add-in's public `ReloadAddinUpdate()`
  first (synchronous - its download and reload, its logout logs both out), then this one - never both at once.
  Missing, disabled or older other add-in, or its check failed: logged, single-product prompt. Downloads happen per
  add-in just before its reload (not both up front), so a failed second download leaves the first one updated.
- **Verified:** builds. Not yet run in Excel.
## 147. Server waits written to the log; PeriodDataService ledger fetch off the UI thread (OISR-23022 follow-up)
- **Seen (developer log, 25-Nov-2026, GLSense 11.1.3 released 23-Nov):** Balances to Journals on a ledger with no cached
  SEGMENTS: `BalanceDto.EnsureLedgerDataLoaded` sent ledger-setup-data (ledgerId 650) and the log ends there - no
  response, no error, and no 5-minute timeout. That is the deadlock of entry 144 (fixed after that build): the
  response's continuation was queued to the blocked Excel thread, so even the timeout never got logged. Nothing in
  the log said whether the add-in or the server was waiting, so the server side and the MSI side blamed each other.
- **Change (logging):** `ApiHelper.ServerWait` - while a request is open, "Still waiting for the server: <endpoint> -
  no response from the server yet / the server answered HTTP n after x s, still receiving its response, after N s
  (<url>)" every 30 s as WARN (written without debug mode); then "Server timing: <endpoint> - HTTP n, server's first
  answer after x s, response complete after y s, n chars" (INFO above 10 s, else DEBUG). The first-answer mark runs on
  a ConfigureAwait(false) continuation, so it reflects the network even when the calling thread is busy. Used by
  `ServerAPI` (all drilldowns, ledger/segment/period fetches, login, cube, jobs, UDF), `HttpUploadFileAsync`, the sheet
  refresh (`sheet-balances-json`) and the old zip refresh (`sheet-balances`). A 5-minute HttpClient timeout is now logged
  as "The server did not answer <endpoint> within 5 minutes" instead of "API call cancelled".
- **Change (same deadlock, sweep):** `PeriodDataService.EnsureLedgerDataLoaded` / `EnsurePeriodDataLoaded` blocked their
  caller on FillResponsibilitiesAsync; `GLLOVs` calls it directly on its UI thread. Now `Task.Run(...)` as in BalanceDto.
- **Same-issue sweep:** FinalWorkingCode (11.1.1/11.1.2/11.1.3) has the same blocking `EnsureLedgerDataLoaded` in
  `Models\BalanceDtoModel.cs` and `Service\PeriodDataService.cs`, and its ApiHelper awaits lacked ConfigureAwait(false) -
  fixed there the same way, with the same ServerWait logging (its CLAUDE.md, same date).
- **Verified:** builds. Not yet run in Excel.

## 148. Reload Add-in Online list without release notes (OISR-23048, 27-Nov-2026)
- **Problem:** OISR-22872 (section 106) removed notes from Version History only; Reload -> Online still showed a NOTES
  grid column and a `Notes:` line in the details panel.
- **Fix:** `GLReloadSourcePicker.xaml` drops the NOTES column (STATUS fills the width) and the `Notes:` row (rows below
  renumbered); `GLReloadSourcePicker.xaml.cs` no longer fills `TxtDetailNotes`; `OnlineReleaseRow.Notes` and its
  assignment in `OnlineReleaseClassifier` removed. The manifest still carries `notes`.
- **Same in XLEdge 11.1.3** (AIPoweredXLEdge.md, OISR-23048), which also now shows this window's online-check messages.
- **Verified:** Debug build (devenv, signed) loaded in Excel by the developer on 27-Nov-2026 for XLEdge; GLSense built.

## 149. "No cubes assigned" message now carries troubleshooting steps (OISR-23041, 30-Nov-2026)
- **Problem:** a user with no cube access saw only `No cubes assigned to user "X"` and raised an SR each time. The
  server (orbitbootapp PR #1157) now answers `/finance-cubes` with `status: success`, an empty `records` list and the
  troubleshooting text in `msg`, but `GLLogin.GetDataFromApi` only read `msg` when `status` was `failed`.
- **Fix:** `GLLogin.xaml.cs` - new `GetNoCubesMessage(response)`: for a success response with an empty `records`
  array it returns the server's `msg`, or the built-in `NoCubesGuidanceMessage` (same wording) when `msg` is blank
  (servers without the PR). `GetDataFromApi` uses it when `IsValidCubeResponse` fails; any other failure (HTML,
  unauthorized, bad status) keeps the old text. Shown through the existing `ShowErrorAndCloseAsync` overlay.
- **Scope:** AIPowered 11.1.3; ported to FinalWorkingCode 11.1.3 on 01-Dec-2026 (3fa2ad4). The VB add-in (the ticket
  screenshot is VB's `MsgDisplay`, `AddinModule.vb`) is not changed.
- **Same-issue sweep:** every `finance-cubes` caller in AIPowered - only `AddinEntry.LoginFromXLEdge` besides GLLogin;
  it logs and shows nothing to the user (like VB's `LoginFromEdge`), so left as is.
- **Verified:** `GLSense.Addin.Core` builds (`/p:SignAssembly=false`, the known pfx import issue). Not yet run in Excel.

## 150. Journal line attribute filter for balances (OISR-23074, 07-Dec-2026; POC on `11.1.3_POC`, released on `11.1.3`)
- **Request:** customer POC; GLSense Online already filters balances by journal line attributes (GL_JE_LINES DFF,
  OISR-23075). Bring the same to the add-in. Spec from the OISR-23074 comment.
- **Formula:** the filter is the last `GLSense_GetBalance` argument after the segments (was always `""`):
  `ATTRIBUTE<n>=value` joined by `|`, n 1..20, case-insensitive, no attribute twice, no `|` or `"` in a value. It can be
  a quoted text, a bare cell holding the whole filter (`$H$25`), or a concatenation (`"ATTRIBUTE1="&$B$2&"|ATTRIBUTE3=TX"`).
  Text that does not start with ATTRIBUTE is not a filter. The server reads the filter only from `inputFormula`.
- **Changes:**
  - `ledger-setup-data` `journalLineAttributes` -> new `JOURNALLINEATTRIBUTES` table (`SQLiteHelper`; filled and cleared
    by `LedgerDataRepository`, filterable ATTRIBUTE1..20 only); `DataRepository.GetJournalLineAttributes` (falls back to
    ATTRIBUTE1..20 when the cube lists none). Models in `LedgerQueryModels.cs` / `PeriodModels.cs`.
  - New `Helpers\JournalLineAttributeFilter.cs` (parse/validate/join, formula argument <-> text, `BuildInputFormula`).
  - `BalanceDto.CreateFromXllParameters(..., filterOverride)`: a filtered balance gets `inputFormula` =
    `GLSENSE_GETBALANCE(...)` with the resolved filter last. Drilldown (`AddBalanceFromParameters`) evaluates the raw
    last argument with `Worksheet.Evaluate` (the formula parser reads `|`/`$` as references). Unfiltered requests unchanged.
  - JSON refresh (`BulkRefreshProcess.Json`): uses that `inputFormula` when set (the 31-argument padded text would bury
    the filter); otherwise the old text.
  - `UdfDispatcher.BuildGetBalanceKey`: in the `;` form the filter sits in the 2nd segment slot and was overwritten by
    the split; it is now kept right after the last segment.
  - `DD_JL`: row token fields 15+ sent unchanged as `journalLineAttributeFilter` (null for a 14-field token).
  - Balance Configurator: Journal Line Attributes row (text, open button, clear button, whole-filter cell reference),
    read back from an existing formula (index 12 when the segments are one account reference, else 11 + segment count),
    validated on Ok, written as the last argument. New `Views\GLJournalLineAttributes.xaml(.cs)` (BaseWindow,
    IWarningHost so its reference boxes work): value or reference per attribute, blocks the balance cell itself.
- **Same-issue sweep:** every place that builds a GetBalance request (single refresh, JSON refresh, balance drilldown,
  UDF key) is covered above. First done in FinalWorkingCode 11.1.2 (commit 4959312; branch deleted at the user's
  request - the POC belongs here). That window lacked IWarningHost.
- **Open:** a cube using all 20 segments has no slot for the filter; server error text and the new drilldown columns
  not checked; not run in Excel (needs a cube with DFF data).
- **Verified:** `GLSense.Addin.Core` builds (BuildProjectReferences=false with dependency outputs copied from 11.1.3 -
  the known pfx import issue); no new warnings. Reflection on the built DLL: parse errors and messages,
  `FindInArguments`, `BuildInputFormula`, and `BuildGetBalanceKey` for `01;--1000;2000~` + filter ->
  `01 / --1000 / 2000~ / ATTRIBUTE1=AGENCY`.
- **Off-screen render check (07-Dec-2026):** both windows rendered from the built DLL with sample data. It found two bugs in the
  new window, both fixed: `CompactCombo` targets `SuggestAppendComboBox` (a plain ComboBox threw a XamlParseException on
  open, so the list now uses `SuggestAppendComboBox` and shows the value code), and BaseWindow's auto-size cut the list
  to 1-2 rows (MinHeight 300 -> 480).
- **Follow-up (user):** the configurator's open button uses the hand pointer like Account Assignment(s) (both icons 16 px).
  In the window, an attribute with values in ledger setup data gets a dropdown; one without values gets a text box.
- **Follow-up (user):** the row now uses the Account Assignment(s) box itself (`GLAccountsRef`, read-only text with the hand and
  eraser inside): its `EditRequested` opens `GLJournalLineAttributes`. `GLAccountsRef` got optional tooltip-wording properties
  (`ToolTipTitle`, `EmptyText`, `HintText`, `EditTitle`/`EditDescription`, `ClearTitle`/`ClearDescription`; defaults are
  the account wording, so Account Assignment is unchanged). The filter text is now entered through the window, not typed.
- **Coworker report (POC MSI): values picked in the attributes window did not reach the configurator on Ok.** Cause:
  `SuggestAppendComboBox` writes a picked list item into its inner text box under its internal-update flag, so its `Text`
  property (bound to the row's `Value`) never changes - only typed text does. `Value` stayed empty and Ok wrote an empty
  filter. Fix: the row's new `SelectedValue` (the `Values` entry matching `Value`) is bound to `SelectedItem`; a pick sets
  `Value`, and an existing value preselects its item on open. Verified with a harness on the built DLL (real `ShowDialog`):
  prefill `ATTRIBUTE1=AGENCY|ATTRIBUTE3='Sheet1'!`$B`$2|ATTRIBUTE7=FED` shown, list picks GENERAL/ST + typed ATTRIBUTE2, Ok ->
  `ATTRIBUTE1=GENERAL|ATTRIBUTE2=G-2024-117|ATTRIBUTE3='Sheet1'!`$B`$2|ATTRIBUTE7=ST`, and the configurator box (hosted in a
  shown window) shows it. Same-issue sweep: no other `SuggestAppendComboBox` in Views binds `Text` without `SelectedItem`.
- **Follow-up (customer): Journal Source, Journal Category and Journal Line Attributes are grouped in a "Journal Parameters"
  expander (`JournalParametersExpander`, same `BlueCircleExpanderStyle` as Saved Configurations), collapsed by default.
  The rows stay inside the shared-size scope, so their labels line up with the rest. Rendered collapsed and expanded.
- **Follow-up (ticket comment 07-Dec, GLSense Online behaviour):** the section opens by itself when the loaded formula has a
  Journal Source, Journal Category or Journal Line Attributes, and is closed for a new balance (`ResetWindowAsync`) or a formula
  without them. New VM `IsJournalParametersExpanded` (TwoWay to the expander), set at the end of `ApplyFormulaParamsAsync` from
  `HasJournalParameters()`; an invalid filter on Ok opens it before the warning. Verified hosted in a window on the built DLL.

## 151. Version History grid: values not under their headers (OISR-22872 QA follow-up, 07-Dec-2026, branch `11.1.3`)

- **QA (03-Dec):** values were not aligned under the column headers and had no space before them.
- **Cause:** `GLReleaseHistoryBrowser`'s cell style sets `Padding="10,0"`, but the default `DataGridCell` template ignores
  Padding, so the text started at the cell edge while the header text starts 10px in. `GLReloadSourcePicker` had already
  fixed this with a 10px margin on its cell text style; Version History never got it.
- **Fix:** `TrimmedCellTextStyle` gets `Margin="10,0"` (same as the picker), and the STATUS header is centered to match the
  centered RUNNING pill. Rendered with sample rows from the built GLSense.dll: values line up with their headers.
- **Same-issue sweep:** only these two windows style `DataGridCell` padding in AIPowered; the picker was already right.
  XLEdge's Version History window is not in this repo and was not checked.
- This is in GLSense.dll (not Addin.Core), so it ships with the MSI, not a core-only update.

## 152. Balance drilldown on combination-string formulas; blank account failed the sheet refresh (OISR-22982 QA follow-up, 08-Dec-2026, branch `11.1.3`)

- **QA (08-Dec):** Balance drilldown failed on formulas whose segments are one combination string (`;;~118,1000;;`).
  Not special-character related: in the VM every `;;...;;` formula failed, plain `;;1000,1100;;` too (HTTP 500).
- **Cause 1 (`Models\BalanceDtoModel.cs`):** drilldown passes the 13 formula arguments (refresh pads to 32).
  `ProcessSegmentsBasedOnFirstValue` read `Math.Min(segment count, argument count)` pieces of the combination string -
  2 here, both empty - so the request had no `segments`. Fix: a combination string is read for all segments.
- **Cause 2 (`Drilldowns\DD_BL.cs`):** `ExtractAccountValue` indexed `funcValues[11 + accountIndex]` unchecked; a formula
  with fewer segment arguments than the account's position (`1000|1110`) threw ArgumentOutOfRange. Fix: empty when the
  slot isn't there; the title skips an empty account. `FetchDrilldownDataAsync` now logs the request body (debug).
- **Cause 3 (`Drilldowns\BulkRefreshProcess.Json.cs`):** a balance with no segment values (blank account argument) made
  the server reject the whole sheet's refresh (HTTP 400 "balSegments is null"). Fix: such a balance is left out of the
  request and logged ("has no segment values - not sent"); its cell shows "Click Refresh...".
- **Verified (VM, QA's workbook, cube "102 EBS to Blaze"):** `;;1000,1100,1110,1400;;`, `;;~118,1000;;`, `;;11$9,1000;;`,
  `;;!@#2,1000;;` and QA's F12 drill down (HTTP 200, 133-row sheet); `1000|1110` / `~118|1110` no longer crash ("No
  Balance drilldown exists"); with a blank-account formula on the sheet, the refresh succeeds and that cell shows
  "Click Refresh...". Test: ExcelSmoke `Tests\OISR-22982.ps1`.
- **Same-issue sweep:** `CreateFromXllParameters` is also used by `UdfDispatcher` (padded arguments) and `DataRepository`
  - not affected. FinalWorkingCode 11.1.1/11.1.2/11.1.3 had causes 1-2 (fixed; 11.1.3 also cause 3, the others have no
  JSON refresh). XLEdge has no such code.

## 153. Drilldown sheet used range ran out to column XEZ (OISR-23106, 09-Dec-2026, branch `11.1.3`)

- **Reported:** a drilldown sheet with data up to column Z showed every column as in use (tiny horizontal scroll bar).
- **Cause:** the sheet-name marker was written to `XEZ5` (`AppConstants.DrilldownSheetMarkerCellAddress`), column 16,380.
- **Fix (`GLSense.Addin.Core` only, same as FinalWorkingCode):** the marker is now in `G1`
  (`LegacyDrilldownSheetMarkerCellAddress` = `XEZ5` kept for reading). `DDDatatoWorksheet.StoreWorksheetMarker` clears
  `XEZ5` and re-reads `UsedRange` (old sheets are cleaned when drilled into again), writes `G1`, and `HideWorksheetMarker`
  sets G1's font to its fill colour (white without fill); `FinalizeSheet` re-applies it after the header band.
  `GetWorksheetMarkerValue` reads `G1`, then `XEZ5`.
- **Host left unchanged (DLL-only release):** `GLSense\AddinModule.GetDrilldownSheetMarkerValue` still reads `XEZ5`. It
  is only a fallback after the A1 title ("Balances Drilldown" / "Journals Drilldown"), which GLSense always writes, so
  the ribbon/double-click drilldown type is still recognised. Port the G1-then-XEZ5 read there with the next host change.
- **Verified:** build. FinalWorkingCode 11.1.1 (identical logic) Excel-verified on QA's workbook: old `special_BL_G9`
  (`A1:XEZ15`) re-drilled -> `XEZ5` empty, hidden G1 marker, used range `A1:AD14`.

## 154. #CALC! after changing a referenced cell; Live Calc only from the Balance Configurator (OISR-23100, 09-Dec-2026, branch `11.1.3`)

- **Reported (Mortenson):** changing YTD to PTD in a referenced cell turned balance cells to `#CALC!`; after a Range
  refresh some cells kept values, others showed `#CALC!`.
- **Cause:** `RangeRefresher.RefreshFormulaCells` set `AppState.SingleRefresh` (the ribbon Live Calc flag) and only reset
  it on an exception, so after any Range refresh every recalculation went to the server, one request per cell, with the
  ribbon still showing Live Calc off. `UdfDispatcher.HandleGetBalance` also read the flag again on the host's background
  repeat of the call, i.e. whatever value it had by then.
- **Rule (developer):** Live Calc is honoured only when the Balance Configurator writes a formula. Excel recalculation,
  Calculate Now and Sheet/Book/Range refresh never look at it. Sheet/Book -> batch; Range refresh -> server; Configurator
  OK with Live Calc -> server; anything else -> cache, else "Click Refresh...".
- **Fix (`GLSense.Addin.Core` only, DLL-only release):** new `AppState.ForceServerBalance`, set around each cell's
  `Dirty()/Calculate()` in `RangeRefresher` and around `rng.Formula = ...` in `GLConfiguratorViewModel.WriteFormulaToCell`
  (from `SingleRefresh`); both reset in `finally`. `RangeRefresher` no longer touches `SingleRefresh`. In `HandleGetBalance`
  the decision is made on Excel's thread (host's `OnExcelThread` call): with `ForceServerBalance` on it records the
  cell + formula in `AppState.PendingServerFetches` and returns `NeedsServerCall`; the host's background repeat goes to the
  server only if it takes that entry (`TakePendingServerFetch`, counted), otherwise batch/cache as before.
- **Same-issue sweep:** `SingleRefresh` is otherwise only set by `AddinEntry` ("SingleRefreshToggled") and reset on
  logout. Other async UDFs (daily rate, account type, segment DFF) always call the server and don't use Live Calc.
  FinalWorkingCode 11.1.1/11.1.2/11.1.3 fixed the same way (its fix log, OISR-23100).
- **Verified:** build; pending-count logic by a small harness. FinalWorkingCode 11.1.1 VM run (576 cells): no `#CALC!`,
  0 server calls on recalcs after a Range refresh and with Live Calc ticked. AIPowered not run in Excel.

## 155. Balance Configurator blank in the second workbook's window (OISR-23122, 10-Dec-2026, branch `11.1.3`)

- **Reported (QA02, 11.1.3-SNAPSHOT-54):** Balance Configurator open in one workbook, then opened in a second workbook:
  one of the two panes showed a blank white area.
- **Cause:** Excel (SDI) gets one `GLConfiguratorPane` per window, but `ConfiguratorPaneHost` kept one configurator
  window per process. The second pane's `HandleCreated` got the same handle (QA log: `CreateContent: existing window
  found, reusing handle`) and `EmbedContent` re-parented it into the second pane, leaving the first one empty.
  FinalWorkingCode creates a `GLBalanceConfigurator` per pane, so it never had this.
- **Fix (`Views\ConfiguratorPaneHost.cs` only, DLL-only release):** a list of configurators (window, content, handle,
  DPI scale). `CreateContent` reuses only one not embedded in a live pane (`GetParent` = 0), otherwise creates a new one.
  `Relaunch` / `ResetReference` / `HasSavedConfigurationSelected` act on the one whose pane is in the active Excel
  window (`GetAncestor(GA_ROOT)` = live `ServiceLocator.ExcelHandle`), falling back to the newest with a debug line.
  Destroyed windows (workbook window closed) are dropped; `Close` closes all. `SyncContentScale` is per configurator.
- **Reference box (developer follow-up):** `GlobalStateViewModel.ReferenceText` is one value for every pane, so after
  switching workbooks it still showed the cell selected in the other workbook (and Insert would write there).
  `AddinEntry.OnExcelEvent("WorkbookActivate")` now calls `ConfiguratorPaneHost.ResetReference()` (no-op without a
  configurator), so the Reference follows the active workbook's active cell. Verified: A1 in workbook 1, B1 in
  workbook 2, back to workbook 1 -> Reference `'Sheet1'!$A$1`. Not covered: two windows of the same workbook
  (New Window) - the host doesn't forward WindowActivate.
- **Same-issue sweep (pattern: one embedded content window shared by per-window task panes):** XLEdge 11.1.3 already
  creates content per pane (`CreateTaskPaneContent(key)`); FinalWorkingCode one control per pane. Other
  `ConfiguratorPaneHost` statics (`ResetCellReference`, `GlobalStateViewModel`) checked - shared state, see above.
- **Verified (local, hot reload via Reload > Offline of v11.1.3_2026-12-10T17-11-12, QA02, cube 102 EBS to Blaze,
  `ExcelSmoke\Tests\OISR-23122.ps1`):** two new workbooks, Balance opened in each: log `configurators: 2`, both panes
  show the configurator (screenshots), also after switching back. Selecting a GetBalance cell in workbook 2 reloaded
  only workbook 2's pane (YTD / Jan-08 / 1000); workbook 1's kept its defaults. No errors, no fallback lines.
  The script's UIA presence check reports False (the re-parented window isn't in the workbook window's UIA tree);
  judge by screenshots.

## 156. Drilldown sheet names: long source sheet names cut off the drill info (14-Dec-2026, branch `11.1.3`, not committed)

- **Problem:** `SanitizeSheetName` keeps the first 29 characters, so with a long source sheet name the end of
  `{sheet}_{type}_{cell}[ +]` was lost: the cell address, the ` +` marker, and sometimes the type code. Drilldowns from
  different cells then shared one sheet name.
- **Fix (`GLSense.Addin.Core` only, DLL-only release):** new `CommonFunctions.BuildDrilldownSheetName(source, suffix)`.
  The suffix stays whole; only the source sheet part is shortened to `29 - suffix.Length` (trailing space trimmed).
  If the suffix alone is longer than 29, it falls back to the old right-end cut. Used by DD_BL, DD_JL, DD_SL and DD_FJE.
  DD_SL's now-unused `NormalizeWorksheetName` was removed. `SanitizeSheetName` itself is unchanged (SegmentDiscoverer uses it).
- **Effect on existing sheets:** a sheet created under the old rule isn't reused when its long-named source is drilled
  again: one new sheet per cell, once.
- **Verified:** build (Debug, unsigned). Reflection on the DLL: `Consolidated Balance Sheet` + `_BL_F12` ->
  `Consolidated Balance S_BL_F12`; `+ _BL_AB1234 +` -> `Consolidated Bala_BL_AB1234 +`; short names unchanged;
  illegal characters replaced. Not run in Excel.
- **Same-issue sweep (pattern: drilldown sheet name built as source + suffix and cut from the right):** every
  `SanitizeSheetName` caller: the four drilldowns above (fixed); `DDDatatoWorksheet.PrepareWorksheet` re-sanitizes an
  already <= 29-char name (no-op); `SegmentDiscoverer` names aren't drilldown names (left). Custom drilldown and
  submitted jobs take the name from the consolidated object, which these builders produce. FinalWorkingCode
  11.1.3: ported (14-Dec-2026, build-verified; committed after VM testing). 11.1.1/11.1.2: OPEN, not ported.

## 157. FinalWorkingCode 11.1.3 parity check (14-Dec-2026)

Every entry here was checked against FWC 11.1.3's code. Missing and now ported there (see its CLAUDE.md "Parity port
from AIPowered 11.1.3"): 121 (ordinal segment order), 123 (segment values used as given), 116 (GetDailyRate logged out),
24.4 (default currency ledger), 140 (DPI context scoped), 156 (drilldown sheet names). Not applicable: 30 (no
SafeCheckBoxTemplate in FWC). Still open in both: segment picker list sort (121 note). VM-verified and committed in FWC 11.1.3 on 15-Dec-2026.
- **Follow-up (same day), code-level audit:** all shared files compared in code; FWC 11.1.3 received the items listed in its
  CLAUDE.md "Parity port from AIPowered 11.1.3, part 2". In AIPowered itself: the Segment window Hierarchy list now sorts by
  character code (`SegmentSelectorViewModel`), matching the value list (SQLite binary) and Next/Previous. Found while
  comparing, open here: the host un-presses RibDebug on logout while `AppState.Reset` keeps `DebugLogs` (FWC fixed by showing
  `DebugLogs`; AIP's fix is in the host, needs an MSI); `DD_JL` hard-codes "JL" when writing the sheet where FWC passes
  `_ddType` (BLDD_SL/BLDD_UF via the journal path); the `ShowConfirmToastAsync` thread note above.

## 158. Installer-aware updates: reload vs. reinstall the MSI (14-Dec-2026, branch `11.1.3`)

- **Why:** QA couldn't tell when a fix needs a full MSI reinstall and when Reload is enough. Every DLL zip is a whole
  Addin.Core build, so the newest compatible zip always brings every earlier fix. The only real question is whether the
  zip was built for the installed MSI. Design: `docs/superpowers/specs/2026-12-14-installer-aware-updates-design.md`.
  Plan: `docs/superpowers/plans/2026-12-14-installer-aware-updates.md`.
- **How:**
  - `GLSenseSharedVersion.cs`: `[assembly: AssemblyMetadata("InstallerRelease", "yyyy-MM-dd")]`, bumped on every MSI
    release (same day as `orbit-artifacts.xml` `<release_date>`), never for a DLL-only release (DEPLOYMENT.md step 3).
  - `post_build.cmd` writes that date into every manifest.json as `requiresInstaller`.
  - Host `InstallerRequirement` (`GLSense\Views`) reads it from the raw index or manifest JSON, not `VersionInfo` (which
    crosses the AppDomain boundary). `GLSense.Shared.InstallerRelease.Read(assembly)` reads the attribute.
  - Missing or unparseable `requiresInstaller` means no requirement (all zips from before this change).
  - Post-login check (`OnlineUpdateCheck.Decide`): if a newer released zip needs a later MSI than the installed one, the
    core shows "A new GLSense installer is available (released dd-MMM-yyyy)... install it" and offers no GLSense reload.
    Otherwise the newest newer zip gets the existing reload prompt. New contract member
    `IRibbonController.GetRequiredInstaller()`; an older host throws MissingMethodException, which is caught and skipped.
    An XLEdge update is still offered on its own.
  - Reload window: such rows show "Needs installer of dd-MMM-yyyy", disabled and unticked, with one warning line.
    Offline refuses such a manifest.
- **Verified:** solution builds (Debug, unsigned); `GLSense\Tests\InstallerRequirementCheck.ps1` 26/26 (parsing,
  `Apply`, `Decide` incl. a mixed list); Debug manifest has `"requiresInstaller": "2026-12-11"`. Not run in Excel.
- **Open:**
  - `InstallerRelease` is 2026-12-11, a placeholder. Set it to the real date of the MSI that ships this.
  - Hosts installed before that MSI don't read `requiresInstaller`. Everyone installs that MSI once, and until then a
    zip that needs a newer host must not be `release: true`.
  - When XLEdge owns the post-login prompt, a GLSense release that needs an installer gives XLEdge nothing to show.
    XLEdge needs the same port.
  - Version History browser is not filtered.
- **Same-issue sweep (pattern: a release offered without checking it fits the installed host):** every place that
  offers a release: post-login check, Reload Online, Reload Offline (all covered). Version History only lists releases
  already on this machine (left as is, see Open). FinalWorkingCode has no hot reload. XLEdge: OPEN (separate port).

- **Follow-up (same day, OISR-23149):**
  - Ticket OISR-23149 ("Install and Hot Reload") now describes the feature for QA, and the commits carry its key.
  - XLEdge port done (XLEdge `73cf3b0`/`834e6cc`, no contract change). XLEdge's own shell shows its installer message,
    also when GLSense owns the post-login prompt.
  - Still open here: when XLEdge owns the prompt, GLSense's `CheckAddinUpdate` returns null for a GLSense release that
    needs an installer, so no GLSense installer message is shown in that case.
  - DEPLOYMENT.md now covers `InstallerRelease` for both add-ins.

## 159. Version History Remove confirmation couldn't be closed with X; Reload button renamed (OISR-23112, 14-Dec-2026, branch `11.1.3`)

- **Reported (QA02):** in Version History, Remove asks for confirmation, and its title-bar X did nothing.
- **Cause:** a Windows message box with only Yes/No buttons disables its close button: no Cancel answer means no X.
  Confirmed with a test: WM_CLOSE leaves a Yes/No box open, and closes an OK/Cancel box with Cancel.
- **Fix (host, GLSense.dll - needs an MSI):**
  - `GLReleaseHistoryBrowser.BtnRemove_Click`: OK/Cancel, default Cancel.
  - The Remove tooltip now says the version is removed from this computer only, stays on the server, and can be
    downloaded again from Reload Add-in > Online.
- **Point 2 of the ticket:** the Reload window's Online button "Fetch Selected & Reload" is now "Download & Reload"
  (with the ticked count). It downloads the ticked versions and then reloads, so the name says both.
  - QA suggested "Fetch Available & Download"; not used, because the button downloads only the ticked versions and also
    reloads.
  - Tooltip, step-log lines and identifiers renamed to match (`BtnDownloadAndReload`, `UpdateDownloadButtonState`,
    `CompleteOnlineDownload`).
- **Same-issue sweep (pattern: Yes/No message box, so its X can't close it):**
  - host `AddinModule.ConfirmOpenWindowsOkToProceed` ("windows still open, reload anyway?", WinForms Yes/No): same
    problem, now OK/Cancel.
  - Core prompts use `GLMessageWindow`, whose own X button works for every button set - not affected.
  - XLEdge Version History: OPEN, part of the XLEdge port.
- **Verified:** solution builds (Debug, unsigned); WM_CLOSE test above. Not run in Excel.
- **Release-notes truncation (found building the 14-Dec MSI):** `post_build.cmd` set `MANIFEST_NOTES` unquoted, so the
  "&" in "Download & Reload" ran as a cmd operator and cut the manifest notes off at "Download". The notes line now turns
  "&" into "and" and drops `< > | ^` before the `set`. Same-issue sweep: XLEdge builds its manifest in PowerShell
  (`post_build.ps1`) and kept the "&" intact; ReleaseNotes line 1 is the only user text a build script puts through cmd.

## 160. Strong-name keys: GLSense `.pfx` -> `.snk` with the same keys, so builds need no admin shell (14-Dec-2026, branch `11.1.3`)

- **Problem:** `GLSense.Contracts` / `GLSense.Shared` / `GLSense.Loader.Core` were signed with password-protected `.pfx`
  keys. MSBuild needs them imported into a key container. On this machine the containers are machine-wide, so every
  build outside an elevated shell failed with `MSB3325`/`MSB3321`, and each Release build waited for the developer.
- **Fix (developer-approved, keys committed):**
  - The developer ran `D:\VM-Stage\convert-glsense-pfx-to-snk.ps1`, which asked for each password and exported the
    same RSA key pair to `<project>.snk`.
  - The three csproj files point to the `.snk` files, and the `.pfx` files are removed (still in git history).
  - XLEdge and the GLSense host already used `.snk`, so both add-ins now work the same way.
- **Identity unchanged:** each `.snk`'s public key token equals the token in the 14-Dec signed Release DLLs (Contracts
  `fdc254f1bdbcd01c`, Shared `324b977a7497a120`, Loader.Core `431ebe50962d6aee`). So existing installs, cores in
  Version History, and new builds still load each other.
- **Verified:** full `GLSense.sln` rebuild in a non-elevated shell, strong-name signing on: 0 errors, same tokens,
  `sn -vf` OK.
- **Docs:** DEPLOYMENT.md "Keys and certificates (build machine)" says where each comes from:
  - `.snk` files in the repo;
  - DigiCert KeyLocker Tools plus the user's `SM_*` environment variables for Authenticode (no secret values listed).
  Both work in a normal or an elevated shell run as the same user.
- **Trade-off (accepted):** the private strong-name keys are in the repo without a password, as XLEdge's already were.
  Publisher trust still comes from the DigiCert Authenticode signature, which is unchanged.

## 161. Account Assignment reference holding a range rejected as "not found" (OISR-23133, 15-Dec-2026, branch `11.1.3`)

- **Reported (QA02, after the first analysis):** in the Account Assignments window, a cell reference holding `~118|1140`
  for Account showed `'~118|1140' not found in segment 'Account'.` (log 15-Dec 12:43:48). The original D9/E9 difference
  was the formula form (D9 had one reference for all segments without `;`), answered on the ticket.
- **Cause:** `SegmentSelectorViewModel.ValidateAndApplyReferenceValue` (section 26.5) looked up each `,` piece as one exact
  value and ignored the markers the window itself writes: `a|b` (range), leading `--` (exclude / NOT BETWEEN), trailing `~`
  (non-summary).
- **Fix:** new `FindUnknownReferenceValues` splits each piece on `|` and checks each bound as given (keeps real values like
  `~118`), then without a leading `--`, then also without a trailing `~`. The warning names only unknown bounds;
  `seg.Value` keeps the original text, so the right grid shows the range.
- **Same-issue sweep (pattern: reference value checked as one exact value, ignoring segment markers):** the other
  reference validators (`PeriodsDiscoverer`, date view models) only see periods/dates (section 104). FinalWorkingCode:
  the same method exists only in the uncommitted 11.1.3 parity port - fixed there; 11.1.1/11.1.2 don't validate the
  referenced cell at all.
- **Status:** build-verified; harness on the compiled DLLs (both trees): `~118|1140`, `--1000|--2000`, `--1000`, `1000~`,
  `~118`, `--~118`, `1000,1100|1140` accepted; `9999|1140` -> `9999`; `abc` -> `abc`. Not run in Excel.

## 162. Every server with an ECDSA certificate rejected by the certificate check (orbpgqa / PostgreSQL QA, 16-Dec-2026, branch `11.1.3`)

- **Seen:** login to `https://orbpgqa.orbit8.com/reporting` (new PostgreSQL-based QA server) failed on the first REST
  call after the browser login (`finance-cubes`): `Fatal TLS validation exception: System.NotSupportedException: The
  certificate key algorithm is not supported. at PublicKey.get_Key() at StrictCertificateValidator.IsStrongCertificate`.
  No chain or policy errors were logged, so Windows trusted the certificate (Let's Encrypt Root YE -> YE2 ->
  orbpgqa.orbit8.com, "X9.62 ECDSA Signature with SHA-384" per the developer's screenshot).
- **Cause:** `IsStrongCertificate` read `cert.PublicKey.Key`, which on .NET Framework supports only RSA/DSA keys and
  throws for an EC key; the validator's catch turned that into a rejection. Any ECDSA-certificate server failed.
- **Scope:** every call to the server, not only login - the validator is on every GLSense HttpClient: `ApiHelper`
  (login, cubes, ledgers, segments, periods, drilldowns, uploads), Sheet/Book Refresh and Snapshot (JSON and zip), job
  logs/outputs (`GLSubmittedJobsViewModel`), journal attachments, About. The loader's update download (`UpdateManager`)
  uses its own client and was not affected.
- **Fix (`Helpers\StrictCertificateValidator.cs`):** key read with `GetRSAPublicKey()` / `GetECDsaPublicKey()`; accept
  RSA >= 2048 bits or ECDSA >= 256 bits, reject every other key type (DSA was let through before). Chain, revocation,
  server-authentication EKU and the MD5/SHA-1 signature rule are unchanged; any exception still rejects. The rejection
  line now names the key and signature algorithm.
- **Verified:** build; compiled `IsStrongCertificate` via reflection: RSA 1024 rejected, RSA 2048 / ECDSA P-256 / P-384 /
  P-521 accepted, the live orbpgqa certificate accepted. Note: during the check orbpgqa served `CN=*.orbit8.com` (Let's
  Encrypt YR2, RSA key - which the old code also accepts) over both TLS 1.2 and 1.3, not the ECDSA certificate the log
  and screenshot show, so the server's certificate setup changed or varies. Login to orbpgqa in Excel with this build worked
  (16-Dec-2026); not yet tried in Excel while the server sends its ECDSA certificate.
- **Same-issue sweep:** same code in FinalWorkingCode (`Utilities\StrictCertificateValidator.cs`), fixed the same way on
  `11.1.0`, `11.1.1`, `11.1.2` and `11.1.3`. XLEdge (AIPowered `XLEdge.Addin.Core` and `XLEdge\Utilities`) already had this
  fix on every branch since 05-Aug-2026 (`c7c98b0`, same RSA 2048 / ECDSA 256 rule). No other `PublicKey.Key` use in either
  GLSense tree.

## 163. `~118` first in the Hierarchy list; login servers in file order - aligned with FinalWorkingCode (16-Dec-2026, branch `11.1.3`)

- **Hierarchy list:** `SegmentSelectorViewModel.UpdateHierarchyCombo` sorted the summary accounts with the culture comparison,
  so `~118` came first, while the value list (SQLite binary), Next/Previous Segment (section 121) and FWC 11.1.2/11.1.3 put
  it last. Section 157 says this was changed in AIPowered on 14-Dec, but the change was never committed (no AIP commit has
  it). Now `StringComparer.Ordinal`, the same line as FWC.
- **Login server list:** `GLLogin.LoadServerList` showed the URLs in file order; FWC (since `215412e`, 06-Aug-2026) shows the
  default server first, then by name (case-insensitive). Same sort added. Nothing selects a server by list position, so only
  the display order changes.
- **Same-issue sweep:** GLAbout and Server Configuration list the URLs in file order in both trees (already the same); no other
  hierarchy/summary-account sort in Addin.Core. Rest of the `~118` handling already identical in all three trees
  (ordinal Next/Previous, `ResolveSegmentValueText`, `FindUnknownReferenceValues`).
- **Status:** AIPowered `11.1.3`, Addin.Core only (DLL-only release possible). Debug build OK; not run in Excel; not committed.

## 164. Repeat drilldown kept the old scroll position (OISR-23184, 17-Dec-2026, branch `11.1.3`)

- **Reported:** after scrolling a drilldown sheet (e.g. to AS16) and drilling again into the same sheet, the data was
  written at A1 but the window stayed where it was scrolled, so the header and rows were off screen.
- **Cause:** `DDDatatoWorksheet.PrepareWorksheet` reuses the sheet (activate + `Cells.Clear()`) without resetting the
  window's scroll position.
- **Fix:** `FinalizeSheet` activates the sheet and calls `Application.Goto(ws.Range["A1"], true)` (scrolls A1 to the
  top-left, selects it). All drilldown types finish there. Same change as FinalWorkingCode 11.1.1/11.1.2/11.1.3.
- **Same-issue sweep:** `AddinEntry` ledger-refresh clear and `CommonMethods.Clear_Sheet` act on the user's own active
  sheet; the `GLLOVs` sheet is hidden. None changed.
- **Status:** AIPowered `11.1.3`, Addin.Core only. Debug build OK; not run in Excel.

## 165. Hierarchy Expand/Explode inserted nothing for a cached parent (OISR-23216, 21-Dec-2026, branch `11.1.3`)

- **Reported (AKS 11.1.2.3, Fusion cube):** Expand sometimes inserted no child rows, with no error; reopening Excel made it work.
  The log shows `SegmentValuesHierarchyExists: count=112 ... Parent=10000`, then the action ends with no server call.
- **Cause:** `SegmentDiscoverer.LoadHierarchySegmentValuesAsync` returned an empty list whenever the parent was already in
  `SEGMENT_HIERARCHY_CACHE` (after a first Expand/Explode, or picking it in the Segment Values window's Hierarchy box).
  `ExpandSummaryAccountsAsync` still counted the parent as expanded, so no message. Ledger data reload at login clears the cache.
- **Fix (Addin.Core only, DLL-only release possible):** on a cache hit, read the rows with `GetSegmentValuesHierarchy` and build
  the list with the server path's level rule (new shared `AddByLevel`). `GetSegmentValuesHierarchy` reads a NULL description as empty (it stopped the read part-way) and gets `ORDER BY id`.
- **Same-issue sweep:** Expand (rows/columns, both level options) and Explode share this method. `SegmentSelectorViewModel`
  already reads the cache on a hit. VB glsense has no cache. FinalWorkingCode 11.1.1/11.1.2/11.1.3 had the same code: fixed.
  Left open: a parent with no children gives no message.
- **Status:** build-verified (unsigned), `AddByLevel` checked by reflection. Not run in Excel.

## 166. Snapshot: negative balance in brackets on direct snapshot, not on job snapshot (OISR-23221, 21-Dec-2026, branch `11.1.3`)

- **Reported (AKS 11.1.2.3):** a direct snapshot wrote `=(-87251496.11)+D5`; the same cell from a snapshot job (server,
  `sheet-snapshot`) gave `=-87251496.11+D5`.
- **Cause:** `SnapshotOpenXml` (section 123) wrapped a negative balance in brackets when the cell has more than the call.
- **Fix (Addin.Core only, DLL-only release):** the bracket line is removed. Same value either way: Excel applies the minus
  sign before `^`, `%`, `*`, `+`, so `2^-1`, `5--2`, `-5%` evaluate as with brackets.
- **Same-issue sweep:** the only bracket wrapping of a substituted balance in either tree; FinalWorkingCode 11.1.2/11.1.3
  have the same `SnapshotOpenXml` (fixed). FWC 11.1.1 has no OpenXML snapshot. The old `ExcelFormulaGenerator` path is unused.
- **Status:** compile-verified (Addin.Core, Debug, unsigned). Not run in Excel.

## 167. Journal Line Attributes shown and written for non-journal balances (OISR-23225, 21-Dec-2026, branch `11.1.3`)

- **Reported (AKS 11.1.2.3):** the Journal Line Attributes row stayed visible for any Activity; a Begin Balance formula with a
  filter made the server fail the whole sheet refresh ("Begin balance and End balance activity types are not supported for
  Journal based balances", HTTP 400).
- **Cause:** Journal Source/Category follow `IsJournalValidationSatisfied()` (Activity Debit/Credit/Net, Balance Type
  PTD/YTD/CTD/JED*, Currency Type Entered/Total, Actual Flag not Budget); the attributes row (section 150) never did, and
  `WriteFormulaToCell` always appended the filter.
- **Fix (Addin.Core only, DLL-only release):** `IsJournalLineAttributesVisible` (= the same rule) hides the row; the filter is
  cleared where Source/Category are cleared (`ValidateJournalFields`, Actual Flag Budget); the formula gets `""` and Ok skips
  the filter check when the rule isn't met (covers values set by reference or a saved configuration); the parameter summary
  leaves it out.
- **Same-issue sweep:** the configurator is the only place that writes the filter; Journal Source/Category already follow the
  rule. FinalWorkingCode 11.1.3 / 11.1.3_ADIA have the same code (fixed); 11.1.2 has no attributes row. Formulas already saved
  with Begin/End Balance and a filter still fail until edited in the configurator.
- **Status:** compile-verified (Debug, unsigned). Not run in Excel.

## 168. Sheet refresh error listed "GLSENSE_JSON=>J0" instead of the sheet and cells; missing ledger sent anyway (OISR-23237, 22-Dec-2026, branch `11.1.3`)

- **Reported (QA02, PostgreSQL cube "04 EBS to Postgress"):** formulas on "Encumbrance AABCJ" use ledger "Vision Belgium",
  which isn't in the cube. Sheet Refresh failed (HTTP 400) with "ledgerId is empty in GLSENSE_JSON=>J0, coaid is empty in
  GLSENSE_JSON=>J0, ..." for every balance - no sheet name, no cell.
- **Cause (add-in, not server):** the JSON refresh sends `excelSheet = "GLSENSE_JSON"` and `excelCell = "J<n>"` (index into
  the de-duplicated balances); the server only echoes them, and its `msg` was shown as is. `BalanceDto.CreateFromXllParameters`
  only logged "no matching ledger(s)" and sent the balance with no ledger id/coaid, then called `EnsureLedgerDataLoaded(cube, 0)`
  (`ledger-setup-data?ledgerId=0`, fails on the server). Ledger setup data was loaded silently inside the request-building loop.
- **Fix (`Drilldowns\BulkRefreshProcess.Json.cs`, `Models\BalanceDtoModel.cs`; DLL-only):**
  - After J2, each `J<n>` keeps its real cells (`_jsonCellsOfUnique`).
  - New `EnsureFormulaLedgersAsync` before any request is built: every formula's ledger (one name or `A;B`, matched as
    `CreateFromXllParameters` matches it) must be in the selected cube; otherwise the refresh stops with one message per missing
    ledger: "Ledger 'X' is not available in the selected cube 'C'. Formulas: 'Sheet'!$E$14, $F$14 (+n more)" (max 20 cells,
    grouped by sheet; an empty ledger argument has its own text). The matched ledgers' setup data is loaded first if not cached,
    with a "Loading ledger data for 'X'." progress step. A cube without a ledger list is left as before.
  - Any other server error: `ReplaceRequestLabels` turns `GLSENSE_JSON=>J<n>` into `'Sheet'!$Cell` (+n more for a shared balance).
  - `CreateFromXllParameters` no longer calls `EnsureLedgerDataLoaded` with ledger id 0.
- **Same-issue sweep (pattern: internal request labels or unmatched ledgers reaching the user/server):** `GLSENSE_JSON`/`J<n>`
  are only built in `BulkRefreshProcess.Json.cs` (Sheet/Book Refresh and Snapshot share it). Single-cell refresh (`/balance`) and
  drilldowns send the real cell address. Same code in FinalWorkingCode 11.1.2/11.1.3/11.1.3_ADIA (fixed); AIPowered 11.1.3_ADIA
  fixed the same. FWC 11.1.1 has no JSON refresh.
- **Verified:** builds (AIP/FWC 11.1.3, ADIA both, FWC 11.1.2); `ReplaceRequestLabels`/`FormatCells` checked by reflection
  (labels replaced, unknown labels kept, `'` doubled, duplicates removed, cap 20 + "(+n more)"). Not run in Excel.

## 169. Per-segment cell references: the 2nd one shown as the Journal Line Attributes reference (OISR-23247, 23-Dec-2026, branches `11.1.3` / `11.1.3_ADIA`)

- **Reported (QA, 11.1.2.3):** a formula whose segments are each a cell reference (`...,"",Sheet32!$E6,Sheet32!$E7,...,
  Sheet32!$E10,"")`) reopened with `Sheet32!$E7` (Department) in the Journal Line Attributes reference box, and Insert then
  wrote it as the filter.
- **Cause:** `ProcessJournalLineAttributes` (section 150) read the filter from index 12 when arg 11 is a reference and
  `AccountAssignmentField.ComboValue` contains ";". The per-segment branch of `ProcessAccountAssignments` also joins the
  segment values with ";", so any formula whose first segment is a reference was read as the one-reference form.
- **Fix:** the one-reference form is detected by `AccountAssignmentField.RefValue == arg11`, which only that branch sets.
- **Same-issue sweep (pattern: telling the one-reference form from per-segment arguments):** `ProcessAccountAssignments`
  itself uses the resolved value of arg 11 (correct). Refresh/drilldown find the filter with
  `JournalLineAttributeFilter.FindInArguments` on evaluated values (`ATTRIBUTE` prefix) - not affected. Same code in
  FinalWorkingCode 11.1.3 / 11.1.3_ADIA, fixed the same.
- **Status:** AIPowered 11.1.3 and 11.1.3_ADIA; build-verified (Debug). Not run in Excel.
