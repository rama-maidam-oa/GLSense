using GLSense.Extensions;
using GLSense.Helpers;
using GLSense.Interfaces;
using GLSense.Models;
using GLSense.Repositories;
using GLSense.Utilities;
using GLSense.ViewModels;
using MahApps.Metro.IconPacks;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using Excel = Microsoft.Office.Interop.Excel;

namespace GLSense.Views
{
    /// <summary>
    /// Interaction logic for GLBalanceConfigurator.xaml
    /// </summary>
    public partial class GLBalanceConfigurator : System.Windows.Controls.UserControl, IWarningHost
    {
        // 520 wasn't enough - the header's icon+title+close button (all Auto-sized Grid
        // columns) genuinely need more room than that; WPF's Grid doesn't compress Auto
        // columns to force-fit, confirmed via direct measurement (see
        // GLConfiguratorPane._minWidthDip's own comment for the full write-up).
        private const double MinimumConfiguratorWidth = 635;

        private sealed class CellData
        {
            public string Address { get; set; }
            public string LedgerName { get; set; }
            public List<string> LedgerNames { get; set; }
            public List<string> FuncArgs { get; set; }
            public List<string> FuncValues { get; set; }
            public bool ZeroesChecked { get; set; }
        }

        private sealed class FormulaInfo
        {
            public List<string> FuncArgs { get; set; }
            public List<string> FuncValues { get; set; }
        }
        private readonly GLConfiguratorViewModel vm;
        private GLConfiguratorPane _parentPane;
        public event Action OnCloseRequested;

        /// <summary>
        /// Whether the user currently has an explicit saved configuration selected. Checked
        /// by AddinModule.cs's Excel SheetSelectionChange handler (via GLConfiguratorPane) so
        /// that navigating cells while the pane is open does not override a deliberately
        /// selected saved configuration's field values.
        /// </summary>
        public bool HasSavedConfigurationSelected => vm.SelectedSavedConfig != null;

        public GLBalanceConfigurator(GLConfiguratorPane parentPane = null)
        {
            LogUtility.LogDebug($"GLBalanceConfigurator.ctor invoked - parentPane={(parentPane != null)}");
            InitializeComponent();
            JlaRef.EditRequested += JlaRef_EditRequested; // OISR-23074

            MinWidth = MinimumConfiguratorWidth;
            MainScrollViewer.MinWidth = MinimumConfiguratorWidth;

            // OISR: scroll wheel/touchpad gestures did nothing here (only click-and-drag
            // of the scrollbar thumb worked) because this control is embedded into the
            // Excel task pane via ElementHost, which is never given Win32 keyboard focus
            // just from mouse hover - and WM_MOUSEWHEEL is routed to whichever window
            // currently has focus, not whichever is under the cursor. See
            // MouseWheelFocusHelper for the full explanation.
            MouseWheelFocusHelper.EnableHoverToScroll(this);

            // Follow-up OISR finding: once the pane has focus, wheel behavior still
            // varied wildly depending on which control was under the cursor - the top
            // field rows (wrapped in their own nested ScrollViewer) silently swallowed
            // it, ExcelRefEditControl's own TextBox scrolled its text instead of the
            // page, and the RichTextBox (Balance Parameters) let it fall through to
            // Excel's worksheet. Intercepting at the tunneling stage on the root, before
            // any of those controls get a chance to touch the event, makes every one of
            // them behave the same way. See OnPreviewMouseWheel below.
            this.PreviewMouseWheel += OnPreviewMouseWheel;

            vm = new GLConfiguratorViewModel(Dispatcher)
            {
                ExcelApp = AppState.Instance.ExcelApp.Application, // Pass the Excel application instance to the ViewModel
                ShowWarningAction = (msg) => Dispatcher.Invoke(() => AppOverlayControl.ShowWarning(msg)),
                ShowInfoAction = (msg) => Dispatcher.Invoke(() => AppOverlayControl.ShowInfo(msg)),
                // Dispatcher.InvokeAsync(async () => await X()) doesn't wait for X() to finish -
                // the DispatcherOperation completes as soon as the delegate hits its first
                // await. Use a non-async delegate + Task.Unwrap() so the real completion is
                // awaited (see GLWaitWindow.ShowConfirmToastAsync for the same pattern).
                ShowBusyAction = (txt, cancel) => Dispatcher.InvokeAsync(() => AppOverlayControl.ShowBusyasynTask(txt, cancel)).Task.Unwrap(),
                HideBusyAsyncAction = () => Dispatcher.InvokeAsync(() => AppOverlayControl.HideBusyAsync()).Task.Unwrap()
            };

            _parentPane = parentPane;
            DataContext = vm;

            // Subscribe to events
            vm.PropertyChanged += Vm_PropertyChanged;
            this.Loaded += OnLoaded;
            this.SizeChanged += OnSizeChanged;
            this.IsVisibleChanged += OnIsVisibleChanged;

            if (_parentPane != null)
            {
                _parentPane.Resize += OnParentPaneResize;
            }
        }

        // Centralizes ALL wheel-scrolling through MainScrollViewer, regardless of which
        // child control is under the cursor - see the OISR follow-up comment in the
        // constructor. Handling this during the tunneling (Preview) phase on the root
        // means it runs before any descendant control (nested ScrollViewer, TextBox,
        // RichTextBox) gets a chance to swallow, redirect, or leak the event out to
        // Excel's own worksheet.
        private void OnPreviewMouseWheel(object sender, MouseWheelEventArgs e)
        {
            try
            {
                if (MainScrollViewer == null) return;

                int notches = e.Delta / 120;
                if (notches == 0)
                    notches = e.Delta > 0 ? 1 : -1;

                int lines = Math.Abs(notches) * 3;
                for (int i = 0; i < lines; i++)
                {
                    if (notches > 0) MainScrollViewer.LineUp();
                    else MainScrollViewer.LineDown();
                }

                e.Handled = true;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "GLBalanceConfigurator.OnPreviewMouseWheel");
            }
        }

        public void CellSelectionWarning(string message)
        {
            LogUtility.LogDebug($"GLBalanceConfigurator.CellSelectionWarning invoked - message={message}");
            try
            {
                AppOverlayControl.ShowWarning(message);
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "GLBalanceConfigurator.CellSelectionWarning");
            }
        }
        private void OnLoaded(object sender, RoutedEventArgs e)
        {
            LogUtility.LogDebug("GLBalanceConfigurator.OnLoaded invoked");
            string Address = GetActiveCellInfo();
            GlobalStateViewModel.Instance.ReferenceText = Address;

            EnsureMinimumWidth();
            this.UpdateLayout();
            MainScrollViewer?.UpdateLayout();

            // Initialize DatePicker - creates tooltip automatically
            dtpStartDate.SetupTooltip(
                title: "Select Start Date",        // Appears in tooltip header
                dispatcher: this.Dispatcher,      // For UI thread safety
                dateFormat: "yyyy-MM-dd",         // Date format
                instructionText: "Click calendar icon to select/change date",  // Footer text
                onDateChangedAction: (dp) =>      // Custom action when date changes
                {
                    vm?.OnDateChanged();
                }
            );

            dtpEndDate.SetupTooltip(
                    title: "Select End Date",        // Appears in tooltip header
                    dispatcher: this.Dispatcher,      // For UI thread safety
                    dateFormat: "yyyy-MM-dd",         // Date format
                    instructionText: "Click calendar icon to select/change date",  // Footer text
                    onDateChangedAction: (dp) =>      // Custom action when date changes
                    {
                        vm?.OnDateChanged();
                    }
                );

            _ = ReLoadConfigurator();
        }

        private void DatePicker_CalendarOpenedEx(object sender, RoutedEventArgs e)
        {
            try
            {
                if (vm == null) return;

                // Determine allowed range from Periods collection. Take the actual min
                // StartDate / max EndDate across the whole collection rather than assuming
                // Periods[0]/Periods[last] are the earliest/latest - custom fiscal calendars
                // (e.g. a "GOV Calendar" period set starting in July instead of January, or
                // one a user has shifted to start in a different quarter) are not guaranteed
                // to come back from the repository in chronological order, so relying on
                // list position silently truncated the selectable range to whatever period
                // happened to be first/last in the query result instead of the true bounds.
                if (vm.Periods == null || vm.Periods.Count == 0)
                    return;

                DateTime minDate = vm.Periods.Min(p => p.StartDate).Date;
                DateTime maxDate = vm.Periods.Max(p => p.EndDate).Date;

                if (sender is DatePicker dp)
                {
                    // Set the calendar display bounds
                    dp.DisplayDateStart = minDate;
                    dp.DisplayDateEnd = maxDate;

                    // Clear any previous blackout ranges and add blackout for outside range
                    dp.BlackoutDates.Clear();
                    if (minDate > DateTime.MinValue)
                    {
                        dp.BlackoutDates.Add(new CalendarDateRange(DateTime.MinValue, minDate.AddDays(-1)));
                    }
                    if (maxDate < DateTime.MaxValue)
                    {
                        dp.BlackoutDates.Add(new CalendarDateRange(maxDate.AddDays(1), DateTime.MaxValue));
                    }

                    // Only fall back to the range boundary (earliest/latest selectable
                    // month) when nothing is selected yet. Previously this ran
                    // unconditionally, so reopening the calendar after already picking a
                    // date (e.g. 2008-01-01) forced it back to minDate/maxDate's month
                    // instead of showing the month containing the already-selected date.
                    if (dp.Name != null && dp.Name == "dtpStartDate")
                    {
                        dp.DisplayDate = dp.SelectedDate ?? minDate;
                    }
                    else if (dp.Name != null && dp.Name == "dtpEndDate")
                    {
                        dp.DisplayDate = dp.SelectedDate ?? maxDate;
                    }

                    //// If selected date is null or outside range, and today is outside range,
                    //// select the last available date in the range (maxDate)
                    //DateTime? selected = dp.SelectedDate;
                    //DateTime today = DateTime.Today;
                    //bool todayInRange = today >= minDate && today <= maxDate;

                    //if ((selected == null || selected < minDate || selected > maxDate) && !todayInRange)
                    //{
                    //    dp.SelectedDate = maxDate;
                    //}
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DatePicker_CalendarOpenedEx");
            }
        }
        private void OnIsVisibleChanged(object sender, DependencyPropertyChangedEventArgs e)
        {
            LogUtility.LogDebug($"GLBalanceConfigurator.OnIsVisibleChanged invoked - IsVisible={this.IsVisible}");
            if (this.IsVisible)
            {
                Dispatcher.BeginInvoke(new Action(() =>
                {
                    EnsureMinimumWidth();
                    this.UpdateLayout();
                    MainScrollViewer?.UpdateLayout();
                }), DispatcherPriority.Loaded);
            }
        }
        private void OnSizeChanged(object sender, SizeChangedEventArgs e)
        {
            EnsureMinimumWidth();
        }
        private void OnParentPaneResize(object sender, EventArgs e)
        {
            // Update control when task pane resizes
            Dispatcher.BeginInvoke(new Action(() =>
            {
                EnsureMinimumWidth();
                this.UpdateLayout();
                MainScrollViewer?.UpdateLayout();
            }), DispatcherPriority.Loaded);
        }

        // Deliberately does NOT write back to _parentPane.Width (a prior version did,
        // via "if (_parentPane.Width < MinimumConfiguratorWidth) _parentPane.Width =
        // ..."). GLConfiguratorPane now owns width computation entirely
        // (percentage-of-Excel-window, DPI-aware, min/max clamped) - that write was a
        // second, independent, DPI-UNAWARE resize path (MinimumConfiguratorWidth, a WPF
        // DIP value, was compared/assigned directly against _parentPane.Width, a raw
        // pixel value) that could fire re-entrantly (OnSizeChanged calls this
        // synchronously, with no dispatcher defer, and can be triggered from inside
        // GLConfiguratorPane_Resize's own _wpfControl.UpdateLayout() call) and race
        // with the pane's own resize logic.
        private void EnsureMinimumWidth()
        {
            this.MinWidth = MinimumConfiguratorWidth;
            if (MainScrollViewer != null)
            {
                MainScrollViewer.MinWidth = MinimumConfiguratorWidth;
            }
        }

        private static string GetActiveCellInfo()
        {
            var rng = AppState.Instance.ExcelApp.ActiveCell;
            string sheetName = ((Excel.Worksheet)rng.Parent).Name;
            string cellAddress = rng.Address[true, true, Excel.XlReferenceStyle.xlA1, false];
            return $"'{sheetName}'!{cellAddress}";
        }
        private async Task ShowBusyOverlayAsync(CancellationHelper helper, string message)
        {
            await Dispatcher.InvokeAsync(() =>
            {
                AppOverlayControl.ShowBusyasyn(
                    message: message + " (Click cancel to stop)",
                    cancelAction: async () =>
                    {
                        if (!helper.IsCancellationRequested)
                        {
                            helper.Cancel();
                            LogUtility.LogWarn($"Operation cancelled by user: {message}");
                        }
                        await Task.Delay(80); // small feedback delay
                                              // HideBusyAsync() is already called in the overlay's handler
                    }
                );
            }, DispatcherPriority.Background);
        }
        public async Task ExecuteWithBusyOverlay(
                string message,
                Func<CancellationHelper, Task> action)
        {
            LogUtility.LogDebug($"GLBalanceConfigurator.ExecuteWithBusyOverlay invoked - message={message}");
            var helper = new CancellationHelper();

            try
            {
                await ShowBusyOverlayAsync(helper, message);
                await action(helper);
            }
            finally
            {
                await AppOverlayControl.HideBusyAsync();
            }
        }
        // showBusyOverlay=true is the caller's INTENT (genuine re-opening paths - initial
        // load, re-showing a hidden pane/window from the ribbon), not a guarantee the
        // overlay will actually show: ReloadNeedsNetworkWork() below decides whether this
        // particular reload needs real network work, and the overlay only shows when both
        // are true. Without that check, every reload of an already-loaded ledger (the
        // common "landed on another cell that's the same ledger, formula or not" case)
        // would still flash the overlay on/off for no reason - its show/hide animation has
        // a nonzero minimum visible duration regardless of how fast the underlying work
        // actually is, so a redundant show is a real, visible lag, not just a wasted call.
        public async Task ReLoadConfigurator(bool showBusyOverlay = true)
        {
            LogUtility.LogDebug($"GLBalanceConfigurator.ReLoadConfigurator invoked (showBusyOverlay={showBusyOverlay})");

            BalanceParametersExpander.IsExpanded = false;
            SavedConfigurationsExpander.IsExpanded = false;

            if (!HasValidCubeAndLedger())
            {
                LogUtility.LogDebug("GLBalanceConfigurator.ReLoadConfigurator: no valid cube/ledger selected, aborting reload");
                return;
            }

            var cellData = await ExtractCellDataAsync();
            var config = ProcessBalanceFormula(cellData);

            if (showBusyOverlay && ReloadNeedsNetworkWork(config))
            {
                await ExecuteWithBusyOverlay("Reloading Configurator", _ => LoadConfiguratorDataAsync(config));
            }
            else
            {
                await LoadConfiguratorDataAsync(config);
            }
        }

        // Cheap, read-only "peek" mirroring LoadConfiguratorDataAsync's own ledger
        // resolution (formula ledger(s) -> EnsureFormulaLedgersLoadedAsync's per-ledger
        // SEGMENTS check; final target ledger -> ViewModel's own already-loaded-this-
        // session check) WITHOUT doing any of the actual fetching - lets ReLoadConfigurator
        // decide whether to show the busy overlay before starting real work, instead of
        // showing it unconditionally and hoping the work underneath happens to be fast.
        private bool ReloadNeedsNetworkWork(CellData cellData)
        {
            var cube = AppState.Instance.SelectedCube;
            if (cube == null)
            {
                return false; // HasValidCubeAndLedger() already guarded against this upstream
            }

            var formulaLedgerNames = GetDistinctFormulaLedgerNames(cellData);

            foreach (var ledgerName in formulaLedgerNames)
            {
                var ledgerRecord = cube.GetLedgerByName(ledgerName);
                if (ledgerRecord != null && LedgerNeedsSegmentFetch(cube.CubeId, ledgerRecord.LedgerId))
                {
                    return true;
                }
            }

            // Mirrors LoadConfiguratorDataAsync's own ledgerName resolution exactly - see
            // that method for why the two branches differ (formula ledger vs. the
            // currently ribbon-selected one).
            string targetLedgerName = formulaLedgerNames.Count > 0
                ? formulaLedgerNames.FirstOrDefault(name => !string.IsNullOrWhiteSpace(name))
                : AppState.Instance.SelectedLedger?.LedgerName;

            var targetLedger = ResolveTargetLedger(targetLedgerName);
            if (targetLedger == null)
            {
                return false; // LoadConfiguratorDataAsync will abort the same way, no work to hide behind an overlay
            }

            return vm.NeedsFullReload(cube.CubeId, targetLedger.LedgerId);
        }
        // Still used by GLConfiguratorPane.ResetPaneReference(), called unconditionally
        // from AddinModule.cs's SheetSelectionChange (ahead of the saved-configuration/
        // formula/no-formula branching) so the Cell Reference field always tracks the
        // active cell regardless of which of those branches runs.
        public static void ResetCellReference()
        {
            LogUtility.LogDebug("GLBalanceConfigurator.ResetCellReference invoked");
            string Address = GetActiveCellInfo();
            GlobalStateViewModel.Instance.ReferenceText = Address;
        }
        private CellData ProcessBalanceFormula(CellData cellData)
        {
            // If no balance formula detected, use default values
            if (!IsBalanceFormulaDetected(cellData))
            {
                LogUtility.LogDebug($"GLBalanceConfigurator.ProcessBalanceFormula: no balance formula detected at {cellData.Address}, using default ledger values");
                return new CellData
                {
                    LedgerName = AppState.Instance.SelectedLedger.LedgerName,
                    LedgerNames = new List<string> { AppState.Instance.SelectedLedger.LedgerName },
                    FuncArgs = null,
                    FuncValues = null,
                    ZeroesChecked = true,
                    Address = cellData.Address
                };
            }

            var ledgerNames = cellData.LedgerNames ?? GetLedgerNamesFromFormula(cellData.FuncValues);
            var primaryLedgerName = ledgerNames.FirstOrDefault(name => !string.IsNullOrWhiteSpace(name)) ?? AppState.Instance.SelectedLedger.LedgerName;

            return new CellData
            {
                LedgerName = primaryLedgerName,
                LedgerNames = ledgerNames,
                FuncArgs = cellData.FuncArgs,
                FuncValues = cellData.FuncValues,
                ZeroesChecked = cellData.ZeroesChecked,
                Address = cellData.Address
            };
        }

        private static bool IsBalanceFormulaDetected(CellData cellData)
        {
            return !string.IsNullOrWhiteSpace(cellData.LedgerName);
        }
        private async Task<CellData> ExtractCellDataAsync()
        {
            return await Dispatcher.InvokeAsync(() =>
            {
                var rng = AppState.Instance.ExcelApp.ActiveCell;
                var cellData = ParseCellData(rng);
                GlobalStateViewModel.Instance.ReferenceText = cellData.Address;
                return cellData;
            });
        }
        private CellData ParseCellData(Excel.Range rng)
        {
            var sheetName = ((Excel.Worksheet)rng.Parent).Name;
            var cellAddress = rng.Address[true, true, Excel.XlReferenceStyle.xlA1, false];
            var address = $"'{sheetName}'!{cellAddress}";

            var ledgerName = string.Empty;
            var funcArgs = (List<string>)null;
            var funcValues = (List<string>)null;
            var zeroesChecked = true;

            if ((bool)rng.HasFormula && IsBalanceFormula(rng))
            {
                LogUtility.LogDebug($"GLBalanceConfigurator.ParseCellData: balance formula detected at {address}");
                var formulaInfo = ParseBalanceFormula(rng);
                var ledgerNames = GetLedgerNamesFromFormula(formulaInfo.FuncValues);
                ledgerName = ledgerNames.FirstOrDefault() ?? string.Empty;
                funcArgs = formulaInfo.FuncArgs;
                funcValues = formulaInfo.FuncValues;
                zeroesChecked = ParseZeroesSetting(rng.NumberFormat.ToString());

                return new CellData
                {
                    Address = address,
                    LedgerName = ledgerName,
                    LedgerNames = ledgerNames,
                    FuncArgs = funcArgs,
                    FuncValues = funcValues,
                    ZeroesChecked = zeroesChecked
                };
            }

            return new CellData
            {
                Address = address,
                LedgerName = ledgerName,
                LedgerNames = ledgerName == string.Empty ? new List<string>() : new List<string> { ledgerName },
                FuncArgs = funcArgs,
                FuncValues = funcValues,
                ZeroesChecked = zeroesChecked
            };
        }
        // Exactly one GLSense_GetBalance(...) call, not just "contains" one: a formula
        // combining multiple balance calls (e.g. =GLSense_GetBalance(...)-GLSense_GetBalance(...))
        // can't be represented by this dialog's single set of fields, so it's treated the
        // same as "no formula" - the configurator falls back to default values rather than
        // attempting to parse (and silently misrepresenting) one call out of several.
        private static bool IsBalanceFormula(Excel.Range rng)
        {
            return CommonFunctions.GetBalancesCountInCells(rng.Formula.ToString()) == 1;
        }

        private FormulaInfo ParseBalanceFormula(Excel.Range rng)
        {
            string funcName = rng.Formula.ToString();
            return new FormulaInfo
            {
                FuncArgs = CommonFunctions.FormulaParameters(funcName),
                FuncValues = CommonFunctions.FormulaValues(funcName)
            };
        }

        private static List<string> GetLedgerNamesFromFormula(List<string> funcValues)
        {
            if (funcValues?.Count > 1)
            {
                var ledgerName = funcValues[1].Replace("\"", "");
                return ledgerName
                    .Split(new[] { ';' }, StringSplitOptions.None)
                    .Select(name => name.Trim())
                    .ToList();
            }

            return new List<string>();
        }

        private static bool ParseZeroesSetting(string cellFormatStr)
        {
            try
            {
                if (!cellFormatStr.Contains(";"))
                    return true;

                var parts = cellFormatStr.Split(';');
                return parts.Length < 3 || !string.IsNullOrEmpty(parts[2]);
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "GLBalanceConfigurator.ParseZeroesSetting");
                return true;
            }
        }
        private static List<string> GetDistinctFormulaLedgerNames(CellData cellData)
        {
            return (cellData.LedgerNames ?? new List<string>())
                .Where(name => !string.IsNullOrWhiteSpace(name))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        // Shared by LoadConfiguratorDataAsync (real resolution) and ReloadNeedsNetworkWork
        // (read-only peek) so the two can never drift apart.
        private static LedgerRecord ResolveTargetLedger(string ledgerName)
        {
            var ledger = AppState.Instance.SelectedCube?.GetLedgerByName(ledgerName);
            if (ledger == null && AppState.Instance.SelectedLedger != null)
            {
                ledger = new LedgerRecord
                {
                    LedgerId = AppState.Instance.SelectedLedger.LedgerId,
                    LedgerName = AppState.Instance.SelectedLedger.LedgerName,
                    Coaid = AppState.Instance.SelectedLedger.CoaId,
                    PeriodSetName = AppState.Instance.SelectedLedger.PeriodSetName,
                    CurrencyCode = AppState.Instance.SelectedLedger.CurrencyCode,
                    PeriodType = string.Empty,
                    LedgerData = string.Empty
                };
            }
            return ledger;
        }

        private static bool LedgerNeedsSegmentFetch(long cubeId, long ledgerId)
        {
            return DataRepository.GetTableItemsCount(cubeId, ledgerId, "SEGMENTS") == 0;
        }

        private async Task LoadConfiguratorDataAsync(CellData cellData)
        {
            LogUtility.LogDebug($"GLBalanceConfigurator.LoadConfiguratorDataAsync invoked - address={cellData?.Address}, ledgerName={cellData?.LedgerName}");
            var formulaLedgerNames = GetDistinctFormulaLedgerNames(cellData);

            string ledgerName = formulaLedgerNames.FirstOrDefault(name => !string.IsNullOrWhiteSpace(name)) ?? cellData.LedgerName;
            var funcArgs = cellData.FuncArgs;
            var funcValues = cellData.FuncValues;

            if (formulaLedgerNames.Count > 0)
            {
                await EnsureFormulaLedgersLoadedAsync(formulaLedgerNames);
            }
            else
            {
                ledgerName = AppState.Instance.SelectedLedger.LedgerName;
            }

            var ledger = ResolveTargetLedger(ledgerName);
            if (ledger == null)
            {
                LogUtility.LogDebug($"GLBalanceConfigurator.LoadConfiguratorDataAsync: no ledger found for ledgerName={ledgerName}, aborting load");
                return;
            }

            await vm.LoadConfiguratorAsync(cellData.ZeroesChecked, ledger, funcArgs, funcValues);
            await Dispatcher.InvokeAsync(() => CmbLedgers.Text = formulaLedgerNames.Count > 0 ? string.Join(";", formulaLedgerNames) : ledgerName);

            // Update datepicker tooltips after periods load so the tooltip shows the
            // dynamic available date range (start..end).
            try
            {
                await Dispatcher.InvokeAsync(() =>
                {
                    try { dtpStartDate.UpdateTooltip(); } catch { LogUtility.LogWarn($"Exception in setting start date tooltip"); }
                    try { dtpEndDate.UpdateTooltip(); } catch { LogUtility.LogWarn($"Exception in setting end date tooltip"); }
                }, System.Windows.Threading.DispatcherPriority.Background);
            }
            catch (Exception ex)
            {
                LogUtility.LogWarn($"Exception in updating datepicker tooltips: {ex.Message}");
            }
        }

        private static async Task EnsureFormulaLedgersLoadedAsync(IEnumerable<string> formulaLedgerNames)
        {
            LogUtility.LogDebug($"GLBalanceConfigurator.EnsureFormulaLedgersLoadedAsync invoked - ledgerNames={string.Join(",", formulaLedgerNames ?? new List<string>())}");
            var cube = AppState.Instance.SelectedCube;
            if (cube == null)
            {
                LogUtility.LogDebug("GLBalanceConfigurator.EnsureFormulaLedgersLoadedAsync: no selected cube, aborting");
                return;
            }

            foreach (var ledgerName in formulaLedgerNames)
            {
                var ledgerRecord = cube.GetLedgerByName(ledgerName);
                if (ledgerRecord == null)
                    continue;

                if (LedgerNeedsSegmentFetch(cube.CubeId, ledgerRecord.LedgerId))
                {
                    LogUtility.LogDebug($"GLBalanceConfigurator.EnsureFormulaLedgersLoadedAsync: segments not loaded for ledger={ledgerName}, fetching responsibilities");
                    await CommonFunctions.FillResponsibilitiesAsync(ledgerRecord.LedgerId, cube.CubeId, CancellationToken.None);
                }
            }
        }

        private static bool HasValidCubeAndLedger()
        {
            return AppState.Instance.SelectedCube != null && AppState.Instance.SelectedLedger != null;
        }
        private void BtnOKBottom_Click(object sender, RoutedEventArgs e)
        {
            LogUtility.LogDebug($"GLBalanceConfigurator.BtnOKBottom_Click invoked - CellReference={CellReference.Text}");
            if (string.IsNullOrWhiteSpace(CellReference.Text))
            {
                LogUtility.LogDebug("GLBalanceConfigurator.BtnOKBottom_Click: validation failed - cell reference is blank");
                AppOverlayControl.ShowWarning("Please select a cell reference for entering formula.");
            }
            else
            {
                try
                {
                    if (!string.IsNullOrWhiteSpace(CellReference.Text))
                    {
                        Excel.Range rng = CommonFunctions.RemoveInDirect(CellReference.Text);
                        if (rng != null)
                        {
                            CellFormat(rng);
                        }
                        else
                        {
                            LogUtility.LogDebug($"GLBalanceConfigurator.BtnOKBottom_Click: validation failed - cell reference '{CellReference.Text}' does not resolve to a valid range");
                            AppOverlayControl.ShowWarning("The specified cell reference does not refer to a valid cell in the current workbook.");
                        }
                    }
                    else
                    {
                        AppOverlayControl.ShowWarning("Cell reference for get balance cannot be blank.Try providing a cell reference for generating balance formula.");
                    }
                }
                catch (Exception ex)
                {
                    LogUtility.LogException(ex, "GLBalanceConfigurator.BtnOKBottom_Click");
                }
            }
        }
        private void CellFormat(Excel.Range rng)
        {
            LogUtility.LogDebug($"GLBalanceConfigurator.CellFormat invoked - IsZeroesChecked={vm.IsZeroesChecked}");
            if (vm.IsZeroesChecked)
            {
                rng.NumberFormat = "#,##0.00_);[Red](#,##0.00)";
            }
            else
            {
                rng.NumberFormat = "#,##0.00_);[Red](#,##0.00);;@";
            }
            vm.WriteFormulaToCell(rng);
        }
        // OISR-23074: Journal Line Attributes row's hand button (JlaRef); its eraser clears the text itself.
        private void JlaRef_EditRequested(object sender, EventArgs e)
        {
            LogUtility.LogDebug("GLBalanceConfigurator.JlaRef_EditRequested invoked");
            try
            {
                var dlg = new GLJournalLineAttributes(vm.GetJournalLineAttributes(), vm.JournalLineAttributeText, CellReference.Text)
                {
                    WindowStartupLocation = WindowStartupLocation.CenterOwner
                };
                if (dlg.ShowDialogWithOwner((IntPtr)AppState.Instance.ExcelApp.Hwnd) == true)
                    vm.JournalLineAttributeText = dlg.FilterText;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "GLBalanceConfigurator.JlaRef_EditRequested");
            }
        }

        private void BtnCancelBottom_Click(object sender, RoutedEventArgs e)
        {
            LogUtility.LogDebug("GLBalanceConfigurator.BtnCancelBottom_Click invoked");
            OnCloseRequested?.Invoke();
        }

        // Reacts to the ViewModel's SelectedSavedConfig changing, rather than a control-level
        // SelectionChanged event - this works identically no matter which control
        // CmbSavedConfigurations binds to (SuggestAppendComboBox has no SelectionChanged
        // event at all; its SelectedItem, like every other field in this dialog, is a plain
        // two-way-bound property, and reacting to the ViewModel's own PropertyChanged is the
        // control-agnostic way to know it changed).
        private void Vm_PropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            if (!string.Equals(e.PropertyName, nameof(GLConfiguratorViewModel.SelectedSavedConfig), StringComparison.Ordinal))
                return;

            bool hasSelection = vm.SelectedSavedConfig != null;
            btnUpdateConfig.IsEnabled = hasSelection;
            btnDeleteConfig.IsEnabled = hasSelection;

            // Set immediately before SaveNewConfigurationAsync/UpdateSelectedConfigurationAsync/
            // DeleteSelectedConfigurationAsync/ResetUIState assign SelectedSavedConfig
            // themselves (as opposed to a genuine user action). Reloading fields right after
            // one of those would overwrite on-screen state that was either just captured
            // (Save/Update) or deliberately left alone (Delete/launch reset).
            if (vm.ConsumeSuppressNextSelectionLoad())
            {
                LogUtility.LogDebug("GLBalanceConfigurator.Vm_PropertyChanged: SelectedSavedConfig change was self-assigned, skipping reload.");
                return;
            }

            if (hasSelection)
            {
                // An explicit saved-configuration selection always wins, even over a balance
                // formula on the active cell - the user just deliberately picked it.
                LogUtility.LogDebug($"GLBalanceConfigurator.Vm_PropertyChanged: loading '{vm.SelectedSavedConfig.ConfigName}'");
                _ = LoadSelectedSavedConfigurationAsync(vm.SelectedSavedConfig);
            }
            else
            {
                // Cleared back to empty (Clear button, backspace-to-empty, or losing focus
                // with empty text) - defer to whatever the active cell says now.
                LogUtility.LogDebug("GLBalanceConfigurator.Vm_PropertyChanged: selection cleared by user.");
                _ = ApplyActiveCellOrDefaultsAsync();
            }
        }

        /// <summary>
        /// The saved-configurations combo was cleared: re-checks the CURRENT active cell
        /// fresh (it may have changed since the pane opened) via the same
        /// IsBalanceFormula/ProcessBalanceFormula path ReLoadConfigurator() uses on every
        /// launch - a single balance formula on the cell wins; no formula (or one combining
        /// multiple GLSense_GetBalance calls, which this dialog can't represent) falls back
        /// to defaults. Reuses ExtractCellDataAsync/ProcessBalanceFormula/
        /// LoadConfiguratorDataAsync directly (not ReLoadConfigurator() itself) so this does
        /// not also collapse either Expander - collapsing the "Saved Configurations" panel
        /// the user just used to clear the combo would be jarring, and that collapse is
        /// meant for pane launch only.
        /// </summary>
        private async Task ApplyActiveCellOrDefaultsAsync()
        {
            try
            {
                await ExecuteWithBusyOverlay("Restoring Defaults", async helper =>
                {
                    if (!HasValidCubeAndLedger())
                    {
                        LogUtility.LogDebug("GLBalanceConfigurator.ApplyActiveCellOrDefaultsAsync: no valid cube/ledger selected, aborting.");
                        return;
                    }

                    var cellData = await ExtractCellDataAsync();
                    var config = ProcessBalanceFormula(cellData);
                    await LoadConfiguratorDataAsync(config);
                });
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "GLBalanceConfigurator.ApplyActiveCellOrDefaultsAsync");
            }
        }

        private async Task LoadSelectedSavedConfigurationAsync(SavedBalanceConfig config)
        {
            try
            {
                // Mirrors ReLoadConfigurator's own use of ExecuteWithBusyOverlay (see above):
                // gives this load the same busy-overlay feedback for a potentially
                // multi-second load, and the overlay's IsHitTestVisible blocks further clicks
                // on the underlying controls (including this combo box) for its duration,
                // same protection ReLoadConfigurator itself relies on - no separate
                // re-entrancy mechanism exists in this file to reuse instead.
                await ExecuteWithBusyOverlay($"Loading saved configuration \"{config?.ConfigName}\"", async helper =>
                {
                    await vm.LoadSavedConfigurationAsync(config);
                });
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "GLBalanceConfigurator.LoadSelectedSavedConfigurationAsync");
            }
        }

        private void BtnSaveNewConfig_Click(object sender, RoutedEventArgs e)
        {
            LogUtility.LogDebug("GLBalanceConfigurator.BtnSaveNewConfig_Click invoked");
            TxtNewConfigName.Text = string.Empty;
            SaveNamePanel.Visibility = Visibility.Visible;
            TxtNewConfigName.Focus();
        }

        private void BtnCancelSaveNewConfig_Click(object sender, RoutedEventArgs e)
        {
            LogUtility.LogDebug("GLBalanceConfigurator.BtnCancelSaveNewConfig_Click invoked");
            SaveNamePanel.Visibility = Visibility.Collapsed;
        }

        private async void BtnConfirmSaveNewConfig_Click(object sender, RoutedEventArgs e)
        {
            LogUtility.LogDebug($"GLBalanceConfigurator.BtnConfirmSaveNewConfig_Click invoked - name={TxtNewConfigName.Text}");
            try
            {
                bool saved = await vm.SaveNewConfigurationAsync(TxtNewConfigName.Text);
                if (saved)
                    SaveNamePanel.Visibility = Visibility.Collapsed;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "GLBalanceConfigurator.BtnConfirmSaveNewConfig_Click");
            }
        }

        private async void BtnUpdateConfig_Click(object sender, RoutedEventArgs e)
        {
            LogUtility.LogDebug("GLBalanceConfigurator.BtnUpdateConfig_Click invoked");
            try
            {
                await vm.UpdateSelectedConfigurationAsync();
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "GLBalanceConfigurator.BtnUpdateConfig_Click");
            }
        }

        private async void BtnDeleteConfig_Click(object sender, RoutedEventArgs e)
        {
            var configName = vm.SelectedSavedConfig?.ConfigName;
            LogUtility.LogDebug($"GLBalanceConfigurator.BtnDeleteConfig_Click invoked - config={configName}");
            if (configName == null)
                return;

            try
            {
                bool? confirmed = await AppOverlayControl.ShowConfirmAsync($"Delete saved configuration \"{configName}\"?");
                if (confirmed == true)
                {
                    await vm.DeleteSelectedConfigurationAsync();
                    btnUpdateConfig.IsEnabled = false;
                    btnDeleteConfig.IsEnabled = false;
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "GLBalanceConfigurator.BtnDeleteConfig_Click");
            }
        }
    }
}
