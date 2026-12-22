// GLInstallerUpdate.xaml.cs in GLSense.Addin.Core (OISR-23238)
// The installer update window: offer -> download and check -> (Download only) saved, or (Install) confirm -> start
// the updater -> close; any block or failure -> problem panel with Why / What to do / Copy details for IT.
// Also shows an updater failure at the next Excel start (ShowUpdaterResult).
// UI is only touched through Ui(...): after an await this add-in can resume off the WPF thread.
using GLSense.Addin.Core.Infrastructure;
using GLSense.Addin.Core.Utilities.InstallerUpdate;
using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;

namespace GLSense.Addin.Core.Views
{
    public partial class GLInstallerUpdate : BaseWindow
    {
        internal enum WindowResult { NotNow, Downloaded, InstallStarted, Blocked, Failed }

        private readonly InstallerOffer _offer;
        private CancellationTokenSource _cts;
        private string _installer;        // verified installer (InstallerUpdate folder, or Downloads after Download only)
        private string _details = "";     // "Copy details for IT"
        private bool _busy;

        internal WindowResult Result { get; private set; } = WindowResult.NotNow;

        internal GLInstallerUpdate(InstallerOffer offer)
        {
            InitializeComponent();
            _offer = offer;
            ShowOffer();
        }

        /// <summary>Window for an updater result read at Excel start (failure / block only).</summary>
        private GLInstallerUpdate(UpdaterResult r)
        {
            InitializeComponent();
            string file = r.Msi != null && File.Exists(r.Msi) ? r.Msi : null;
            _installer = file;
            _details = InstallerUpdateState.DetailsForIt(r.Product ?? "GLSense", null, r.Outcome, r.Msi, null, null, r.ExitCode, r.EventId, null, r.Detail, r.Log);
            ShowProblem(r.Outcome, r.Product ?? "GLSense", file, "GLSense could not be updated");
        }

        /// <summary>At Excel start: show the updater's result.json, if any, once Excel is idle.</summary>
        internal static void ShowPendingResultWhenIdle()
        {
            try
            {
                Application.Current?.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>
                {
                    try { ShowUpdaterResult(InstallerUpdateState.ForCurrentUser().TakeResult()); }
                    catch (Exception ex) { ServiceLocator.Logger?.LogException(ex, "GLInstallerUpdate.ShowPendingResultWhenIdle"); }
                }));
            }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"GLInstallerUpdate: could not schedule the result check: {ex.Message}"); }
        }

        /// <summary>Called once at Excel start with the updater's result.json content.</summary>
        internal static void ShowUpdaterResult(UpdaterResult r)
        {
            if (r == null) return;
            ServiceLocator.Logger?.LogInfo($"GLInstallerUpdate: updater result {r.Outcome} (exit {r.ExitCode}) {r.Detail}");
            if (InstallerOutcome.IsSuccess(r.Outcome))
            {
                string extra = r.Outcome == InstallerOutcome.InstalledRestartNeeded ? " Restart Windows to finish." : "";
                Utilities.CommonFunctions.GLSenseMessage($"GLSense was updated.{extra}", MessageBoxImage.Information);
                return;
            }
            if (r.Outcome == InstallerOutcome.Cancelled) return;
            new GLInstallerUpdate(r).ShowDialog();
        }

        // ---------- panels ----------

        private void ShowOffer()
        {
            string installed = _offer.InstalledDate.HasValue ? $"{_offer.InstalledVersion} ({Date(_offer.InstalledDate.Value)})".Trim() : "an earlier version";
            TxtInstalled.Text = installed;
            string size = _offer.Info?.Size > 0 ? $"     {_offer.Info.Size.Value / (1024.0 * 1024.0):0.#} MB" : "";
            TxtAvailable.Text = $"{_offer.Info?.Version} ({Date(_offer.AvailableDate)}){size}".Trim();

            var pre = _offer.PreCheck;
            if (pre?.Warning != null) { TxtWarning.Text = pre.Warning; TxtWarning.Visibility = Visibility.Visible; }
            if (pre != null && !pre.CanInstall)
            {
                StepsPanel.Visibility = Visibility.Collapsed;
                ChkReopen.Visibility = Visibility.Collapsed;
                TxtOfferWhy.Text = InstallerOutcome.Why(pre.Outcome, _offer.Product);
                TxtOfferWhat.Text = InstallerOutcome.WhatToDo(pre.Outcome);
                OfferBlockedPanel.Visibility = Visibility.Visible;
                _details = Details(pre.Outcome, null, null);
                ServiceLocator.Logger?.LogInfo($"GLInstallerUpdate: install not offered - {pre.Outcome}.");
                _offer.State.SaveState(_offer.AvailableDate, pre.Outcome);   // shown once per installer date
                Buttons(download: true, copy: true, notNow: true);
            }
            else Buttons(install: true, download: true, notNow: true);
            ShowPanel(OfferPanel);
        }

        private void ShowWorking(string text, string detail = "", double? percent = null) => Ui(() =>
        {
            TxtWorking.Text = text;
            TxtWorkingDetail.Text = detail;
            WorkingProgress.IsIndeterminate = percent == null;
            if (percent != null) WorkingProgress.Value = percent.Value;
            ShowPanel(WorkingPanel);
            Buttons(cancel: true);
        });

        private void ShowProblem(string outcome, string product, string file, string title = null) => Ui(() =>
        {
            TxtProblemTitle.Text = title ?? $"{product} can't be updated from Excel on this computer";
            TxtWhy.Text = InstallerOutcome.Why(outcome, product);
            TxtWhat.Text = InstallerOutcome.WhatToDo(outcome);
            TxtProblemFile.Text = file ?? "";
            ProblemFileCaption.Visibility = TxtProblemFile.Visibility = file != null ? Visibility.Visible : Visibility.Collapsed;
            TxtCopied.Visibility = Visibility.Collapsed;
            ShowPanel(ProblemPanel);
            Buttons(openFolder: file != null, copy: true, close: true);
        });

        private void ShowPanel(UIElement panel)
        {
            foreach (var p in new UIElement[] { OfferPanel, WorkingPanel, ConfirmPanel, SavedPanel, ProblemPanel })
                p.Visibility = p == panel ? Visibility.Visible : Visibility.Collapsed;
        }

        private void Buttons(bool install = false, bool download = false, bool notNow = false, bool cont = false,
            bool openFolder = false, bool copy = false, bool cancel = false, bool close = false)
        {
            BtnInstall.Visibility = V(install);
            BtnDownload.Visibility = V(download);
            BtnNotNow.Visibility = V(notNow);
            BtnContinue.Visibility = V(cont);
            BtnOpenFolder.Visibility = V(openFolder);
            BtnCopyDetails.Visibility = V(copy);
            BtnCancel.Visibility = V(cancel);
            BtnClose.Visibility = V(close);
            BtnNotNow.IsDefault = notNow;
            BtnClose.IsDefault = close;
        }

        private static Visibility V(bool b) => b ? Visibility.Visible : Visibility.Collapsed;
        private static string Date(DateTime d) => d.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture);

        private void Ui(Action a)
        {
            if (Dispatcher.CheckAccess()) a(); else Dispatcher.Invoke(a);
        }

        private string Details(string outcome, VerifyResult v, StartResult s) =>
            InstallerUpdateState.DetailsForIt(_offer.Product, _offer.Info, outcome, _installer, v?.Sha256, v?.Signer, null, s?.EventId, s?.RuleId,
                v?.Detail ?? s?.Detail, null);

        // ---------- actions ----------

        private void ChkReopen_Changed(object sender, RoutedEventArgs e)
        {
            if (TxtStepReopen != null) TxtStepReopen.Visibility = V(ChkReopen.IsChecked == true);
        }

        private async void BtnDownload_Click(object sender, RoutedEventArgs e) => await DownloadAndCheckAsync(install: false);
        private async void BtnInstall_Click(object sender, RoutedEventArgs e) => await DownloadAndCheckAsync(install: true);

        private async Task DownloadAndCheckAsync(bool install)
        {
            if (_busy) return;
            _busy = true;
            try
            {
                _cts = new CancellationTokenSource();
                string target = InstallerUpdateFlow.DownloadTarget(_offer);
                ShowWorking("Downloading the installer...", "", 0);
                long lastShown = -1;
                string error = await InstallerUpdateClient.DownloadAsync(_offer.LoginUrl, _offer.LoginToken, _offer.AddonKey, _offer.Info, target,
                    (done, total) =>
                    {
                        if (done - lastShown < 256 * 1024 && done != total) return;
                        lastShown = done;
                        string text = total > 0 ? $"{done / 1048576.0:0.0} of {total / 1048576.0:0.0} MB" : $"{done / 1048576.0:0.0} MB";
                        double? pct = total > 0 ? 100.0 * done / total : (double?)null;
                        Dispatcher.BeginInvoke(new Action(() => { TxtWorkingDetail.Text = text; if (pct != null) WorkingProgress.Value = pct.Value; }));
                    }, _cts.Token);

                if (error != null)
                {
                    ServiceLocator.Logger?.LogWarn($"GLInstallerUpdate: download failed - {error}");
                    _details = InstallerUpdateState.DetailsForIt(_offer.Product, _offer.Info, InstallerOutcome.DownloadFailed, null, null, null, null, null, null, error, null);
                    Result = WindowResult.Failed;
                    ShowProblem(InstallerOutcome.DownloadFailed, _offer.Product, null, "The installer could not be downloaded");
                    return;
                }

                ShowWorking("Checking the installer...");
                VerifyResult v = await Task.Run(() => InstallerVerifier.Verify(target, _offer.Info?.Size, _offer.Info?.Sha256));
                _installer = target;
                if (v.Outcome != null)
                {
                    ServiceLocator.Logger?.LogWarn($"GLInstallerUpdate: installer check failed - {v.Outcome}: {v.Detail}");
                    _details = Details(v.Outcome, v, null);
                    if (v.Outcome == InstallerOutcome.VerificationFailed) TryDelete(target);   // never leave a bad installer around
                    Result = InstallerOutcome.IsBlocked(v.Outcome) ? WindowResult.Blocked : WindowResult.Failed;
                    if (Result == WindowResult.Blocked) _offer.State.SaveState(_offer.AvailableDate, v.Outcome);
                    ShowProblem(v.Outcome, _offer.Product, null);
                    return;
                }
                ServiceLocator.Logger?.LogInfo($"GLInstallerUpdate: installer verified (SHA256 {v.Sha256}, signer {v.Signer}).");
                _details = Details(null, v, null);

                if (!install)
                {
                    _installer = InstallerUpdateFlow.CopyToDownloads(target);
                    _details = Details("Downloaded", v, null);
                    _offer.State.SaveState(_offer.AvailableDate, InstallerOutcome.Downloaded);
                    Result = WindowResult.Downloaded;
                    bool blocked = _offer.PreCheck != null && !_offer.PreCheck.CanInstall;
                    Ui(() =>
                    {
                        TxtSaved.Text = $"Saved to {_installer}";
                        TxtSavedHint.Text = blocked
                            ? "Send it to your IT team, with the details from Copy details for IT."
                            : "Close Excel, then double-click the file to install it.";
                        ShowPanel(SavedPanel);
                        Buttons(openFolder: true, copy: blocked, close: true);
                    });
                    return;
                }

                Ui(() => { ShowPanel(ConfirmPanel); Buttons(cont: true, cancel: true); });
            }
            catch (OperationCanceledException)
            {
                ServiceLocator.Logger?.LogInfo("GLInstallerUpdate: download cancelled by the user.");
                Ui(ShowOffer);
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "GLInstallerUpdate.DownloadAndCheckAsync");
                _details = InstallerUpdateState.DetailsForIt(_offer.Product, _offer.Info, InstallerOutcome.UpdaterError, _installer, null, null, null, null, null, ex.Message, null);
                Result = WindowResult.Failed;
                ShowProblem(InstallerOutcome.UpdaterError, _offer.Product, null);
            }
            finally { _busy = false; }
        }

        private async void BtnContinue_Click(object sender, RoutedEventArgs e)
        {
            if (_busy) return;
            _busy = true;
            try
            {
                bool relaunch = ChkReopen.IsChecked == true;
                ShowWorking("Starting the installer...");
                Ui(() => BtnCancel.Visibility = Visibility.Collapsed);
                StartResult s = await InstallerUpdateFlow.StartUpdaterAsync(_offer, _installer, relaunch);
                if (s.Outcome == null)
                {
                    Result = WindowResult.InstallStarted;
                    Ui(Close);   // the caller asks Excel to quit
                    return;
                }
                // Excel stays open. Keep a copy where the user finds it, for a manual install or IT.
                try { _installer = InstallerUpdateFlow.CopyToDownloads(_installer); } catch { }
                _details = Details(s.Outcome, null, s);
                Result = InstallerOutcome.IsBlocked(s.Outcome) ? WindowResult.Blocked : WindowResult.Failed;
                if (Result == WindowResult.Blocked) _offer.State.SaveState(_offer.AvailableDate, s.Outcome);
                ShowProblem(s.Outcome, _offer.Product, _installer);
            }
            finally { _busy = false; }
        }

        private void BtnNotNow_Click(object sender, RoutedEventArgs e)
        {
            NotNow();
            Close();
        }

        private void NotNow()
        {
            if (Result != WindowResult.NotNow || _offer == null || OfferPanel.Visibility != Visibility.Visible) return;
            if (_offer.PreCheck == null || _offer.PreCheck.CanInstall) _offer.State.SaveState(_offer.AvailableDate, InstallerOutcome.NotNow);
            ServiceLocator.Logger?.LogInfo("GLInstallerUpdate: user chose Not now.");
        }

        private void BtnCancel_Click(object sender, RoutedEventArgs e)
        {
            if (_cts != null && !_cts.IsCancellationRequested && WorkingPanel.Visibility == Visibility.Visible) { _cts.Cancel(); return; }
            if (ConfirmPanel.Visibility == Visibility.Visible) ShowOffer();
        }

        private void BtnOpenFolder_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (_installer != null && File.Exists(_installer)) Process.Start("explorer.exe", $"/select,\"{_installer}\"");
                else if (_installer != null) Process.Start("explorer.exe", $"\"{Path.GetDirectoryName(_installer)}\"");
            }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"GLInstallerUpdate: open folder failed: {ex.Message}"); }
        }

        private void BtnCopyDetails_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Clipboard.SetText(_details ?? "");
                ServiceLocator.Logger?.LogInfo("GLInstallerUpdate: details for IT copied:" + Environment.NewLine + _details);
                TxtCopied.Visibility = Visibility.Visible;
            }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"GLInstallerUpdate: copy failed: {ex.Message}"); }
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e) => Close();
        private void BtnHeaderClose_Click(object sender, RoutedEventArgs e) => Close();

        protected override void OnClosing(CancelEventArgs e)
        {
            if (_busy && WorkingPanel.Visibility == Visibility.Visible && BtnCancel.Visibility != Visibility.Visible)
            {
                e.Cancel = true;   // starting the updater: wait for it
                return;
            }
            _cts?.Cancel();
            NotNow();   // closing the offer = Not now
            base.OnClosing(e);
        }

        private void TitleBar_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            try { if (e.LeftButton == MouseButtonState.Pressed) DragMove(); } catch { }
        }

        private static void TryDelete(string path)
        {
            try { if (File.Exists(path)) File.Delete(path); } catch { }
        }
    }
}
