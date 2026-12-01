using GLSense.Common;
using GLSense.Helpers;
using GLSense.Utilities;
using Microsoft.Web.WebView2.Core;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Threading;

#nullable enable
namespace GLSense.Views
{
    /// <summary>
    /// Interaction logic for GLDrilldownCustomization.xaml
    /// </summary>
    public partial class GLDrilldownCustomization : DpiAwareWindow
    {
        private Task? _webViewInitTask;
        private WebView2NavigationResilience? _resilience;
        public GLDrilldownCustomization()
        {
            LogUtility.LogDebug("GLDrilldownCustomization.ctor invoked");
            InitializeComponent();
            EnhancedDragDropHelper.EnableWindowDrag(this);

            MaxWidthCap = null;
            MaxHeightCap = null;


            webView.Loaded += WebView_Loaded;

            webView.NavigationCompleted += WebView_NavigationCompleted;

            Closed += GLDrilldownCustomization_Closed;
        }

        // See GLLogin.GLLogin_Closed for the full reasoning: WebView2 spins up a real
        // Chromium browser-process tree per environment, and nothing else in this app's
        // lifecycle ever tears it down without this - confirmed via Task Manager showing
        // dozens of orphaned msedgewebview2.exe processes accumulating across sessions.
        private void GLDrilldownCustomization_Closed(object? sender, EventArgs e)
        {
            try
            {
                LogUtility.LogDebug("GLDrilldownCustomization.GLDrilldownCustomization_Closed: disposing WebView2 control");

                webView.NavigationCompleted -= WebView_NavigationCompleted;

                if (webView.CoreWebView2 != null)
                {
                    _resilience?.Detach(webView.CoreWebView2);
                    webView.CoreWebView2.PermissionRequested -= CoreWebView2_PermissionRequested;
                }

                webView.Dispose();
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "GLDrilldownCustomization.GLDrilldownCustomization_Closed: WebView2 dispose failed");
            }
        }
        private async void WebView_Loaded(object sender, RoutedEventArgs e)
        {
            LogUtility.LogDebug("GLDrilldownCustomization.WebView_Loaded invoked");
            webView.Loaded -= WebView_Loaded; // prevent double init

            // CoreWebView2Environment creation spins up a real Chromium process tree and can
            // take several seconds cold; previously nothing was shown while it ran here either
            // (same gap as GLLogin - see WebView2Warmup for the full explanation). The
            // environment is shared/pre-warmed via WebView2Warmup (kicked off at ribbon load),
            // and both this window and GLLogin already pointed at the exact same
            // AppPaths.LoginBrowserLogsPath/options, so sharing one instance is also strictly
            // less wasteful than each window spinning up its own.
            using var initCancellation = new CancellationHelper();
            await ShowBusyOverlayAsync(initCancellation, "Initializing browser component...");
            try
            {
                // Retries while the browser profile folder is still in use (0x800700AA).
                _webViewInitTask = WebView2Warmup.EnsureCoreWebView2WithRetryAsync(webView,
                    () => AppOverlayControl.ShowBusyasyn("Waiting for the browser component to become available..."));
                await _webViewInitTask;

                // Hook device permission handler and diagnostics after CoreWebView2 is ready
                webView.CoreWebView2.PermissionRequested += CoreWebView2_PermissionRequested;

                // Cert-error bypass (scoped to this window's own server), retry-once, and
                // managed popup handling - see
                // docs/superpowers/specs/2026-08-10-webview2-navigation-resilience-design.md
                _resilience = new WebView2NavigationResilience(nameof(GLDrilldownCustomization), this);
                _resilience.Attach(webView.CoreWebView2, GetTrustedHosts);

                // Optional: turn on DevTools during development
                webView.CoreWebView2.Settings.AreDevToolsEnabled = true;

                // Diagnostics: log WebView2 runtime
                var version = webView.CoreWebView2.Environment.BrowserVersionString;
                LogUtility.LogDebug($"WebView2 BrowserVersion={version}");

                if (AppState.Instance.SelectedCube != null)
                {
                    string drilldownUrl = $"{AppState.Instance.LoginUrl.TrimEnd('/')}/web/public/cube/{AppState.Instance.SelectedCube.CubeId}/drilldown/launcher?jwtParam=";
                    string finalUrl = $"{drilldownUrl}{AppState.Instance.LoginToken}";

                    LogUtility.LogDebug($"GLDrilldownCustomization.WebView_Loaded: navigating to drilldown launcher for cubeId={AppState.Instance.SelectedCube.CubeId}");
                    using var cancellationHelper = new CancellationHelper();
                    webView.Visibility = Visibility.Hidden;
                    await ShowBusyOverlayAsync(cancellationHelper, "Loading Drilldown Customization");

                    try
                    {
                        await ConfigureFreshLauncherLoadAsync(webView.CoreWebView2);
                        var result = await _resilience!.NavigateWithRetryAsync(webView.CoreWebView2, finalUrl, cancellationHelper.GetToken());
                        if (!result.IsSuccess)
                        {
                            LogUtility.LogWarn($"GLDrilldownCustomization.WebView_Loaded: navigation to drilldown launcher failed after retry ({result.WebErrorStatus}).");
                            await AppOverlayControl.HideBusyAsync();
                            webView.Visibility = Visibility.Visible;
                            await AppOverlayControl.ShowErrorAsync("Unable to load the page. Please try again.");
                        }
                        // On success, the always-on WebView_NavigationCompleted handler below
                        // hides the busy overlay and restores visibility once
                        // document.readyState is complete.
                    }
                    catch (TaskCanceledException)
                    {
                        LogUtility.LogWarn("GLDrilldownCustomization.WebView_Loaded: navigation was cancelled.");
                        await AppOverlayControl.HideBusyAsync();
                        webView.Visibility = Visibility.Visible;
                    }
                }
                else
                {
                    LogUtility.LogDebug("GLDrilldownCustomization.WebView_Loaded: no selected cube, skipping navigation");
                    await AppOverlayControl.HideBusyAsync();
                    webView.Visibility = Visibility.Visible;
                }

            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "WebView2 initialization failed in GLDrilldownCustomization");
                if (webView.CoreWebView2 == null)
                    CommonFunctions.GLSenseMessage(WebView2Warmup.InitFailedMessage, System.Windows.Forms.MessageBoxIcon.Warning);
                await AppOverlayControl.HideBusyAsync();
                webView.Visibility = Visibility.Visible;
            }
        }

        // OISR-22803: a cached launcher page / service worker hid newly added Custom Formula actions.
        private static async Task ConfigureFreshLauncherLoadAsync(CoreWebView2 core)
        {
            try
            {
                await core.CallDevToolsProtocolMethodAsync(
                    "Network.setCacheDisabled",
                    "{\"cacheDisabled\":true}");
                await core.CallDevToolsProtocolMethodAsync(
                    "Network.setBypassServiceWorker",
                    "{\"bypass\":true}");

                LogUtility.LogDebug(
                    "GLDrilldownCustomization: bypassing the WebView2 cache and service worker for the launcher.");
            }
            catch (Exception ex)
            {
                LogUtility.LogWarn(
                    $"GLDrilldownCustomization: could not configure a fresh launcher load; continuing with normal navigation. {ex.Message}");
            }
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
                webView.Visibility = Visibility.Hidden; // ensure overlay is visible above WebView
            }, DispatcherPriority.Background);
        }
        private async void WebView_NavigationCompleted(object sender, CoreWebView2NavigationCompletedEventArgs e)
        {
            LogUtility.LogDebug($"GLDrilldownCustomization.WebView_NavigationCompleted invoked - IsSuccess={e.IsSuccess}");

            if (!e.IsSuccess)
            {
                // Logging for a failed navigation is now owned end-to-end by
                // WebView2NavigationResilience.NavigateWithRetryAsync and the failure
                // handling around it in WebView_Loaded - logging it again here as well
                // would just double it.
                await AppOverlayControl.HideBusyAsync();
                webView.Visibility = Visibility.Visible;
                return;
            }

            try
            {
                // Wait until document.readyState == complete
                string script = "document.readyState";
                string result = await webView.CoreWebView2.ExecuteScriptAsync(script);

                // result comes with quotes like "\"complete\""
                if (result.Contains("complete"))
                {
                    LogUtility.LogDebug("GLDrilldownCustomization.WebView_NavigationCompleted: document ready, showing content");
                    // Small buffer for SPA rendering
                    await Task.Delay(500);
                    await AppOverlayControl.HideBusyAsync();
                    webView.Visibility = Visibility.Visible;
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error checking document.readyState");
                await AppOverlayControl.HideBusyAsync();
                webView.Visibility = Visibility.Visible;
            }
        }
        private void CoreWebView2_PermissionRequested(object? sender, CoreWebView2PermissionRequestedEventArgs e)
        {
            try
            {
                LogUtility.LogDebug($"Permission requested: Kind={e.PermissionKind}, Uri={e.Uri}");

                // Decide what to allow
                switch (e.PermissionKind)
                {
                    case CoreWebView2PermissionKind.Microphone:
                    case CoreWebView2PermissionKind.Camera:
                    case CoreWebView2PermissionKind.Geolocation:
                    case CoreWebView2PermissionKind.MidiSystemExclusiveMessages:
                    case CoreWebView2PermissionKind.ClipboardRead:
                        {
                            e.State = CoreWebView2PermissionState.Allow;
                            e.Handled = true;
                            LogUtility.LogDebug($"Permission allowed: {e.PermissionKind}");
                            break;
                        }

                    default:
                        e.State = CoreWebView2PermissionState.Deny;
                        e.Handled = true;
                        LogUtility.LogWarn($"Permission denied: {e.PermissionKind}");
                        break;
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "PermissionRequested handler error");
                // Fail closed on error
                e.State = CoreWebView2PermissionState.Deny;
                e.Handled = true;
            }
        }
        // Trusted-host set for WebView2NavigationResilience's certificate-error bypass - this
        // window always talks to the same, already-authenticated server (AppState.Instance.LoginUrl).
        private IReadOnlyCollection<string> GetTrustedHosts()
        {
            try
            {
                var loginUrl = AppState.Instance.LoginUrl;
                if (string.IsNullOrWhiteSpace(loginUrl))
                    return Array.Empty<string>();

                return new[] { new Uri(loginUrl, UriKind.Absolute).Host };
            }
            catch (Exception ex)
            {
                LogUtility.LogDebug($"GLDrilldownCustomization.GetTrustedHosts: could not resolve host from '{AppState.Instance.LoginUrl}': {ex.Message}");
                return Array.Empty<string>();
            }
        }
        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            LogUtility.LogDebug("GLDrilldownCustomization.BtnClose_Click invoked");
            Close();
        }

        // Prevents a second click from starting a concurrent save while the first is still
        // running its own ShowBusyOverlayAsync/HideBusyAndShow*Async cycle on the shared
        // AppOverlayControl - same overlapping-async-operation shape found and fixed in
        // GLJobsMonitor.xaml.cs. (OISR-22349)
        private bool _actionInProgress;

        private async void BtnSaveLocally_Click(object sender, RoutedEventArgs e)
        {
            if (_actionInProgress)
                return;
            LogUtility.LogDebug("GLDrilldownCustomization.BtnSaveLocally_Click invoked");
            _actionInProgress = true;
            btnSaveLocally.IsEnabled = false;
            try
            {
                await BtnSaveLocally_ClickCore();
            }
            finally
            {
                _actionInProgress = false;
                btnSaveLocally.IsEnabled = true;
            }
        }

        private async Task BtnSaveLocally_ClickCore()
        {
            if (AppState.Instance.SelectedCube == null)
            {
                LogUtility.LogWarn("GLDrilldownCustomization.BtnSaveLocally_Click: no selected cube, aborting save.");
                // Hide webView for the same reason HideBusyAndShowWarnAsync does below - see its
                // comment. This path never starts the busy overlay, so webView is still visible
                // going in; without hiding it here too, this toast would show the same
                // WebView2-airspace symptom (only the header/footer dim, the WebView2 content
                // stays fully visible and un-blurred on top of the toast).
                webView.Visibility = Visibility.Hidden;
                await AppOverlayControl.ShowWarningAsync("No cube selected. Please select a cube first.");
                webView.Visibility = Visibility.Visible;
                return;
            }

            long cubeId = AppState.Instance.SelectedCube.CubeId;

            // Save replaces the workbook's whole saved copy for this cube, so confirm first if one
            // already exists - a habitual click on Save would otherwise silently overwrite it
            // (OISR-22815). Same "at least one column saved" rule as RibDDDeleteConfiguration_OnClick.
            // webView is hidden while the confirm is up for the airspace reason described above.
            bool hasExistingCustomization = DrilldownMetadataXmlStore
                .GetSavedTypeSummaries(AppState.Instance.ExcelApp?.ActiveWorkbook, cubeId)
                .Any(t => t.RecordCount >= 1);
            if (hasExistingCustomization)
            {
                webView.Visibility = Visibility.Hidden;
                var userAction = await AppOverlayControl.ShowConfirmAsync(
                    "This workbook already has saved customizations for this cube. Saving will overwrite them with the current customizations. Do you want to continue?");
                webView.Visibility = Visibility.Visible;
                if (userAction != true)
                {
                    LogUtility.LogDebug("GLDrilldownCustomization.BtnSaveLocally_Click: overwrite of existing local customization cancelled by user.");
                    return;
                }
            }

            using var cancellationHelper = new CancellationHelper();
            string response = string.Empty;

            try
            {
                await ShowBusyOverlayAsync(cancellationHelper, "Saving customizations to this workbook");

                // drilldownType is left empty (not omitted) to get metadata for ALL drilldown
                // types in one call. Omitting the query parameter entirely returned a 404
                // ("No endpoint GET /reporting/rest/secure/finance/drilldown-metadata.") - the
                // server's routing requires the drilldownType key to be present, even with an
                // empty value, to match this endpoint.
                string apiUrl = $"{AppState.Instance.LoginUrl.TrimEnd('/')}{AppConstants.RestSecure}drilldown-metadata?cubeId={cubeId}&drilldownType=";

                LogUtility.LogDebug($"GLDrilldownCustomization.BtnSaveLocally_Click: calling API {apiUrl}");
                response = await ApiHelper.ServerAPI(apiUrl, "Form", "", "GET", cancellationHelper.GetToken())
                    ?? string.Empty;

                ValidateTransportResponse(response);

                var parsed = ApiResponseHelper.Parse<JsonElement>(response, JsonGlobals.Options);

                if (!parsed.IsSuccess)
                {
                    LogUtility.LogWarn($"GLDrilldownCustomization.BtnSaveLocally_Click: API returned failure - {parsed.ErrorMessage}");
                    await HideBusyAndShowErrorAsync(
                        string.IsNullOrWhiteSpace(parsed.ErrorMessage) ? "Failed to fetch drilldown metadata." : parsed.ErrorMessage);
                    return;
                }

                DrilldownMetadataXmlStore.Save(AppState.Instance.ExcelApp?.ActiveWorkbook, cubeId, response);

                LogUtility.LogDebug("GLDrilldownCustomization.BtnSaveLocally_Click: drilldown metadata saved locally successfully");
                await HideBusyAndShowSuccessAsync("Customizations saved to this workbook. They'll travel with it whenever it's shared or shipped.");
            }
            catch (OperationCanceledException)
            {
                LogUtility.LogWarn("GLDrilldownCustomization.BtnSaveLocally_Click: operation cancelled by user.");
                await HideBusyAndShowWarnAsync("Save cancelled.");
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "GLDrilldownCustomization.BtnSaveLocally_Click");
                LogUtility.LogRawJson("GLDrilldownCustomization.BtnSaveLocally_Click - error response", response);
                await HideBusyAndShowErrorAsync($"Failed to save customizations: {ex.Message}");
            }
        }

        // ShowBusyOverlayAsync hides the WebView2 control while the busy spinner is up (see
        // its Dispatcher.InvokeAsync block above). WebView2 hosts its own native child HWND,
        // which WPF's compositor always paints on top of everything in the WPF visual tree -
        // including AppOverlayControl's blur/dim/Panel.ZIndex - regardless of Z-order (the
        // classic WPF "airspace" limitation). So AppOverlayControl.ApplyBlurToSiblings() can
        // only ever dim its WPF-drawn siblings (the header/footer Borders); it can never touch
        // WebView2's own rendered pixels. The only real fix is what ShowBusyOverlayAsync
        // already does: hide webView outright while anything needs to visually cover that
        // area, and only show it again once nothing is covering it anymore.
        //
        // ShowErrorAsync/ShowSuccessAsync/ShowWarningAsync don't return until the toast itself
        // has actually been dismissed (auto-timeout or the user clicking its own close button)
        // - see AppOverlay.ShowToastAsync's TaskCompletionSource. So webView must stay hidden
        // across BOTH the busy spinner AND the toast, and only come back after the toast
        // await below completes - restoring it any earlier (e.g. right after HideBusyAsync,
        // before the toast) would let webView repaint over the content area while the toast is
        // still up, exactly reproducing the same partial-blur symptom.
        private async Task HideBusyAndShowErrorAsync(string errorMsg)
        {
            await AppOverlayControl.HideBusyAsync();
            if (!string.IsNullOrWhiteSpace(errorMsg))
            {
                await AppOverlayControl.ShowErrorAsync(errorMsg);
            }
            webView.Visibility = Visibility.Visible;
        }

        private async Task HideBusyAndShowSuccessAsync(string successMsg)
        {
            await AppOverlayControl.HideBusyAsync();
            if (!string.IsNullOrWhiteSpace(successMsg))
            {
                await AppOverlayControl.ShowSuccessAsync(successMsg);
            }
            webView.Visibility = Visibility.Visible;
        }

        private async Task HideBusyAndShowWarnAsync(string warnMsg)
        {
            await AppOverlayControl.HideBusyAsync();
            if (!string.IsNullOrWhiteSpace(warnMsg))
            {
                await AppOverlayControl.ShowWarningAsync(warnMsg);
            }
            webView.Visibility = Visibility.Visible;
        }

        // Mirrors GLUserConfig.ValidateTransportResponse - checks for empty/HTML/401/error
        // strings that ApiResponseHelper.Parse would otherwise fail to explain clearly.
        private static void ValidateTransportResponse(string response)
        {
            if (string.IsNullOrWhiteSpace(response))
            {
                throw new InvalidOperationException("Empty API response.");
            }

            if (response.IndexOf("(401)", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                throw new UnauthorizedAccessException("Session expired.");
            }

            if (response.StartsWith("Error", StringComparison.OrdinalIgnoreCase) ||
                response.IndexOf("<!DOCTYPE", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                throw new InvalidOperationException(response);
            }
        }

        private void Header_MouseLeftButtonDown(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            if (e.ClickCount > 1 || WindowState == WindowState.Maximized)
                return;

            if (e.LeftButton == System.Windows.Input.MouseButtonState.Pressed)
            {
                try
                {
                    DragMove();
                }
                catch (Exception ex)
                {
                    // ignore drag failures (e.g. race with mouse-up), but log for diagnostics.
                    LogUtility.LogWarn($"GLDrilldownCustomization.Header_MouseLeftButtonDown: DragMove failed (ignored): {ex.Message}");
                }
            }
        }
    }
}
#nullable disable

