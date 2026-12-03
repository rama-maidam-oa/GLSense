using ControlzEx.Standard;
using GLSense.Helpers;
using GLSense.Models;
using GLSense.Repositories;
using GLSense.Utilities;
using Microsoft.Web.WebView2.Core;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Web;
using System.Windows;
using System.Xml.Linq;

namespace GLSense.Views
{
#nullable enable
    /// <summary>
    /// Interaction logic for GLLogin.xaml
    /// </summary>
    public partial class GLLogin : DpiAwareWindow, INotifyPropertyChanged
    {
        private bool xlEdgePermission;
        private Task? _webViewInitTask;
        private CancellationHelper? _activeCancellation;
        private WebView2NavigationResilience? _resilience;

        // Backing field
        private ServerInfo? _selectedServer;
        public List<ServerInfo>? ServerList { get; set; }
        // Property with custom setter logic
        public ServerInfo? SelectedServer
        {
            get => _selectedServer;
            set
            {
                _selectedServer = value;
                txtServer.Text = value?.Address ?? string.Empty;
                OnPropertyChanged();
            }
        }
        public GLLogin()
        {
            InitializeComponent();
            EnhancedDragDropHelper.EnableWindowDrag(this);

            DataContext = this;

            // When user confirms a valid selection
            cmbServer.SelectionCommitted += async (obj) =>
            {
                await CmbServer_SelectionCommitted(obj);
            };

            // When user leaves an invalid entry
            cmbServer.InvalidSelection += async (invalidText) =>
            {
                await Dispatcher.InvokeAsync(() =>
                {
                    AppOverlayControl.ShowWarning($"Invalid server name: '{invalidText}'. Please select a valid one.");
                });

                SelectedServer = null;
                txtServer.Text = string.Empty;
                await NavigateToBlankPageAsync();
            };

            Loaded += GLLogin_Loaded;
            webView.Loaded += WebView_Loaded;
            Closed += GLLogin_Closed;
        }

        // WebView2 spins up a real Chromium browser-process tree (browser + GPU + network
        // service + renderer(s) + crashpad handler) per environment - without disposing the
        // control, that whole tree is orphaned every time this window closes, since nothing
        // else in this app's lifecycle ever tears it down. Confirmed via Task Manager: dozens
        // of stray msedgewebview2.exe processes accumulate across sessions with this missing.
        // Unsubscribing the CoreWebView2 event handlers first avoids them firing against a
        // control that's mid-disposal.
        private void GLLogin_Closed(object? sender, EventArgs e)
        {
            try
            {
                LogUtility.LogDebug("GLLogin.GLLogin_Closed: disposing WebView2 control");

                if (webView.CoreWebView2 != null)
                {
                    _resilience?.Detach(webView.CoreWebView2);
                    webView.CoreWebView2.PermissionRequested -= CoreWebView2_PermissionRequested;
                    webView.CoreWebView2.NavigationCompleted -= WebView_NavigationCompleted;
                }

                webView.Dispose();
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "GLLogin.GLLogin_Closed: WebView2 dispose failed");
            }
        }

        public event PropertyChangedEventHandler? PropertyChanged;
        protected virtual void OnPropertyChanged([CallerMemberName] string? propertyName = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
        private async Task ShowBusyOverlayAsync(CancellationHelper helper, string message)
        {
            await Dispatcher.InvokeAsync(() =>
            {
                webView.Visibility = Visibility.Collapsed;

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
            });
        }
        private void GLLogin_Loaded(object sender, RoutedEventArgs e)
        {
            if (!File.Exists(AppPaths.TempUrlsPath))
            {
                Dispatcher.InvokeAsync(() =>
                {
                    AppOverlayControl.ShowWarning("Server list path is not configured.");
                });

                return;
            }
            LoadServerList();

        }
        private void LoadServerList()
        {
            try
            {
                var doc = XDocument.Load(AppPaths.TempUrlsPath);
                ServerList = doc.Descendants("URL")
                    .Select(x => new ServerInfo
                    {
                        Name = (string)x.Element("Name"),
                        Address = (string)x.Element("Address"),
                        DefaultURL = (bool?)x.Element("DefaultURL") ?? false
                    })
                    .OrderByDescending(s => s.DefaultURL)  // true (DefaultURL) first
                    .ThenBy(s => s.Name, StringComparer.OrdinalIgnoreCase)  // then sort by Name
                    .ToList();

                cmbServer.ItemsSource = ServerList;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Failed to load server list");
                Dispatcher.InvokeAsync(() =>
                {
                    AppOverlayControl.ShowWarning("Failed to load server list.");
                });
            }
        }
        private async void WebView_Loaded(object sender, RoutedEventArgs e)
        {
            webView.Loaded -= WebView_Loaded; // prevent double init

            using (new LogUtility.LogScope("WebView2 Initialization"))
            {
                // CoreWebView2Environment creation spins up a real Chromium process tree and
                // can take several seconds cold; previously nothing was shown while it ran, so
                // this whole area just sat blank (the root cause behind WindowDelay.gif - the
                // Instance/URL row is plain WPF and rendered instantly, while this WebView2
                // area waited on the environment with zero feedback). The environment itself is
                // now shared/pre-warmed via WebView2Warmup (kicked off at ribbon load), so this
                // mostly just awaits an already-in-flight or already-completed task.
                webView.Visibility = Visibility.Collapsed;
                AppOverlayControl.ShowBusyasyn("Initializing browser component...");
                try
                {
                    // Retries while the browser profile folder is still in use (0x800700AA).
                    _webViewInitTask = WebView2Warmup.EnsureCoreWebView2WithRetryAsync(webView,
                        () => AppOverlayControl.ShowBusyasyn("Waiting for the browser component to become available..."));
                    await _webViewInitTask;

                    // Hook device permission handler and diagnostics after CoreWebView2 is ready
                    webView.CoreWebView2.PermissionRequested += CoreWebView2_PermissionRequested;
                    webView.CoreWebView2.NavigationCompleted += WebView_NavigationCompleted;

                    // Cert-error bypass (scoped to the customer's own configured server),
                    // retry-once, and managed popup handling for SSO/SAML/OIDC redirects -
                    // see docs/superpowers/specs/2026-08-10-webview2-navigation-resilience-design.md
                    _resilience = new WebView2NavigationResilience(nameof(GLLogin), this);
                    _resilience.Attach(webView.CoreWebView2, GetTrustedHosts);

                    // Optional: turn on DevTools during development
                    webView.CoreWebView2.Settings.AreDevToolsEnabled = true;

                    // Diagnostics: log WebView2 runtime and SSO setting
                    var version = webView.CoreWebView2.Environment.BrowserVersionString;
                    LogUtility.LogDebug($"WebView2 BrowserVersion={version}");
                    LogUtility.LogDebug("AllowSingleSignOnUsingOSPrimaryAccount=True");

                }
                catch (Exception ex)
                {
                    LogUtility.LogException(ex, "WebView2 initialization failed in GLLogin");
                    CommonFunctions.GLSenseMessage(WebView2Warmup.InitFailedMessage, System.Windows.Forms.MessageBoxIcon.Warning);
                    Close();
                }
                finally
                {
                    await AppOverlayControl.HideBusyAsync();
                    webView.Visibility = Visibility.Visible;
                }
            }
        }

        private void CoreWebView2_PermissionRequested(object? sender, CoreWebView2PermissionRequestedEventArgs e)
        {
            using (new LogUtility.LogScope("CoreWebView2_PermissionRequested"))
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
        }
        private async Task NavigateToBlankPageAsync()
        {
            try
            {
                await EnsureWebViewInitializedAsync();

                var tcs = new TaskCompletionSource<bool>();

                void Handler(object sender, CoreWebView2NavigationCompletedEventArgs e)
                {
                    webView.CoreWebView2.NavigationCompleted -= Handler;
                    tcs.TrySetResult(true);
                }

                webView.CoreWebView2.NavigationCompleted += Handler;
                webView.CoreWebView2.Navigate("about:blank");

                await tcs.Task;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Login: NavigateToBlankPage");
            }
        }

        private async Task CmbServer_SelectionCommitted(object obj)
        {
            if (obj is not ServerInfo selected)
                return;

            SelectedServer = selected;
            txtServer.Text = selected.Address;

            // 1. Stop & clean up any previous (very rare in Loaded, but good habit)
            _activeCancellation?.Cancel();
            _activeCancellation = null;

            using var cts = new CancellationHelper();
            _activeCancellation = cts;

            try
            {
                await ShowBusyOverlayAsync(cts, "Connecting to server...");

                await NavigateToBlankPageAsync();

                // 🟢 Actually navigate — will trigger busy period
                if (selected.Address != null)
                    await NavigateToServerAsync(selected.Address, cts);
            }
            catch (TaskCanceledException)
            {
                // Handle cancel (optional)
                LogUtility.LogDebug("GLLogin.CmbServer_SelectionCommitted: navigation cancelled (TaskCanceledException) - returning to blank page");
                await NavigateToBlankPageAsync();
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Login: SelectionCommitted navigation failed");
            }
            finally
            {
                if (_activeCancellation == cts)
                {
                    _activeCancellation = null;
                }
            }
        }

        private async Task NavigateToServerAsync(string address, CancellationHelper cts)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(address))
                {
                    await EnsureWebViewInitializedAsync();

                    try
                    {
                        var result = await _resilience!.NavigateWithRetryAsync(
                            webView.CoreWebView2, address.Trim() + "?finance_excel=Y", cts.GetToken());

                        if (!result.IsSuccess)
                        {
                            LogUtility.LogWarn($"Login: navigation to '{address}' failed after retry ({result.WebErrorStatus}).");
                            await NavigateToBlankPageAsync();
                            await AppOverlayControl.ShowErrorAsync("Unable to load the page. Please try again.");
                        }
                    }
                    catch (TaskCanceledException)
                    {
                        LogUtility.LogWarn("Navigation was cancelled by the user.");
                        await NavigateToBlankPageAsync();
                    }
                }
                else
                {
                    await NavigateToBlankPageAsync();
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Login: NavigateToServer");
            }
            finally
            {
                // 🟢 Hide busy overlay safely on UI thread
                // Dispatcher.InvokeAsync(async () => ...) doesn't wait for the inner Task - the
                // DispatcherOperation completes as soon as the delegate hits its first await, so
                // "webView.Visibility = Visible" could run (or this whole await return) before
                // HideBusyAsync actually finished. Route through a named async local function +
                // a non-async delegate so Task.Unwrap() awaits the real completion (see
                // GLWaitWindow.ShowConfirmToastAsync for the same pattern).
                async Task HideBusyAndShowWebView()
                {
                    await AppOverlayControl.HideBusyAsync();
                    webView.Visibility = Visibility.Visible;
                }
                await Dispatcher.InvokeAsync(HideBusyAndShowWebView).Task.Unwrap();
            }
        }

        // Trusted-host set for WebView2NavigationResilience's certificate-error bypass -
        // re-read at bypass time, so switching the server dropdown selection updates it
        // without needing to re-attach anything.
        private IReadOnlyCollection<string> GetTrustedHosts()
        {
            try
            {
                var address = SelectedServer?.Address;
                if (string.IsNullOrWhiteSpace(address))
                    return Array.Empty<string>();

                return new[] { new Uri(address, UriKind.Absolute).Host };
            }
            catch (Exception ex)
            {
                LogUtility.LogDebug($"GLLogin.GetTrustedHosts: could not resolve host from '{SelectedServer?.Address}': {ex.Message}");
                return Array.Empty<string>();
            }
        }
        private async Task EnsureWebViewInitializedAsync()
        {
            if (_webViewInitTask != null)
                await _webViewInitTask;

            while (webView.CoreWebView2 == null)
                await Task.Delay(50); // Wait until CoreWebView2 is ready
        }

        private async void WebView_NavigationCompleted(object sender, CoreWebView2NavigationCompletedEventArgs e)
        {
            if (!string.IsNullOrWhiteSpace(AppState.Instance.LoginToken))
                return;

            if (!e.IsSuccess)
            {
                // Logging for a failed navigation is now owned end-to-end by
                // WebView2NavigationResilience.NavigateWithRetryAsync (attempt-level LogWarn
                // during the retry, final LogWarn on the caller side after it gives up) -
                // logging it again here as well would just double it.
                return;
            }

            var src = webView.Source?.ToString() ?? string.Empty;
            if (!IsLoginSuccessView(src))
                return;

            using (new LogUtility.LogScope("WebView_NavigationCompleted"))
            {
                LogUtility.LogDebug("Document Title: " + webView.CoreWebView2?.DocumentTitle ?? "");
                LogUtility.LogDebug("URL: " + webView.Source?.ToString() ?? "");

                // 1. Stop & clean up any previous (very rare in Loaded, but good habit)
                _activeCancellation?.Cancel();
                _activeCancellation = null;

                using var cts = new CancellationHelper();
                _activeCancellation = cts;

                try
                {
                    try
                    {
                        await ShowBusyOverlayAsync(cts, "Login Success! Fetching Cube Details...");
                        AppState.Instance.LoginUrl = CleanLoginUrl(txtServer.Text.Trim());

                        await ExtractLoginCookies(src);
                        if (string.IsNullOrEmpty(AppState.Instance.LoginToken))
                        {
                            await ShowErrorAndCloseAsync("Cookies configuration missing.");
                            return;
                        }

                        var apiResult = await ProcessApiAfterLogin(cts.GetToken());

                        //XlEdge Login If Exists
                        InvokeXlEdgeLogin();
                        //Ends XLEdge Login

                        await HandleApiResult(apiResult, cts.GetToken());
                    }
                    finally
                    {
                        await AppOverlayControl.HideBusyAsync();
                    }
                }
                catch (Exception ex)
                {
                    LogUtility.LogException(ex, "Login: Navigation Completed");
                }
                finally
                {
                    if (_activeCancellation == cts)
                    {
                        _activeCancellation = null;
                    }
                }
            }
        }

        private static bool IsLoginSuccessView(string src)
        {
            return !string.IsNullOrEmpty(src) &&
                   src.IndexOf("finance-excel-login-success-view", StringComparison.OrdinalIgnoreCase) >= 0;
        }
        private static string CleanLoginUrl(string url)
        {
            var patterns = new[] { "/bypass-saml-login-flow", "/bypass-sso-login-flow" };
            var cleanUrl = url.ToLowerInvariant();
            foreach (var pattern in patterns)
                cleanUrl = cleanUrl.Replace(pattern, "");
            return cleanUrl.TrimEnd('/', '\\');  // Note: May need case-preserving logic if original casing matters
        }

        private async Task ExtractLoginCookies(string src)
        {
            if (webView.CoreWebView2 == null) return;
            bool XLEdgeKey = false;
            try
            {
                var browserCookies = await webView.CoreWebView2.CookieManager.GetCookiesAsync(src);
                foreach (var c in browserCookies)
                {
                    if (c == null || string.IsNullOrEmpty(c.Name) || string.IsNullOrEmpty(c.Value)) continue;
                    var name = c.Name.ToUpper();
                    switch (name)
                    {
                        case "XL-AUTH-TOKEN":
                        case "ORB-AUTH-TOKEN":
                            AppState.Instance.LoginToken = c.Value;
                            break;
                        case "X-ORB-USERNAME":
                            AppState.Instance.LoginUserName = HttpUtility.UrlDecode(c.Value) ?? string.Empty;
                            break;
                        case "XLEDGE-USER-ACCESS":
                            {
                                XLEdgeKey = true;
                                if (bool.TryParse(c.Value, out bool tempValue))
                                {
                                    xlEdgePermission = tempValue;
                                }
                            }
                            break;
                    }
                }

                if (!XLEdgeKey)
                {
                    LogUtility.LogWarn("XLEDGE-USER-ACCESS cookie not found. Possible older version of GL-Sense. Using default, user has access to XLEdge.");
                }

            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Failed to extract login token from page");
                throw;
            }
        }

        private void InvokeXlEdgeLogin(bool loginFailed = false)
        {
            try
            {
                object? edgeAddinInstance = GetEdgeAddinInstance();
                if (edgeAddinInstance == null)
                    return;

                if (loginFailed && !xlEdgePermission)
                    return;

                if (loginFailed && xlEdgePermission && AddinModule.CurrentInstance != null)
                {
                    AddinModule.CurrentInstance.RibLogin.Enabled = false;
                }

                string instanceName = SelectedServer?.Name ?? "UnKnown";

                LogUtility.LogDebug("Invoking XLEdge login with parameters: " +
                    $"InstanceName={instanceName}, " +
                    $"LoginUrl={AppState.Instance.LoginUrl}, " +
                    $"LoginToken={(string.IsNullOrEmpty(AppState.Instance.LoginToken) ? "null/empty" : "exists")}, " +
                    $"LoginUserName={(string.IsNullOrEmpty(AppState.Instance.LoginUserName) ? "null/empty" : AppState.Instance.LoginUserName)}, " +
                    $"XLEdgePermission={xlEdgePermission}");

                edgeAddinInstance.GetType().InvokeMember(
                    "InvokedFromGLSense",
                    BindingFlags.InvokeMethod,
                    null,
                    edgeAddinInstance,
                    new object[]
                    {
                        instanceName,
                        AppState.Instance.LoginUrl,
                        AppState.Instance.LoginToken,
                        AppState.Instance.LoginUserName,
                        xlEdgePermission
                    });
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex);
            }
        }

        public static object? GetEdgeAddinInstance()
        {
            return AddinModule.GetEdgeAddinInstance();
        }
        private static async Task<ApiResult<string>> ProcessApiAfterLogin(CancellationToken token)
        {
            return await GetDataFromApi(token);
        }

        private async Task HandleApiResult(ApiResult<string> apiResult, CancellationToken token)
        {
            if (apiResult.IsSuccess)
            {
                AddinModule.RibbonHelper.ApplyState("PartialLoggedIn");
                var result = ApiResponseHelper.Parse<List<CubeRecord>>(apiResult.Value, JsonGlobals.Options);

                if (!result.IsSuccess)
                {
                    if (AppOverlayControl != null)
                    {
                        await ShowErrorAndCloseAsync(result.ErrorMessage);
                    }
                    return;
                }

                await SuccessCube(result, token);
            }
            else
            {
                await Dispatcher.InvokeAsync(() => { });
                var error = apiResult.Exception;
                if (AppOverlayControl != null && error != null)
                {
                    await ShowErrorAndCloseAsync(error.Message);
                }
            }
        }
        private async Task SuccessCube(ApiResult<List<CubeRecord>> result, CancellationToken token)
        {
            CubeCache.AllCubes = result.Value!.OrderBy(c => c.CubeName).ToList();

            await CubeDataRepository.InsertCubeDataAsync();

            var broadcastMsg = await BroadcastMessageFromApi(token);
            await Dispatcher.InvokeAsync(() => { });
            if (AppOverlayControl != null)
                await AppOverlayControl.HideBusyAsync();

            // The broadcast used to be a 60 s toast awaited before Close(): the modal login window kept Excel's ribbon
            // disabled for up to a minute, and Excel then crashed on Quit (WER relaunched an empty Excel). Close first;
            // then show it in an OK box, posted so the login dialog has finished closing before the box opens.
            Close();
            if (!string.IsNullOrWhiteSpace(broadcastMsg))
                _ = Dispatcher.BeginInvoke(new Action(() => CommonFunctions.GLSenseMessage(broadcastMsg, System.Windows.Forms.MessageBoxIcon.Information)));
        }
        private async Task ShowErrorAndCloseAsync(string message)
        {
            await AppOverlayControl.HideBusyAsync();
            await AppOverlayControl.ShowErrorAsync(message);
            AddinModule.CurrentInstance.RibLogin.Enabled = true;
            await NavigateToLoginAsync();
        }
        private async Task NavigateToLoginAsync()
        {
            await NavigateToBlankPageAsync();
            try
            {
                if (!string.IsNullOrWhiteSpace(AppState.Instance.LoginUrl))
                {
                    AppState.Instance.LoginUrl = CleanLoginUrl(AppState.Instance.LoginUrl);
                    AppState.Instance.LoginToken = null;
                    await EnsureWebViewInitializedAsync();

                    try
                    {
                        var result = await _resilience!.NavigateWithRetryAsync(
                            webView.CoreWebView2, AppState.Instance.LoginUrl + "?finance_excel=Y", CancellationToken.None);

                        if (!result.IsSuccess)
                        {
                            LogUtility.LogWarn($"Login: navigation to '{AppState.Instance.LoginUrl}' failed after retry ({result.WebErrorStatus}).");
                            await NavigateToBlankPageAsync();
                            await AppOverlayControl.ShowErrorAsync("Unable to load the page. Please try again.");
                        }
                    }
                    catch (TaskCanceledException)
                    {
                        LogUtility.LogWarn("Navigation was cancelled by the user.");
                        await NavigateToBlankPageAsync();
                    }
                }
                else
                {
                    await NavigateToBlankPageAsync();
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Login: NavigateToServer");
            }
            finally
            {
                // 🟢 Hide busy overlay safely on UI thread
                // Dispatcher.InvokeAsync(async () => ...) doesn't wait for the inner Task - the
                // DispatcherOperation completes as soon as the delegate hits its first await, so
                // "webView.Visibility = Visible" could run (or this whole await return) before
                // HideBusyAsync actually finished. Route through a named async local function +
                // a non-async delegate so Task.Unwrap() awaits the real completion (see
                // GLWaitWindow.ShowConfirmToastAsync for the same pattern).
                async Task HideBusyAndShowWebView()
                {
                    await AppOverlayControl.HideBusyAsync();
                    webView.Visibility = Visibility.Visible;
                }
                await Dispatcher.InvokeAsync(HideBusyAndShowWebView).Task.Unwrap();
            }
        }
        private static async Task<ApiResult<string>> GetDataFromApi(CancellationToken ct)
        {
            try
            {
                string apiUrl = $"{AppState.Instance.LoginUrl}{AppConstants.RestSecure}finance-cubes";
                string cubeResponse = await ApiHelper.ServerAPI(apiUrl, "Form", "", "POST", ct);

                // Extract error message FIRST if it's a failed JSON response
                string? errorMsg = ExtractErrorMessage(cubeResponse);
                if (!string.IsNullOrEmpty(errorMsg))
                {
                    HandleApiError(new InvalidOperationException(errorMsg), apiUrl, cubeResponse);
                    errorMsg ??= string.Empty;
                    return ApiResult<string>.Failure(errorMsg);
                }

                if (!IsValidCubeResponse(cubeResponse, apiUrl))
                    return ApiResult<string>.Failure(GetNoCubesMessage(cubeResponse)
                        ?? $"No cubes assigned to user \"{AppState.Instance.LoginUserName}\"");

                return ApiResult<string>.Success(cubeResponse);
            }
            catch (OperationCanceledException ex)
            {
                HandleApiError(ex);
                return ApiResult<string>.Failure(ex);
            }
            catch (Exception ex)
            {
                HandleApiError(ex);
                return ApiResult<string>.Failure(ex);
            }
        }
        // OISR-23041: fallback when the server sends no msg (servers older than the orbitbootapp change).
        private const string NoCubesGuidanceMessage =
            "No cubes are assigned to the current user.\n" +
            "Please ask your Orbit administrator to check the cube setup:\n" +
            "1. Go to Finance Cubes → select the cube → Actions (⋮) → Assign Role.\n" +
            "2. Make sure the role assigned to this user in ERP (e.g. General Ledger Super User) is added to the cube's Assigned Roles.\n" +
            "Note: If the user was created recently, or the role was assigned to the user recently, please wait for the Setup Load to complete and then try again.";

        /// <summary>
        /// OISR-23041: for a status=success response with an empty records list, returns the server's
        /// troubleshooting msg (or the built-in guidance if msg is blank). Null for any other response shape.
        /// </summary>
        private static string? GetNoCubesMessage(string response)
        {
            try
            {
                using JsonDocument doc = JsonDocument.Parse(response);
                JsonElement root = doc.RootElement;

                if (!root.TryGetProperty(AppConstants.Status, out JsonElement statusElem) ||
                    statusElem.GetString() != AppConstants.Success ||
                    !root.TryGetProperty(AppConstants.Records, out JsonElement recordsElem) ||
                    recordsElem.ValueKind != JsonValueKind.Array ||
                    recordsElem.GetArrayLength() > 0)
                {
                    return null;
                }

                string? msg = root.TryGetProperty("msg", out JsonElement msgElem) && msgElem.ValueKind == JsonValueKind.String
                    ? msgElem.GetString()
                    : null;
                return string.IsNullOrWhiteSpace(msg) ? NoCubesGuidanceMessage : msg;
            }
            catch (JsonException)
            {
                return null;
            }
        }

        // Add this helper method
        private static string? ExtractErrorMessage(string response)
        {
            try
            {
                using JsonDocument doc = JsonDocument.Parse(response);
                JsonElement root = doc.RootElement;

                // Check if status is failed AND has msg
                if (root.TryGetProperty("status", out JsonElement statusElem) &&
                    statusElem.GetString()?.Equals("failed", StringComparison.OrdinalIgnoreCase) == true &&
                    root.TryGetProperty("msg", out JsonElement msgElem))
                {
                    return msgElem.GetString() ?? "Unknown error from server";
                }
            }
            catch (JsonException ex)
            {
                LogUtility.LogException(ex, "Failed to parse error message JSON");
                LogUtility.LogRawJson("GLLogin.ExtractErrorMessage", response);
                // Not valid JSON, return null
            }

            return null;
        }
        private static bool IsValidCubeResponse(string response, string apiUrl)
        {
            // Quick content checks first (fast fails)
            if (response.StartsWith(AppConstants.ErrorPrefix, StringComparison.OrdinalIgnoreCase) ||
                response.IndexOf(AppConstants.UnauthorizedMessage, StringComparison.OrdinalIgnoreCase) >= 0 ||
                response.IndexOf("<!DOCTYPE", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                HandleApiError(new InvalidOperationException("Cube data error."), apiUrl, response);
                return false;
            }

            if (string.IsNullOrWhiteSpace(response))
            {
                HandleApiError(new InvalidOperationException("Cube data format is invalid."), apiUrl, response);
                return false;
            }

            // JSON validation
            try
            {
                using JsonDocument doc = JsonDocument.Parse(response);
                JsonElement root = doc.RootElement;

                if (!HasValidStatus(root, apiUrl, response))
                    return false;

                if (!HasValidRecords(root))
                    return false;

                return true;
            }
            catch (JsonException jsonEx)
            {
                LogUtility.LogRawJson("CubeResponse", response);
                HandleApiError(jsonEx, apiUrl, response);
                return false;
            }
        }

        private static bool HasValidStatus(JsonElement root, string apiUrl, string response)
        {
            if (!root.TryGetProperty(AppConstants.Status, out JsonElement statusElem) ||
                statusElem.GetString() != AppConstants.Success)
            {
                HandleApiError(new InvalidOperationException("Cube data status is failed."), apiUrl, response);
                return false;
            }
            return true;
        }

        private static bool HasValidRecords(JsonElement root)
        {
            if (root.TryGetProperty(AppConstants.Records, out JsonElement recordsElem) &&
                recordsElem.ValueKind == JsonValueKind.Array &&
                recordsElem.GetArrayLength() > 0)
            {
                return true;
            }

            var ex = new InvalidOperationException("No cubes assigned to the current user.");
            HandleApiError(ex);
            return false;
        }

        private static void HandleApiError(Exception ex, string? apiUrl = null, string? response = null)
        {
            LogUtility.LogWarn($"GetDataFromApi|API: {apiUrl}");
            if (ex != null)
            {
                LogUtility.LogException(ex, "GetDataFromApi|Exception");
            }
            if (!string.IsNullOrEmpty(response))
                LogUtility.LogWarn($"GetDataFromApi|Response: {response}");

            AppState.Instance.IsLoggedIn = false;
            SafeDisableLoginRibbon();
        }

        internal static async Task<string> BroadcastMessageFromApi(CancellationToken ct)
        {
            try
            {
                string apiUrl = AppState.Instance.LoginUrl + AppConstants.WebSecure + "get-broadcast-msg";
                string rawResponse = await FetchApiResponseAsync(apiUrl, ct);

                // OISR-22777: the raw get-broadcast-msg JSON as received, to check what the server
                // actually sent (message text, line breaks, types). Debug mode only; a large
                // response goes to a file in GLSense_Logs\Temp with a preview here.
                LogUtility.LogDebug(string.IsNullOrEmpty(rawResponse)
                    ? "GLLogin.BroadcastMessageFromApi: get-broadcast-msg returned an empty response."
                    : $"GLLogin.BroadcastMessageFromApi: get-broadcast-msg response ({rawResponse.Length} chars): {LargeLogText.ToLogText(rawResponse, AppPaths.TempFilesPath, "get-broadcast-msg")}");

                if (string.IsNullOrWhiteSpace(rawResponse))
                    return string.Empty;

                return FormatBroadcastMessages(rawResponse);
            }
            catch (OperationCanceledException ex)
            {
                LogUtility.LogWarn(ex.Message);
                return string.Empty;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex);
                return string.Empty;
            }
        }
        private static string FormatBroadcastMessages(string rawResponse)
        {
            try
            {
                var result = ApiResponseHelper.Parse<List<BroadcastMessage>>(rawResponse, JsonGlobals.Options);

                if (!result.IsSuccess)
                {
                    LogUtility.LogWarn($"Broadcast parsing failed: {result.ErrorMessage}");
                    return string.Empty;
                }

                if (result.Value == null || result.Value.Count == 0)
                    return string.Empty;

                return BuildMessageString(result.Value);
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "Error processing broadcast messages.");
                return string.Empty;
            }
        }

        private static async Task<string> FetchApiResponseAsync(string apiUrl, CancellationToken ct)
        {
            try
            {
                return await ApiHelper.ServerAPI(apiUrl, "Form", "", "POST", ct);
            }
            catch (OperationCanceledException ex)
            {
                LogUtility.LogWarn(ex.Message);
                return string.Empty;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, $"Error fetching broadcast messages from {apiUrl}: {ex.Message}");
                return string.Empty;
            }
        }

        private static string BuildMessageString(List<BroadcastMessage> messages)
        {
            if (messages == null || messages.Count == 0)
                return string.Empty;

            var sb = new StringBuilder();

            for (int i = 0; i < messages.Count; i++)
            {
                var msg = messages[i];

                sb.Append(i + 1)
                  .Append(".) ")
                  .Append(msg.MsgType ?? "Info")
                  .Append(" : ")
                  .Append((msg.Message ?? string.Empty).TrimEnd());

                // OISR-22777: a message can span several lines, so a single line break made the
                // next "N.) TYPE" line look like part of the previous message. A blank line between
                // messages separates them; TrimEnd stops a message that ends with its own line
                // break from producing a double gap.
                if (i < messages.Count - 1)
                    sb.AppendLine().AppendLine();
            }

            return sb.ToString();
        }
        private static void SafeDisableLoginRibbon()
        {
            try
            {
                if (GetEdgeAddinInstance() != null)
                    AddinModule.CurrentInstance.RibLogin.Enabled = false;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex);
            }
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            LogUtility.LogDebug("GLLogin.BtnClose_Click invoked");
            Close();
        }
    }

    public class ServerInfo
    {
        public string? Name { get; set; }
        public string? Address { get; set; }
        public bool DefaultURL { get; set; }
    }
#nullable disable
}

