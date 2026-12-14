// GLReloadSourcePicker.xaml.cs in GLSense\Views
using GLSense.Contracts;
using GLSense.Loader.Core;
using GLSense.Shared;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;

namespace GLSense
{
    public partial class GLReloadSourcePicker : Window
    {
        public string SelectedSource { get; private set; }

        private string _candidateManifestPath;
        private string _candidateZipPath;
        private bool _isValidated;
        private bool _onlineAvailable;
        private bool _isClosed;

        // Guards BtnDownloadAndReload_Click against re-entrancy (e.g. an accidental rapid
        // double-click while the multi-release download loop is running) - mirrors the
        // exact pattern AddinModule.RibReload_OnClick already uses (_reloadInProgress)
        // for the same reason. This is a second, independent layer on top of SetBusy
        // disabling the button itself - see SetBusy's own comment for why the button
        // being disabled isn't, on its own, a guaranteed-sufficient guard here (the
        // button's IsEnabled state is UI-thread state; this field is checked
        // synchronously at the very top of the handler before anything else runs).
        private bool _downloadInProgress;

        private readonly ObservableCollection<OnlineReleaseRow> _onlineRows = new ObservableCollection<OnlineReleaseRow>();
        // ORBIT server endpoints (OISR-22759), relative to LoginUrl
        // (which already ends at .../reporting, same as the /rest/secure/finance calls).
        // The server reads ORBIT_HOME\download-artifacts\addons\glsense\updates\:
        // glsenseManifests.json (release index) and {folderName}\manifest.json + {fileName}.
        private const string AddinApiPath = "/rest/secure/orbit-addons";
        private const string AddinType = "glsense";
        internal const string ReleaseIndexPath = AddinApiPath + "/manifests?type=" + AddinType;

        internal static string BuildVersionUrl(string loginUrl, string folderName, string resource) =>
            loginUrl.TrimEnd('/') + AddinApiPath + "/versions/" + Uri.EscapeDataString(folderName) + "/" + resource + "?type=" + AddinType;

        // 401 = token missing/expired, 404 = release not listed in the add-in's release
        // index or its file is missing on the server. Turned into readable messages for the step log.
        internal const string NotOnServerMessage = "This version is no longer available on the server.";

        // OISR-22872: same settings as the core's ApiHelper (TLS 1.2/1.3, no proxy). With the system
        // proxy, machines whose proxy can't reach the server got "Unable to connect to the remote server".
        internal static HttpClient CreateHttpClient(TimeSpan? timeout = null)
        {
            var client = new HttpClient(new HttpClientHandler
            {
                SslProtocols = System.Security.Authentication.SslProtocols.Tls12 | System.Security.Authentication.SslProtocols.Tls13,
                UseProxy = false,
            }, disposeHandler: true);
            if (timeout.HasValue) client.Timeout = timeout.Value;
            return client;
        }

        internal static async Task<HttpResponseMessage> GetCheckedAsync(HttpClient client, string url)
        {
            var response = await client.GetAsync(url);
            if (response.IsSuccessStatusCode) return response;

            int status = (int)response.StatusCode;
            response.Dispose();
            if (status == 401)
                throw new HttpRequestException("Your session has expired or is not authorized (401) - log in again.");
            if (status == 404)
                throw new HttpRequestException(NotOnServerMessage);
            throw new HttpRequestException($"Server returned HTTP {status} for {url}.");
        }

        // Small, deliberate pacing between Offline validation steps (which are
        // otherwise near-instant local file checks) so the step log is actually
        // readable instead of flashing by in one frame - same technique already
        // used elsewhere in this codebase for busy-overlay visibility (see
        // CLAUDE.md 27.2's Dispatcher.Yield pattern). Online's own steps never
        // need this - real network/download latency already paces them.
        private const int OfflineStepDelayMs = 150;

        public GLReloadSourcePicker()
        {
            InitializeComponent();
            SourceInitialized += (s, e) => WindowChromeHelper.RemoveMinimizeMaximizeButtons(this);
            InitializeModeAvailability();
        }

        // Tracks whether this window has already been closed (e.g. via the title-bar X
        // or Alt+F4 while a background download loop was still running - SetBusy
        // disables BtnCancel but cannot prevent those two close routes). Read/written
        // only from CompleteOnlineDownload, which is itself only ever reached after that
        // method's own dispatcher-guard has already ensured it's running on the UI
        // thread - see CompleteOnlineDownload's own comment.
        protected override void OnClosed(EventArgs e)
        {
            _isClosed = true;
            base.OnClosed(e);
        }

        private void InitializeModeAvailability()
        {
            try
            {
                var loginInfo = GlobalsEx.Addin?.GetLoginInfo();
                _onlineAvailable = loginInfo != null && loginInfo.IsLoggedIn && !string.IsNullOrWhiteSpace(loginInfo.LoginUrl);
            }
            catch
            {
                // Defensive: an older historical Addin.Core build reloaded via the
                // Release History browser may not implement GetLoginInfo at all.
                _onlineAvailable = false;
            }

            RbOnline.IsEnabled = _onlineAvailable;
            // Same wording as XLEdge's picker.
            RbOnline.ToolTip = _onlineAvailable
                ? "Download GLSense versions from the GLSense server you are logged in to."
                : "Log in to GLSense to check for online updates.";
            if (_onlineAvailable) RbOnline.IsChecked = true;
            else RbOffline.IsChecked = true;
        }

        // Not async: switching mode no longer triggers a scan itself (see the Offline
        // branch below), so there is nothing left in this method to await.
        private void Mode_Checked(object sender, RoutedEventArgs e)
        {
            if (OnlinePanel == null || OfflinePanel == null) return; // fires during InitializeComponent

            bool isOnline = RbOnline.IsChecked == true;
            OnlinePanel.Visibility = isOnline ? Visibility.Visible : Visibility.Collapsed;
            OfflinePanel.Visibility = isOnline ? Visibility.Collapsed : Visibility.Visible;
            BtnDownloadAndReload.Visibility = isOnline ? Visibility.Visible : Visibility.Collapsed;
            BtnReload.Visibility = isOnline ? Visibility.Collapsed : Visibility.Visible;

            ResetValidation();

            if (isOnline)
            {
                TxtStatus.Text = "Click \"Check for Updates\" to see every release not yet on this machine.";
                DetailsPanel.Visibility = Visibility.Collapsed;
                // Clear any list left over from a previous "Check for Updates" run - a
                // stale list (built against whatever was loaded/local at that earlier
                // moment) could otherwise flash up before the user clicks the button
                // again. Same Clear() the download itself already does at the start of
                // LoadOnlineReleasesAsync, just also on re-entering Online mode.
                _onlineRows.Clear();
                UpdateDownloadButtonState();
            }
            else
            {
                // Deliberately no default folder and no auto-scan here anymore - this
                // used to default straight to the Downloads folder and immediately
                // scan it the instant the window opened (Downloads is very often the
                // largest, most heavily-populated folder on a machine, so this could
                // visibly delay the window even showing up). Offline mode now starts
                // empty; scanning only ever happens when the user explicitly clicks
                // Browse... (which still conveniently defaults ITS OWN starting folder
                // to Downloads - see BtnBrowse_Click - without scanning anything until
                // a folder is actually chosen).
                TxtStatus.Text = "Click \"Browse...\" to select a folder to scan for a manifest.json + zip pair.";
            }
        }

        // Clears to empty (not a static placeholder) since TxtStatus is now an
        // append-based step log, not a single overwritten status line - a
        // placeholder set here would sit above the real log lines as a stale
        // first entry. Callers that need a placeholder (e.g. switching to
        // Online mode, which doesn't immediately run anything) set one
        // explicitly right after calling this.
        private void ResetValidation()
        {
            _isValidated = false;
            _candidateManifestPath = null;
            _candidateZipPath = null;
            BtnReload.IsEnabled = false;
            TxtStatus.Text = string.Empty;
        }

        // ------------------------------------------------------------------
        // Busy state + step log helpers
        // ------------------------------------------------------------------

        // This host's WPF window doesn't reliably run under a DispatcherSynchronizationContext
        // (see the reference memory on WPF dispatcher-thread-loss in this VSTO add-in), so an
        // `await` continuation - including the plain `await Task.Delay(...)` pacing used in the
        // Offline flow - can resume on a background ThreadPool thread instead of hopping back to
        // the UI thread automatically. Every method here that touches a UI element must be
        // callable from any thread - guard with CheckAccess()/synchronous Invoke (not
        // InvokeAsync) rather than assuming the caller is already on the UI thread.
        private void SetBusy(bool busy)
        {
            if (!Dispatcher.CheckAccess())
            {
                Dispatcher.Invoke(() => SetBusy(busy));
                return;
            }

            BusyProgress.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
            BtnCheckOnline.IsEnabled = !busy;
            BtnBrowse.IsEnabled = !busy;
            BtnReload.IsEnabled = !busy && _isValidated;
            BtnCancel.IsEnabled = !busy;
            RbOnline.IsEnabled = !busy && _onlineAvailable;
            RbOffline.IsEnabled = !busy;

            if (busy)
            {
                // Disable outright while a download loop is running - re-enabling
                // via UpdateDownloadButtonState() below (not unconditionally true) so its
                // enabled state still correctly reflects whether anything is checked.
                BtnDownloadAndReload.IsEnabled = false;
            }
            else
            {
                UpdateDownloadButtonState();
            }
        }

        private void AppendLine(string prefix, string message)
        {
            if (!Dispatcher.CheckAccess())
            {
                Dispatcher.Invoke(() => AppendLine(prefix, message));
                return;
            }

            if (!string.IsNullOrEmpty(TxtStatus.Text)) TxtStatus.AppendText(Environment.NewLine);
            TxtStatus.AppendText($"{prefix} {message}");
            TxtStatus.ScrollToEnd();
        }

        /// <summary>Routine progress narration. UI-only plus LogDebug (gated on
        /// DebugMode, matching every other routine narration line in this host
        /// project) - not the kind of thing worth always-on logging.</summary>
        private void LogStep(string message)
        {
            AppendLine("•", message);
            GlobalsEx.Context?.Logger?.LogDebug($"GLReloadSourcePicker: {message}");
        }

        /// <summary>A step that completed successfully - same log level as
        /// LogStep, just a distinct glyph so the final "ready to reload" line
        /// stands out from the routine narration above it.</summary>
        private void LogSuccess(string message)
        {
            AppendLine("✓", message);
            GlobalsEx.Context?.Logger?.LogDebug($"GLReloadSourcePicker: {message}");
        }

        /// <summary>A blocking-but-expected condition (not logged in, no
        /// manifest+zip pair in the folder, missing checksum) - always written
        /// to the log file (LogWarn), not just DebugMode-gated.</summary>
        private void LogWarning(string message)
        {
            AppendLine("⚠", message);
            GlobalsEx.Context?.Logger?.LogWarn($"GLReloadSourcePicker: {message}");
        }

        /// <summary>A genuine failure (parse error, checksum mismatch, network
        /// exception, staging copy failure) - always written to the log file.</summary>
        private void LogFailure(string message, Exception ex = null)
        {
            AppendLine("✗", message);
            if (ex != null)
                GlobalsEx.Context?.Logger?.LogException(ex, $"GLReloadSourcePicker: {message}");
            else
                GlobalsEx.Context?.Logger?.LogError($"GLReloadSourcePicker: {message}");
        }

        private void PromptNoUpdate(string candidateVersion, string candidateReleaseDate)
        {
            if (!Dispatcher.CheckAccess())
            {
                Dispatcher.Invoke(() => PromptNoUpdate(candidateVersion, candidateReleaseDate));
                return;
            }

            MessageBox.Show(
                this,
                $"No updates found.\n\nYou already have the latest version: {GlobalsEx.Context?.Version} (version date {VersionDateText.Format(GlobalsEx.Context?.ReleaseDate)})." +
                    (string.IsNullOrEmpty(candidateVersion) ? string.Empty : $"\n\nChecked version: {candidateVersion} ({candidateReleaseDate})."),
                "No Updates Found",
                MessageBoxButton.OK,
                MessageBoxImage.Information);
        }

        // ------------------------------------------------------------------
        // Offline flow
        // ------------------------------------------------------------------

        private async void BtnBrowse_Click(object sender, RoutedEventArgs e)
        {
            using (var dialog = new System.Windows.Forms.FolderBrowserDialog())
            {
                dialog.SelectedPath = Directory.Exists(TxtFolder.Text) ? TxtFolder.Text : GetDownloadsFolder();
                if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    TxtFolder.Text = dialog.SelectedPath;
                    await ScanFolderAsync(dialog.SelectedPath);
                }
            }
        }

        private async Task ScanFolderAsync(string folder)
        {
            ResetValidation();
            SetBusy(true);

            try
            {
                LogStep($"Scanning folder: {folder}");
                await Task.Delay(OfflineStepDelayMs);

                if (!Directory.Exists(folder))
                {
                    LogWarning($"Folder not found: {folder}");
                    return;
                }

                string manifestPath = Directory.GetFiles(folder, "manifest*.json")
                    .OrderByDescending(File.GetLastWriteTimeUtc)
                    .FirstOrDefault();
                string zipPath = Directory.GetFiles(folder, "v*.zip")
                    .OrderByDescending(File.GetLastWriteTimeUtc)
                    .FirstOrDefault();

                if (manifestPath == null || zipPath == null)
                {
                    LogWarning("No manifest.json + zip pair found in this folder.");
                    return;
                }

                LogStep($"Found {Path.GetFileName(manifestPath)} and {Path.GetFileName(zipPath)}.");
                await Task.Delay(OfflineStepDelayMs);

                await ValidateCandidateAsync(manifestPath, zipPath);
            }
            catch (Exception ex)
            {
                LogFailure($"Folder scan failed: {ex.Message}", ex);
            }
            finally
            {
                SetBusy(false);
            }
        }

        private async Task ValidateCandidateAsync(string manifestPath, string zipPath)
        {
            LogStep("Parsing manifest.json...");
            await Task.Delay(OfflineStepDelayMs);

            var parser = new VersionParser();
            var result = parser.ParseVersionFile(manifestPath);

            if (!result.Success)
            {
                LogFailure($"Could not parse manifest.json: {result.ErrorMessage}");
                return;
            }

            if (string.IsNullOrWhiteSpace(result.Checksum))
            {
                LogWarning("manifest.json has no checksum recorded - cannot verify, refusing to reload.");
                return;
            }

            LogStep("Verifying checksum...");
            await Task.Delay(OfflineStepDelayMs);
            string actualChecksum = ComputeSha256(zipPath);
            if (!string.Equals(actualChecksum, result.Checksum, StringComparison.OrdinalIgnoreCase))
            {
                LogFailure($"Checksum mismatch - the zip may be corrupt or incomplete. Expected {result.Checksum}, got {actualChecksum}.");
                return;
            }
            LogSuccess("Checksum verified.");

            DateTime? requiredInstaller = InstallerRequirement.ReadManifest(File.ReadAllText(manifestPath));
            DateTime installed = InstallerRelease.Read(typeof(GLReloadSourcePicker).Assembly) ?? DateTime.MinValue;
            if (requiredInstaller.HasValue && requiredInstaller.Value > installed)
            {
                LogWarning($"This version needs the GLSense installer of {InstallerRequirement.Display(requiredInstaller.Value)}. " +
                           "Close Excel, download the GLSense installer from the environment and install it.");
                return;
            }

            LogStep($"Checking version - candidate is {result.Version} (version date {VersionDateText.Format(result.ReleaseDate)})...");
            await Task.Delay(OfflineStepDelayMs);
            if (!IsStrictlyNewer(result.ReleaseDate))
            {
                LogStep("No newer version available.");
                PromptNoUpdate(result.Version, VersionDateText.Format(result.ReleaseDate));
                return;
            }

            _candidateManifestPath = manifestPath;
            _candidateZipPath = zipPath;
            _isValidated = true;
            LogSuccess($"Ready to reload: version {result.Version}, version date {VersionDateText.Format(result.ReleaseDate)} ({new FileInfo(zipPath).Length / 1024} KB).");
        }

        // VersionParseResult.ReleaseDate is already a parsed DateTime (see
        // VersionParser.ParseVersionJson/ParseVersionFile) - takes DateTime directly,
        // does not re-parse a string.
        private bool IsStrictlyNewer(DateTime candidateReleaseDate)
        {
            string baseline = GlobalsEx.Context?.ReleaseDate;
            if (string.IsNullOrWhiteSpace(baseline)) return true; // nothing loaded yet

            if (!DateTime.TryParse(baseline, out var baselineDate)) return true;

            return candidateReleaseDate > baselineDate;
        }

        // ------------------------------------------------------------------
        // Online flow
        // ------------------------------------------------------------------

        private async void BtnCheckOnline_Click(object sender, RoutedEventArgs e)
        {
            await LoadOnlineReleasesAsync();
        }

        private async Task LoadOnlineReleasesAsync()
        {
            ResetValidation();
            SetBusy(true);
            DetailsPanel.Visibility = Visibility.Collapsed;
            _onlineRows.Clear();
            GridOnlineReleases.ItemsSource = _onlineRows;

            try
            {
                LogStep("Checking login status...");

                LoginInfo loginInfo;
                try { loginInfo = GlobalsEx.Addin?.GetLoginInfo(); }
                catch (Exception ex)
                {
                    loginInfo = null;
                    LogWarning($"Could not read the GLSense login status: {ex.Message}");
                }

                if (loginInfo == null || !loginInfo.IsLoggedIn || string.IsNullOrWhiteSpace(loginInfo.LoginUrl))
                {
                    LogWarning("Not logged in - switch to Offline mode.");
                    return;
                }

                string url = loginInfo.LoginUrl.TrimEnd('/') + ReleaseIndexPath;
                LogStep("Checking the server for updates...");
                GlobalsEx.Context?.Logger?.LogDebug($"GLReloadSourcePicker: release list URL {url}");

                string listJson;
                using (var client = CreateHttpClient())
                {
                    client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", loginInfo.LoginToken);
                    try
                    {
                        using (var response = await GetCheckedAsync(client, url))
                            listJson = await response.Content.ReadAsStringAsync();
                    }
                    catch (HttpRequestException ex) when (ex.Message == NotOnServerMessage)
                    {
                        // OISR-22872: no release index on the server (404) just means there are
                        // no updates to offer - not an error for the user.
                        GlobalsEx.Context?.Logger?.LogInfo($"GLReloadSourcePicker: {url} returned 404 - no updates published.");
                        LogStep("No updates found.");
                        PromptNoUpdate(null, null);
                        return;
                    }
                }

                LogStep("Parsing release list...");
                var parser = new VersionParser();
                var parsedList = parser.ParseVersionJson(listJson);
                if (!parsedList.Success || parsedList.AllVersions == null || parsedList.AllVersions.Count == 0)
                {
                    LogFailure($"Could not parse the release list: {parsedList.ErrorMessage ?? "empty response"}");
                    return;
                }

                // Only releases marked "release": true (or with no flag) are offered.
                var releasedEntries = OnlineReleaseFilter.ReleasedOnly(listJson, parsedList.AllVersions);
                int hiddenCount = parsedList.AllVersions.Count - releasedEntries.Count;
                if (hiddenCount > 0)
                    LogStep($"{hiddenCount} release(s) on the server are not marked for release and are not shown.");

                var localEntries = ReleaseHistoryStore.ReadAll(GlobalsEx.Context.Paths.ReleaseHistoryFile);
                var rows = OnlineReleaseClassifier.Classify(
                    releasedEntries,
                    localEntries,
                    GlobalsEx.Context.Version,
                    GlobalsEx.Context.ReleaseDate);
                InstallerRequirement.Apply(rows, InstallerRequirement.ReadIndex(listJson),
                    InstallerRelease.Read(typeof(GLReloadSourcePicker).Assembly) ?? DateTime.MinValue);

                AddOnlineRows(rows);

                int newCount = rows.Count(r => r.IsSelectable);
                int installerCount = rows.Count(r => r.NeedsNewerInstaller);
                if (installerCount > 0)
                    LogWarning($"{installerCount} release(s) need a newer GLSense installer and can't be loaded with Reload. " +
                               "Close Excel, download the GLSense installer from the environment and install it.");

                if (newCount == 0 && installerCount == 0)
                {
                    LogStep("No updates found.");
                    PromptNoUpdate(null, null);
                }
                else if (newCount > 0)
                    LogSuccess($"Found {newCount} release(s) not yet on this machine.");

                UpdateDownloadButtonState();
            }
            catch (Exception ex)
            {
                LogFailure($"Failed to load the release list: {ex.Message}", ex);
            }
            finally
            {
                SetBusy(false);
            }
        }

        private void OnlineRow_PropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName == nameof(OnlineReleaseRow.IsChecked))
                UpdateDownloadButtonState();
        }

        // _onlineRows backs GridOnlineReleases.ItemsSource - mutating it off the UI
        // thread throws NotSupportedException ("This type of CollectionView does not
        // support changes to its SourceCollection from a thread different from the
        // Dispatcher thread"). This is called after `await client.GetStringAsync(url)`
        // in LoadOnlineReleasesAsync, and per this file's own dispatcher-thread-loss
        // note above SetBusy, that continuation is not guaranteed to resume on the UI
        // thread - so guard unconditionally here too, same pattern as SetBusy/AppendLine.
        private void AddOnlineRows(List<OnlineReleaseRow> rows)
        {
            if (!Dispatcher.CheckAccess())
            {
                Dispatcher.Invoke(() => AddOnlineRows(rows));
                return;
            }

            foreach (var row in rows)
            {
                row.PropertyChanged += OnlineRow_PropertyChanged;
                _onlineRows.Add(row);
            }
        }

        private void UpdateDownloadButtonState()
        {
            if (!Dispatcher.CheckAccess())
            {
                Dispatcher.Invoke(UpdateDownloadButtonState);
                return;
            }

            int count = _onlineRows.Count(r => r.IsChecked);
            BtnDownloadAndReload.Content = count > 0 ? $"Download & Reload ({count})" : "Download & Reload";
            BtnDownloadAndReload.IsEnabled = count > 0;
        }

        private void GridOnlineReleases_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            var row = GridOnlineReleases.SelectedItem as OnlineReleaseRow;
            if (row == null)
            {
                DetailsPanel.Visibility = Visibility.Collapsed;
                return;
            }

            TxtDetailVersion.Text = row.Version;
            TxtDetailReleased.Text = row.ReleaseDateDisplay;
            TxtDetailStatus.Text = row.StatusText;
            TxtDetailMandatory.Text = row.Mandatory ? "Yes" : "No";
            TxtDetailFolderName.Text = row.FolderName;
            TxtDetailFileName.Text = row.FileName;
            TxtDetailChecksum.Text = row.Checksum;
            DetailsPanel.Visibility = Visibility.Visible;
        }

        private async void BtnDownloadAndReload_Click(object sender, RoutedEventArgs e)
        {
            // Re-entrancy guard: BtnDownloadAndReload is disabled by SetBusy(true) for the
            // duration of the loop below, but this check is a second, independent layer
            // - matching AddinModule.RibReload_OnClick's own _reloadInProgress pattern -
            // in case the button's disabled state hasn't visually/logically taken effect
            // yet at the moment of a rapid double-click.
            if (_downloadInProgress) return;

            var checkedRows = _onlineRows
                .Where(r => r.IsSelectable && r.IsChecked)
                .OrderBy(r => OnlineReleaseClassifier.ParseReleaseDateOrMin(r.ReleaseDate))
                .ToList();

            if (checkedRows.Count == 0) return;

            _downloadInProgress = true;
            SetBusy(true);
            int succeeded = 0;

            try
            {
                LoginInfo loginInfo;
                try { loginInfo = GlobalsEx.Addin?.GetLoginInfo(); }
                catch (Exception ex)
                {
                    LogFailure($"Could not read the GLSense login status: {ex.Message}", ex);
                    return;
                }

                if (loginInfo == null || !loginInfo.IsLoggedIn || string.IsNullOrWhiteSpace(loginInfo.LoginUrl))
                {
                    LogWarning("Not logged in - switch to Offline mode.");
                    return;
                }

                // Release zips can be several MB; HttpClient's default 100s timeout is too tight on a slow link.
                using (var client = CreateHttpClient(TimeSpan.FromMinutes(5)))
                {
                    client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", loginInfo.LoginToken);

                    foreach (var row in checkedRows)
                    {
                        try
                        {
                            LogStep($"Downloading the manifest for {row.Version} ({row.ReleaseDateDisplay})...");
                            if (string.IsNullOrWhiteSpace(row.FolderName))
                            {
                                LogFailure($"Skipping {row.Version} ({row.ReleaseDate}) - its glsenseManifests.json entry has no folderName.");
                                continue;
                            }

                            string manifestUrl = BuildVersionUrl(loginInfo.LoginUrl, row.FolderName, "manifest");
                            string manifestJson;
                            using (var response = await GetCheckedAsync(client, manifestUrl))
                                manifestJson = await response.Content.ReadAsStringAsync();

                            LogStep($"Downloading {row.FileName}...");
                            string zipUrl = BuildVersionUrl(loginInfo.LoginUrl, row.FolderName, "zip");
                            byte[] zipBytes;
                            using (var response = await GetCheckedAsync(client, zipUrl))
                                zipBytes = await response.Content.ReadAsByteArrayAsync();

                            // Extraction (checksum verify + ZipFile.ExtractToDirectory of
                            // a potentially multi-MB archive) is pure file I/O with no UI
                            // touch, so it's safe to run off whichever thread this
                            // continuation happens to be on - if that's the UI thread (this
                            // VSTO host doesn't reliably marshal continuations off it, see
                            // this file's own dispatcher-thread-loss note), doing this work
                            // inline would visibly freeze the dialog for the duration.
                            var resolved = await Task.Run(() => new UpdateBootstrapper().ExtractAndCatalog(GlobalsEx.Context, manifestJson, zipBytes, "Online"));
                            if (resolved == null)
                            {
                                LogFailure($"Failed to catalog {row.Version} ({row.ReleaseDate}) - checksum mismatch or invalid manifest.");
                                continue;
                            }

                            // Confirm the server actually returned the release that was
                            // requested - if it ignored folderName (or returned the wrong
                            // entry), don't silently count this as success or proceed to
                            // reload onto an unexpected release.
                            if (!string.Equals(resolved.Version, row.Version, StringComparison.OrdinalIgnoreCase) ||
                                !string.Equals(resolved.ReleaseDate, row.ReleaseDate, StringComparison.OrdinalIgnoreCase))
                            {
                                LogFailure($"Server returned a different release than requested for {row.Version} ({row.ReleaseDate}) - got {resolved.Version} ({resolved.ReleaseDate}).");
                                continue;
                            }

                            LogSuccess($"Cataloged {row.Version}.");
                            succeeded++;
                        }
                        catch (Exception ex)
                        {
                            // Covers failures anywhere in this row's block - the manifest/
                            // zip HTTP calls above, or ExtractAndCatalog's own extraction
                            // work - not just the network download, despite this one message
                            // covering both.
                            LogFailure($"Failed to download or catalog {row.Version} ({row.ReleaseDate}): {ex.Message}", ex);
                        }
                    }
                }

                if (succeeded == 0)
                {
                    LogFailure("No version was downloaded - nothing to reload.");
                    return;
                }

                CompleteOnlineDownload(succeeded, checkedRows.Count);
            }
            catch (Exception ex)
            {
                // Matches BtnReload_Click's own try/catch shape in this file - an outer
                // safety net so nothing from this handler's several `await` points can
                // ever escape this async void method uncaught into
                // AppDomain.UnhandledException (e.g. the window having been closed via
                // the title-bar X/Alt+F4 mid-download - see CompleteOnlineDownload's own
                // _isClosed guard for the specific case this was written for).
                LogFailure($"Unexpected error during the download: {ex.Message}", ex);
            }
            finally
            {
                SetBusy(false);
                _downloadInProgress = false;
            }
        }

        // DialogResult/Close are Window members with the same UI-thread affinity as
        // any other WPF DependencyObject/Window API - setting DialogResult or calling
        // Close() off the UI thread throws InvalidOperationException. By this point in
        // BtnDownloadAndReload_Click, several `await`s (the per-row manifest/zip downloads)
        // have already run, and this VSTO host's WPF window doesn't reliably resume
        // continuations back onto the UI thread - so this closing sequence needs the
        // same unconditional dispatcher guard as AddOnlineRows (see Task 6's fix round
        // for the identical class of bug caught there).
        private void CompleteOnlineDownload(int succeeded, int totalChecked)
        {
            if (!Dispatcher.CheckAccess())
            {
                Dispatcher.Invoke(() => CompleteOnlineDownload(succeeded, totalChecked));
                return;
            }

            // The user can close this window via the title-bar X/Alt+F4 while the
            // download loop above is still running (SetBusy disables BtnCancel, but not
            // those two close routes) - in that case the loop keeps running in the
            // background and eventually reaches here anyway. Setting DialogResult/
            // calling Close() on an already-closed Window throws InvalidOperationException,
            // which would otherwise escape BtnDownloadAndReload_Click's async void handler
            // uncaught. _isClosed is only ever read/written on the UI thread (set in
            // OnClosed), so it's safe to check here now that the dispatcher guard above
            // has already ensured we're on that thread.
            if (_isClosed)
            {
                GlobalsEx.Context?.Logger?.LogDebug("GLReloadSourcePicker: download completed after the window was already closed - discarding the result (nothing more to do; the fetched release(s) are already cataloged).");
                return;
            }

            SelectedSource = "Online";
            GlobalsEx.Context?.Logger?.LogDebug($"GLReloadSourcePicker: downloaded {succeeded} of {totalChecked} selected release(s) - proceeding with reload.");
            DialogResult = true;
            Close();
        }

        // ------------------------------------------------------------------
        // Reload / Cancel
        // ------------------------------------------------------------------

        private void BtnReload_Click(object sender, RoutedEventArgs e)
        {
            if (!_isValidated || _candidateManifestPath == null || _candidateZipPath == null) return;

            try
            {
                string manifestDir = GlobalsEx.Context.Paths.ManifestDirectory;
                if (!Directory.Exists(manifestDir)) Directory.CreateDirectory(manifestDir);

                string zipDestination = Path.Combine(manifestDir, Path.GetFileName(_candidateZipPath));
                bool zipAlreadyStaged = string.Equals(
                    Path.GetFullPath(_candidateZipPath),
                    Path.GetFullPath(zipDestination),
                    StringComparison.OrdinalIgnoreCase);

                // Delete every OTHER zip in the Manifest folder, but never the candidate
                // itself - if the user browsed Offline directly to the Manifest folder,
                // the candidate zip may already be sitting there, and deleting it before
                // the copy below would destroy the very file being staged.
                foreach (var oldZip in Directory.GetFiles(manifestDir, "*.zip"))
                {
                    if (!string.Equals(Path.GetFullPath(oldZip), Path.GetFullPath(_candidateZipPath), StringComparison.OrdinalIgnoreCase))
                        File.Delete(oldZip);
                }

                if (!zipAlreadyStaged)
                    File.Copy(_candidateZipPath, zipDestination, true);

                string manifestDestination = GlobalsEx.Context.Paths.ManifestFile;
                bool manifestAlreadyStaged = string.Equals(
                    Path.GetFullPath(_candidateManifestPath),
                    Path.GetFullPath(manifestDestination),
                    StringComparison.OrdinalIgnoreCase);

                if (!manifestAlreadyStaged)
                    File.Copy(_candidateManifestPath, manifestDestination, true);

                // Always "Offline" - BtnReload is hidden whenever Online mode is active
                // (see Mode_Checked), so this handler can only ever fire from Offline mode.
                SelectedSource = "Offline";
                GlobalsEx.Context?.Logger?.LogDebug($"GLReloadSourcePicker: staged release into Manifest folder from {SelectedSource} mode - proceeding with reload.");
                DialogResult = true;
                Close();
            }
            catch (Exception ex)
            {
                LogFailure($"Failed to stage the new release: {ex.Message}", ex);
            }
        }

        private void BtnCancel_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
            Close();
        }

        private static string ComputeSha256(string filePath)
        {
            using (var sha256 = SHA256.Create())
            using (var stream = File.OpenRead(filePath))
            {
                var hash = sha256.ComputeHash(stream);
                return BitConverter.ToString(hash).Replace("-", "");
            }
        }

        [DllImport("shell32.dll")]
        private static extern int SHGetKnownFolderPath(ref Guid rfid, uint dwFlags, IntPtr hToken, out IntPtr pszPath);

        private static readonly Guid FolderIdDownloads = new Guid("374DE290-123F-4565-9164-39C4925E467B");

        private static string GetDownloadsFolder()
        {
            try
            {
                var guid = FolderIdDownloads;
                if (SHGetKnownFolderPath(ref guid, 0, IntPtr.Zero, out IntPtr pathPtr) == 0)
                {
                    string path = Marshal.PtrToStringUni(pathPtr);
                    Marshal.FreeCoTaskMem(pathPtr);
                    return path;
                }
            }
            catch
            {
                // fall through to the profile-based fallback below
            }
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads");
        }
    }
}
