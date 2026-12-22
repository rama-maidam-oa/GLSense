// OISR-23238: decides whether to offer a new installer, and runs Download / Download and Install.
// Spec "Flow". The window (Views\GLInstallerUpdate) calls these; PostLoginUpdateCheck calls Prepare.
using GLSense.Addin.Core.Infrastructure;
using GLSense.Shared;
using System;
using System.Diagnostics;
using System.Diagnostics.Eventing.Reader;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace GLSense.Addin.Core.Utilities.InstallerUpdate
{
    /// <summary>Everything the window needs to show an offer.</summary>
    internal sealed class InstallerOffer
    {
        public string Product = "GLSense";
        public string AddonKey = InstallerUpdateClient.GLSenseKey;
        public string LoginUrl;
        public string LoginToken;
        public InstallerInfo Info;
        public DateTime AvailableDate;
        public DateTime? InstalledDate;
        public string InstalledVersion;
        public PreCheckResult PreCheck;
        public InstallerUpdateState State;
        public bool Suppressed;   // "Not now" or blocked before for this installer date: remind only, no offer
        public string FileName => Info?.SafeFileName ?? "OrbitGLSense.msi";
    }

    internal sealed class StartResult
    {
        public string Outcome;   // null = updater running, Excel may close
        public string Detail;
        public int? EventId;
        public string RuleId;
    }

    internal static class InstallerUpdateFlow
    {
        private static readonly TimeSpan InfoTimeout = TimeSpan.FromSeconds(10);
        private static readonly TimeSpan StartedTimeout = TimeSpan.FromSeconds(15);
        private const string UpdaterExe = "GLSense.Updater.exe";

        /// <summary>
        /// Background part (no UI): is a newer installer available, and may it be offered? Null when there is nothing
        /// to offer. <paramref name="requiredInstaller"/> is the host's answer (dd-MMM-yyyy) when a newer DLL release
        /// needs a later MSI - used when the server gives no installer details.
        /// </summary>
        public static InstallerOffer Prepare(string loginUrl, string loginToken, string requiredInstaller)
        {
            try
            {
                var paths = ServiceLocator.Paths;
                string hostDll = Path.Combine(InstalledHost.HostFolder(paths.VersionsPath) ?? "", "GLSense.dll");
                DateTime? installed = InstalledHost.HostInstallerRelease(hostDll);

                InstallerInfo info = InstallerUpdateClient.GetInfoAsync(loginUrl, loginToken, InstallerUpdateClient.GLSenseKey, InfoTimeout, CancellationToken.None)
                    .GetAwaiter().GetResult();
                DateTime? available = info?.ReleaseDateValue;
                if (available == null && DateTime.TryParseExact(requiredInstaller, "dd-MMM-yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime req))
                {
                    available = req;   // no details from the server: download unchecked size/hash, signature still checked
                    info = new InstallerInfo { FileName = "OrbitGLSense.msi", ReleaseDate = req.ToString(InstallerRelease.DateFormat, CultureInfo.InvariantCulture) };
                }
                if (available == null || (installed.HasValue && available.Value <= installed.Value))
                {
                    ServiceLocator.Logger?.LogDebug($"InstallerUpdateFlow: no newer installer (installed {installed:yyyy-MM-dd}, available {available:yyyy-MM-dd}).");
                    return null;
                }

                var state = InstallerUpdateState.ForCurrentUser();
                if (!state.ShouldOffer(available.Value))
                {
                    ServiceLocator.Logger?.LogInfo($"InstallerUpdateFlow: installer of {available:yyyy-MM-dd} not offered again (state: {state.ReadState()?.Outcome}).");
                    return new InstallerOffer { AvailableDate = available.Value, InstalledDate = installed, Info = info, State = state, Suppressed = true, LoginUrl = loginUrl, LoginToken = loginToken };
                }

                var pre = InstallerPreChecks.Evaluate(InstallerPreChecks.Read(InstalledHost.GLSenseUpgradeCode, info.SelfInstall, info.Size ?? 0));
                ServiceLocator.Logger?.LogInfo($"InstallerUpdateFlow: installer of {available:yyyy-MM-dd} available (installed {installed:yyyy-MM-dd}); pre-check: {pre.Outcome ?? "can install"}{(pre.Warning != null ? ", shared session" : "")}.");
                return new InstallerOffer
                {
                    LoginUrl = loginUrl, LoginToken = loginToken, Info = info, AvailableDate = available.Value,
                    InstalledDate = installed, InstalledVersion = ServiceLocator.Context?.Version, PreCheck = pre, State = state
                };
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"InstallerUpdateFlow.Prepare failed - no offer: {ex.GetType().Name}: {ex.Message}");
                return null;
            }
        }

        public static string DownloadTarget(InstallerOffer offer) => Path.Combine(offer.State.Folder, offer.FileName);

        public static string DownloadsFolder()
        {
            string d = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads");
            return Directory.Exists(d) ? d : Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
        }

        /// <summary>Copies the verified installer to the Downloads folder; returns the new path.</summary>
        public static string CopyToDownloads(string installer)
        {
            string target = Path.Combine(DownloadsFolder(), Path.GetFileName(installer));
            File.Copy(installer, target, true);
            return target;
        }

        /// <summary>
        /// Starts GLSense.Updater.exe and waits until it says it is running. Excel must only be closed when this
        /// returns Outcome null (spec decision 5).
        /// </summary>
        public static async Task<StartResult> StartUpdaterAsync(InstallerOffer offer, string installer, bool relaunch)
        {
            var r = new StartResult();
            DateTime started = DateTime.Now;
            try
            {
                string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, UpdaterExe);
                if (!File.Exists(source)) { r.Outcome = InstallerOutcome.UpdaterError; r.Detail = "Updater not found: " + source; return r; }
                Directory.CreateDirectory(offer.State.UpdaterFolder);
                string exe = Path.Combine(offer.State.UpdaterFolder, UpdaterExe);
                File.Copy(source, exe, true);
                foreach (string f in new[] { offer.State.StartedPath, offer.State.ResultPath })
                    if (File.Exists(f)) File.Delete(f);

                int session = Process.GetCurrentProcess().SessionId;
                string pids = string.Join(",", Process.GetProcessesByName("EXCEL").Select(p => ExcelPid(p, session)).Where(id => id > 0));
                string logDir = Path.Combine(offer.State.Folder, "logs");
                string args = $"--msi \"{offer.Product}={installer}\" --result \"{offer.State.ResultPath}\" --started \"{offer.State.StartedPath}\" " +
                              $"--log-dir \"{logDir}\" --excel-pids \"{pids}\"" + (relaunch ? " --relaunch" : "");
                ServiceLocator.Logger?.LogInfo($"InstallerUpdateFlow: starting updater: {exe} {args}");

                Process p;
                try { p = Process.Start(new ProcessStartInfo(exe, args) { UseShellExecute = false }); }
                catch (Exception ex)
                {
                    Diagnose(r, started, ex.Message);
                    return r;
                }

                var until = DateTime.Now + StartedTimeout;
                while (DateTime.Now < until)
                {
                    if (File.Exists(offer.State.StartedPath)) { ServiceLocator.Logger?.LogInfo("InstallerUpdateFlow: updater is running."); return r; }
                    if (p != null && p.HasExited) break;
                    await Task.Delay(250).ConfigureAwait(false);
                }
                Diagnose(r, started, p != null && p.HasExited ? $"Updater exited with code {p.ExitCode} before starting." : "Updater did not start within 15 seconds.");
                try { if (p != null && !p.HasExited) p.Kill(); } catch { }
                return r;
            }
            catch (Exception ex)
            {
                r.Outcome = InstallerOutcome.UpdaterError;
                r.Detail = $"{ex.GetType().Name}: {ex.Message}";
                return r;
            }
        }

        /// <summary>The process id when it runs in <paramref name="session"/>, else 0. Disposes the process.</summary>
        private static int ExcelPid(Process p, int session)
        {
            using (p) { try { return p.SessionId == session ? p.Id : 0; } catch { return 0; } }
        }

        /// <summary>The updater couldn't start or didn't report in: Defender ASR (event 1121) or something else.</summary>
        private static void Diagnose(StartResult r, DateTime since, string detail)
        {
            r.Detail = detail;
            r.Outcome = InstallerOutcome.UpdaterBlocked;
            try
            {
                string t = since.AddSeconds(-5).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture);
                var q = new EventLogQuery("Microsoft-Windows-Windows Defender/Operational", PathType.LogName,
                    $"*[System[(EventID=1121) and TimeCreated[@SystemTime>='{t}']]]");
                using (var reader = new EventLogReader(q))
                using (EventRecord e = reader.ReadEvent())
                {
                    if (e == null) return;
                    r.Outcome = InstallerOutcome.BlockedByAsr;
                    r.EventId = e.Id;
                    string text = null;
                    try { text = e.FormatDescription(); } catch { }
                    var m = Regex.Match(text ?? "", @"[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}");
                    if (m.Success) r.RuleId = m.Value;
                }
            }
            catch { /* event log not readable: keep UpdaterBlocked */ }
            ServiceLocator.Logger?.LogWarn($"InstallerUpdateFlow: updater did not start - {r.Outcome}: {detail}{(r.RuleId != null ? " rule " + r.RuleId : "")}");
        }

        /// <summary>Asks Excel to close. Excel shows its own save prompts; if the user cancels, Excel stays open.</summary>
        public static void QuitExcel()
        {
            try { ServiceLocator.ExcelApp?.Quit(); }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"InstallerUpdateFlow: Excel Quit failed: {ex.Message}"); }
        }
    }
}
