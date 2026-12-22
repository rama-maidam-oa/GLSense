// OISR-23238: files under %LOCALAPPDATA%\ORBIT\Excel_Logs\GLSense_Logs\InstallerUpdate\
//   state.json   last decision per installer date: { "msiReleaseDate", "outcome", "when" }
//   result.json  written by GLSense.Updater.exe; read once at the next Excel start, then renamed result-<stamp>.json
using GLSense.Addin.Core.Helpers;
using GLSense.Addin.Core.Infrastructure;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.Json;

namespace GLSense.Addin.Core.Utilities.InstallerUpdate
{
    internal sealed class InstallerState
    {
        public string MsiReleaseDate { get; set; }
        public string Outcome { get; set; }
        public string When { get; set; }
    }

    /// <summary>result.json as GLSense.Updater writes it.</summary>
    internal sealed class UpdaterResult
    {
        public string Outcome { get; set; }
        public int? ExitCode { get; set; }
        public string Product { get; set; }
        public string Msi { get; set; }
        public string Log { get; set; }
        public int? EventId { get; set; }
        public string Detail { get; set; }
        public string When { get; set; }
        public List<UpdaterProductResult> Products { get; set; }
    }

    internal sealed class UpdaterProductResult
    {
        public string Name { get; set; }
        public int ExitCode { get; set; }
        public string Outcome { get; set; }
        public string Log { get; set; }
    }

    internal sealed class InstallerUpdateState
    {
        public string Folder { get; }
        public string StatePath => Path.Combine(Folder, "state.json");
        public string ResultPath => Path.Combine(Folder, "result.json");
        public string StartedPath => Path.Combine(Folder, "started.flag");
        public string UpdaterFolder => Path.Combine(Folder, "updater");

        public InstallerUpdateState(string folder) { Folder = folder; }

        /// <summary>Default location under the GLSense logs root.</summary>
        public static InstallerUpdateState ForCurrentUser() =>
            new InstallerUpdateState(Path.Combine(ServiceLocator.Paths.Root, "InstallerUpdate"));

        /// <summary>
        /// False when the user already said "Not now" to this installer date, downloaded it, or it was blocked on this computer.
        /// A later installer date is always offered.
        /// </summary>
        public bool ShouldOffer(DateTime msiReleaseDate)
        {
            InstallerState s = ReadState();
            if (s == null) return true;
            bool sameInstaller = string.Equals(s.MsiReleaseDate, msiReleaseDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), StringComparison.Ordinal);
            return !(sameInstaller && (s.Outcome == InstallerOutcome.NotNow || s.Outcome == InstallerOutcome.Downloaded || InstallerOutcome.IsBlocked(s.Outcome)));
        }

        public InstallerState ReadState()
        {
            try { return File.Exists(StatePath) ? JsonSerializer.Deserialize<InstallerState>(File.ReadAllText(StatePath), JsonGlobals.Options) : null; }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"InstallerUpdateState: unreadable state.json ignored: {ex.Message}"); return null; }
        }

        public void SaveState(DateTime msiReleaseDate, string outcome)
        {
            try
            {
                Directory.CreateDirectory(Folder);
                var s = new InstallerState
                {
                    MsiReleaseDate = msiReleaseDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                    Outcome = outcome,
                    When = DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture)
                };
                File.WriteAllText(StatePath, JsonSerializer.Serialize(s, JsonGlobals.Options), new UTF8Encoding(false));
            }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"InstallerUpdateState: could not save state.json: {ex.Message}"); }
        }

        /// <summary>The updater's result, once: the file is renamed so it isn't shown again. Null when there is none.</summary>
        public UpdaterResult TakeResult()
        {
            if (!File.Exists(ResultPath)) return null;
            UpdaterResult result = null;
            try { result = JsonSerializer.Deserialize<UpdaterResult>(File.ReadAllText(ResultPath), JsonGlobals.Options); }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"InstallerUpdateState: unreadable result.json: {ex.Message}"); }
            try { File.Move(ResultPath, Path.Combine(Folder, $"result-{DateTime.Now:yyyyMMdd_HHmmss}.json")); }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"InstallerUpdateState: could not archive result.json: {ex.Message}"); }
            return result;
        }

        /// <summary>The text for "Copy details for IT" (also logged).</summary>
        public static string DetailsForIt(string product, InstallerInfo info, string outcome, string installerPath,
            string sha256, string signer, int? exitCode, int? eventId, string ruleId, string detail, string msiLog)
        {
            var sb = new StringBuilder();
            sb.AppendLine($"{product} installer update - details for IT");
            sb.AppendLine($"Result: {outcome}");
            sb.AppendLine($"Installer: {info?.FileName} version {info?.Version}, released {info?.ReleaseDate}");
            if (!string.IsNullOrEmpty(installerPath)) sb.AppendLine($"File: {installerPath}");
            if (!string.IsNullOrEmpty(sha256)) sb.AppendLine($"SHA256: {sha256}");
            if (!string.IsNullOrEmpty(signer)) sb.AppendLine($"Publisher: {signer}");
            if (exitCode.HasValue) sb.AppendLine($"Windows Installer exit code: {exitCode}");
            if (eventId.HasValue) sb.AppendLine($"Event ID: {eventId}");
            if (!string.IsNullOrEmpty(ruleId)) sb.AppendLine($"Rule: {ruleId}");
            if (!string.IsNullOrEmpty(detail)) sb.AppendLine($"Detail: {detail}");
            if (!string.IsNullOrEmpty(msiLog)) sb.AppendLine($"Installer log: {msiLog}");
            sb.AppendLine($"Windows: {Environment.OSVersion.VersionString}");
            sb.AppendLine($"When: {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
            return sb.ToString();
        }
    }
}
