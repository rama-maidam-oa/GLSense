using System;
using System.Collections.Generic;
using System.Diagnostics.Eventing.Reader;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace GLSense.Updater
{
    /// <summary>Outcome codes - the same names the core uses (spec "Blockers"); written to result.json.</summary>
    internal static class Outcome
    {
        public const string Installed = "Installed";
        public const string InstalledRestartNeeded = "InstalledRestartNeeded";
        public const string Cancelled = "Cancelled";
        public const string ExcelStillRunning = "ExcelStillRunning";
        public const string InstallerBusy = "InstallerBusy";
        public const string InstallBlockedByPolicy = "InstallBlockedByPolicy";
        public const string InstallFailed = "InstallFailed";
        public const string UpdaterError = "UpdaterError";

        public static bool IsSuccess(string outcome) => outcome == Installed || outcome == InstalledRestartNeeded;

        /// <summary>msiexec exit code -> outcome.</summary>
        public static string FromExitCode(int code)
        {
            switch (code)
            {
                case 0: return Installed;
                case 3010:                                   // ERROR_SUCCESS_REBOOT_REQUIRED
                case 1641: return InstalledRestartNeeded;    // ERROR_SUCCESS_REBOOT_INITIATED
                case 1602: return Cancelled;                 // ERROR_INSTALL_USEREXIT
                case 1618: return InstallerBusy;             // ERROR_INSTALL_ALREADY_RUNNING
                case 1625:                                   // ERROR_INSTALL_PACKAGE_REJECTED (forbidden by policy)
                case 1643:                                   // ERROR_PATCH_PACKAGE_REJECTED
                case 1644:                                   // ERROR_INSTALL_REJECTED (customizations forbidden)
                case 1260: return InstallBlockedByPolicy;    // ERROR_ACCESS_DISABLED_BY_POLICY (SRP / AppLocker)
                default: return InstallFailed;
            }
        }

        /// <summary>Short text for the updater window. The core shows the full "Why / What to do" later.</summary>
        public static string Message(string outcome, string product)
        {
            switch (outcome)
            {
                case Installed: return $"{product} was updated.";
                case InstalledRestartNeeded: return $"{product} was updated. Restart Windows to finish.";
                case Cancelled: return "The update was cancelled. Nothing was changed.";
                case ExcelStillRunning: return "Excel is still running, so the update was not installed.";
                case InstallerBusy: return "Another installation is in progress. Try again later.";
                case InstallBlockedByPolicy: return "Installing software is blocked by your company's policy. Contact your IT team.";
                case UpdaterError: return "The update could not be started. Nothing was changed.";
                default: return $"{product} could not be updated. Nothing was changed.";
            }
        }
    }

    /// <summary>What the updater learnt about one msiexec run.</summary>
    internal sealed class MsiResult
    {
        public string Product;
        public string Msi;
        public string Log;
        public int ExitCode = -1;
        public string Outcome;
    }

    internal static class Diagnosis
    {
        private static readonly Regex MsiError = new Regex(@"\bError (1\d{3}|2\d{3})\b", RegexOptions.Compiled);

        /// <summary>First "Error 1xxx" line of a verbose MSI log, or null.</summary>
        public static string FirstMsiError(string logPath)
        {
            try
            {
                if (string.IsNullOrEmpty(logPath) || !File.Exists(logPath)) return null;
                foreach (string line in File.ReadLines(logPath))   // BOM-aware; msiexec writes UTF-16 with BOM
                    if (MsiError.IsMatch(line)) return line.Trim();
            }
            catch { /* the log is extra information only */ }
            return null;
        }

        /// <summary>
        /// AppLocker "MSI and Script" event 8004 (an .msi was blocked) since <paramref name="since"/>, or null.
        /// Reading the log may be denied by policy; that only loses the specific wording.
        /// </summary>
        public static int? AppLockerMsiBlocked(DateTime since)
        {
            try
            {
                string t = since.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss.fffZ", CultureInfo.InvariantCulture);
                var q = new EventLogQuery("Microsoft-Windows-AppLocker/MSI and Script", PathType.LogName,
                    $"*[System[(EventID=8004) and TimeCreated[@SystemTime>='{t}']]]");
                using (var r = new EventLogReader(q))
                using (EventRecord e = r.ReadEvent())
                    return e?.Id;
            }
            catch { return null; }
        }
    }

    /// <summary>Writes result.json by hand (no JSON library in this exe). Read by the core with System.Text.Json.</summary>
    internal static class ResultFile
    {
        public static string ToJson(string outcome, MsiResult failed, int? eventId, string detail, IList<MsiResult> all)
        {
            var sb = new StringBuilder();
            sb.Append("{\n");
            Field(sb, "outcome", outcome);
            sb.Append("  \"exitCode\": ").Append(failed?.ExitCode.ToString(CultureInfo.InvariantCulture) ?? "null").Append(",\n");
            Field(sb, "product", failed?.Product);
            Field(sb, "msi", failed?.Msi);
            Field(sb, "log", failed?.Log);
            sb.Append("  \"eventId\": ").Append(eventId?.ToString(CultureInfo.InvariantCulture) ?? "null").Append(",\n");
            Field(sb, "detail", detail);
            Field(sb, "when", DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture));
            sb.Append("  \"products\": [");
            for (int i = 0; i < all.Count; i++)
            {
                var m = all[i];
                sb.Append(i == 0 ? "\n" : ",\n").Append("    { \"name\": ").Append(Str(m.Product))
                  .Append(", \"exitCode\": ").Append(m.ExitCode.ToString(CultureInfo.InvariantCulture))
                  .Append(", \"outcome\": ").Append(Str(m.Outcome)).Append(", \"log\": ").Append(Str(m.Log)).Append(" }");
            }
            sb.Append(all.Count == 0 ? "]\n" : "\n  ]\n").Append("}\n");
            return sb.ToString();
        }

        private static void Field(StringBuilder sb, string name, string value) =>
            sb.Append("  \"").Append(name).Append("\": ").Append(Str(value)).Append(",\n");

        public static string Str(string s)
        {
            if (s == null) return "null";
            var sb = new StringBuilder("\"");
            foreach (char c in s)
            {
                switch (c)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default:
                        if (c < 0x20) sb.Append("\\u").Append(((int)c).ToString("x4", CultureInfo.InvariantCulture));
                        else sb.Append(c);
                        break;
                }
            }
            return sb.Append('"').ToString();
        }
    }
}
