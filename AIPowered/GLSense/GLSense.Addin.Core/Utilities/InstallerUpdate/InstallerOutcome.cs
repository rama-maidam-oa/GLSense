// OISR-23238: outcome codes of the installer update and their texts for the user.
// Spec: docs/superpowers/specs/2026-12-22-auto-install-msi-design.md ("Blockers"). The updater
// (GLSense.Updater\InstallOutcome.cs) writes the same codes into result.json.
namespace GLSense.Addin.Core.Utilities.InstallerUpdate
{
    internal static class InstallerOutcome
    {
        // checked before trying
        public const string DisabledByOrganisation = "DisabledByOrganisation";
        public const string ManagedInstall = "ManagedInstall";
        public const string NotInstalledByInstaller = "NotInstalledByInstaller";
        public const string InstallerDisabledByPolicy = "InstallerDisabledByPolicy";
        public const string PrerequisiteMissing = "PrerequisiteMissing";
        public const string LowDiskSpace = "LowDiskSpace";
        // found after a failure (core side)
        public const string DownloadFailed = "DownloadFailed";
        public const string QuarantinedBySecurity = "QuarantinedBySecurity";
        public const string VerificationFailed = "VerificationFailed";
        public const string BlockedByAsr = "BlockedByAsr";
        public const string UpdaterBlocked = "UpdaterBlocked";
        // written by the updater
        public const string Installed = "Installed";
        public const string InstalledRestartNeeded = "InstalledRestartNeeded";
        public const string Cancelled = "Cancelled";
        public const string ExcelStillRunning = "ExcelStillRunning";
        public const string InstallerBusy = "InstallerBusy";
        public const string InstallBlockedByPolicy = "InstallBlockedByPolicy";
        public const string InstallFailed = "InstallFailed";
        public const string UpdaterError = "UpdaterError";
        // the user's own choice
        public const string NotNow = "NotNow";
        public const string Downloaded = "Downloaded";   // Download only: the user installs it, no offer again

        public static bool IsSuccess(string code) => code == Installed || code == InstalledRestartNeeded;

        /// <summary>
        /// Blocked by the computer's setup (policy, security software, IT-managed install). For these the add-in
        /// offers Download only and does not offer to install the same installer again.
        /// </summary>
        public static bool IsBlocked(string code) =>
            code == DisabledByOrganisation || code == ManagedInstall || code == NotInstalledByInstaller ||
            code == InstallerDisabledByPolicy || code == PrerequisiteMissing || code == QuarantinedBySecurity ||
            code == BlockedByAsr || code == UpdaterBlocked || code == InstallBlockedByPolicy;

        /// <summary>"Why" line for the user, product name filled in.</summary>
        public static string Why(string code, string product)
        {
            switch (code)
            {
                case DisabledByOrganisation: return $"Your organisation manages {product} updates.";
                case ManagedInstall: return $"{product} was installed on this computer by your IT team.";
                case NotInstalledByInstaller: return $"{product} on this computer was not installed with its installer.";
                case InstallerDisabledByPolicy: return "Your company's settings don't allow you to install software.";
                case PrerequisiteMissing: return "This update needs a Windows component that only an administrator can install.";
                case LowDiskSpace: return "There is not enough free disk space to install the update.";
                case DownloadFailed: return "The installer could not be downloaded from the server.";
                case QuarantinedBySecurity: return "Security software on this computer removed or locked the downloaded installer.";
                case VerificationFailed: return "The downloaded installer failed its security check.";
                case BlockedByAsr: return "Your company's security settings stop Excel from starting the installer.";
                case UpdaterBlocked: return "Something on this computer blocked the update installer, probably security software.";
                case ExcelStillRunning: return "Excel was still running, so the update could not be installed.";
                case InstallerBusy: return "Another installation was in progress.";
                case InstallBlockedByPolicy: return "Installing software is blocked by your company's policy.";
                case InstallFailed: return "The installer reported an error. Nothing was changed.";
                case UpdaterError: return "The update could not be started. Nothing was changed.";
                case Cancelled: return "The update was cancelled. Nothing was changed.";
                default: return $"{product} could not be updated.";
            }
        }

        /// <summary>"What to do" line for the user.</summary>
        public static string WhatToDo(string code)
        {
            switch (code)
            {
                case DisabledByOrganisation:
                case ManagedInstall:
                case InstallerDisabledByPolicy:
                case PrerequisiteMissing:
                case InstallBlockedByPolicy:
                    return "Contact your IT team. You can download the installer and send it to them, with the details from Copy details for IT.";
                case NotInstalledByInstaller:
                    return "Install it yourself from the downloaded file, or contact your IT team.";
                case LowDiskSpace:
                    return "Free some disk space and try again.";
                case DownloadFailed:
                    return "Check your network connection and try again later.";
                case QuarantinedBySecurity:
                case BlockedByAsr:
                case UpdaterBlocked:
                    return "Install it yourself from the downloaded file, or send the details (Copy details for IT) to your IT team.";
                case VerificationFailed:
                    return "Try again later. If it keeps happening, send the details (Copy details for IT) to your IT team.";
                case ExcelStillRunning:
                case InstallerBusy:
                    return "The update will be offered again the next time you log in.";
                case InstallFailed:
                case UpdaterError:
                    return "Install it yourself from the downloaded file, or send the details (Copy details for IT) to your IT team.";
                default:
                    return "";
            }
        }
    }
}
