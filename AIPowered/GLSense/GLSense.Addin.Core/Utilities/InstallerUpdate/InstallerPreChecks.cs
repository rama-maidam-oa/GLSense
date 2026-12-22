// OISR-23238: checks made before offering to install (spec "Blockers", part 1). Reading is separate from deciding,
// so Evaluate can be checked with plain values.
using Microsoft.Win32;
using System;
using System.IO;

namespace GLSense.Addin.Core.Utilities.InstallerUpdate
{
    internal sealed class PreCheckInput
    {
        public bool PolicyDisabled;          // HKLM/HKCU\SOFTWARE\Policies\Orbit Analytics\GLSense DisableInstallerUpdate = 1
        public bool? ServerSelfInstall;      // installer details "selfInstall"
        public InstallKind InstallKind;
        public int DisableMsi;               // HKLM\SOFTWARE\Policies\Microsoft\Windows\Installer DisableMSI
        public int DisableUserInstalls;      // ... DisableUserInstalls
        public int NetRelease;               // HKLM\...\NDP\v4\Full Release
        public long FreeBytes = -1;          // on the drive that holds %LOCALAPPDATA%
        public long InstallerSize;
        public bool SharedSession;           // Citrix / remote desktop session
    }

    internal sealed class PreCheckResult
    {
        public string Outcome;   // null = installing can be offered
        public string Warning;   // shown but not blocking
        public bool CanInstall => Outcome == null;
    }

    internal static class InstallerPreChecks
    {
        public const int Net481Release = 533320;

        public static PreCheckResult Evaluate(PreCheckInput i)
        {
            var r = new PreCheckResult();
            if (i.SharedSession) r.Warning = "In shared or virtual desktop environments, updates are usually installed by your IT team.";

            if (i.PolicyDisabled || i.ServerSelfInstall == false) r.Outcome = InstallerOutcome.DisabledByOrganisation;
            else if (i.InstallKind == InstallKind.Machine || i.InstallKind == InstallKind.ManagedUser) r.Outcome = InstallerOutcome.ManagedInstall;
            else if (i.InstallKind == InstallKind.NotFound) r.Outcome = InstallerOutcome.NotInstalledByInstaller;
            else if (i.DisableMsi == 1 || i.DisableMsi == 2 || i.DisableUserInstalls == 1) r.Outcome = InstallerOutcome.InstallerDisabledByPolicy;
            else if (i.NetRelease > 0 && i.NetRelease < Net481Release) r.Outcome = InstallerOutcome.PrerequisiteMissing;
            else if (i.FreeBytes >= 0 && i.InstallerSize > 0 && i.FreeBytes < 3 * i.InstallerSize) r.Outcome = InstallerOutcome.LowDiskSpace;
            return r;
        }

        /// <summary>Reads this computer's values. Anything unreadable is left at "no block".</summary>
        public static PreCheckInput Read(string upgradeCode, bool? serverSelfInstall, long installerSize)
        {
            var i = new PreCheckInput
            {
                ServerSelfInstall = serverSelfInstall,
                InstallerSize = installerSize,
                InstallKind = InstalledHost.GetInstallKind(upgradeCode),
                PolicyDisabled = ReadInt(Registry.LocalMachine, @"SOFTWARE\Policies\Orbit Analytics\GLSense", "DisableInstallerUpdate") == 1
                              || ReadInt(Registry.CurrentUser, @"SOFTWARE\Policies\Orbit Analytics\GLSense", "DisableInstallerUpdate") == 1,
                DisableMsi = ReadInt(Registry.LocalMachine, @"SOFTWARE\Policies\Microsoft\Windows\Installer", "DisableMSI"),
                DisableUserInstalls = ReadInt(Registry.LocalMachine, @"SOFTWARE\Policies\Microsoft\Windows\Installer", "DisableUserInstalls"),
                NetRelease = ReadInt(Registry.LocalMachine, @"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full", "Release"),
                SharedSession = IsSharedSession()
            };
            try
            {
                string root = Path.GetPathRoot(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData));
                i.FreeBytes = new DriveInfo(root).AvailableFreeSpace;
            }
            catch { i.FreeBytes = -1; }
            return i;
        }

        private static bool IsSharedSession()
        {
            string session = Environment.GetEnvironmentVariable("SESSIONNAME") ?? "";
            if (session.StartsWith("ICA", StringComparison.OrdinalIgnoreCase)) return true;
            try
            {
                using (var k = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Citrix\VirtualDesktopAgent"))
                    if (k != null) return true;
            }
            catch { }
            return false;
        }

        private static int ReadInt(RegistryKey hive, string path, string name)
        {
            try
            {
                using (var k = RegistryKey.OpenBaseKey(hive == Registry.LocalMachine ? RegistryHive.LocalMachine : RegistryHive.CurrentUser, RegistryView.Registry64)
                    .OpenSubKey(path))
                {
                    object v = k?.GetValue(name);
                    if (v is int n) return n;
                    return v != null && int.TryParse(v.ToString(), out int p) ? p : 0;
                }
            }
            catch { return 0; }
        }
    }
}
