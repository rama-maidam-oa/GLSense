// OISR-23238: what is installed on this computer - the host's installer date and how the MSI was installed.
using GLSense.Addin.Core.Infrastructure;
using GLSense.Shared;
using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;

namespace GLSense.Addin.Core.Utilities.InstallerUpdate
{
    internal enum InstallKind
    {
        Unknown,        // msi.dll could not be asked
        NotFound,       // no installed product with this UpgradeCode (e.g. a developer registration)
        PerUser,        // MSIINSTALLCONTEXT_USERUNMANAGED - the normal GLSense install
        ManagedUser,    // MSIINSTALLCONTEXT_USERMANAGED - pushed per user by IT
        Machine         // MSIINSTALLCONTEXT_MACHINE - installed for all users by IT
    }

    internal static class InstalledHost
    {
        public const string GLSenseUpgradeCode = "{D4B153A7-1EE7-49BB-94C8-912EC0D469F0}";
        public const string XLEdgeUpgradeCode = "{D090F1E0-CA8E-4529-B78D-981652FFF708}";

        /// <summary>
        /// Folder of the host GLSense.dll: <c>VersionsPath</c> is <c>&lt;host folder&gt;\AddinCore\Versions</c>.
        /// </summary>
        public static string HostFolder(string versionsPath) =>
            string.IsNullOrEmpty(versionsPath) ? null : Path.GetDirectoryName(Path.GetDirectoryName(versionsPath.TrimEnd('\\')));

        /// <summary>
        /// InstallerRelease of the installed host GLSense.dll, read without loading it for execution. Null when the host
        /// predates InstallerRelease (14-Dec-2026) - older than every MSI that has this feature - or can't be read.
        /// </summary>
        public static DateTime? HostInstallerRelease(string hostDllPath)
        {
            try
            {
                if (string.IsNullOrEmpty(hostDllPath) || !File.Exists(hostDllPath)) return null;
                Assembly asm = Assembly.ReflectionOnlyLoadFrom(hostDllPath);
                string value = CustomAttributeData.GetCustomAttributes(asm)
                    .Where(a => a.AttributeType.FullName == typeof(AssemblyMetadataAttribute).FullName && a.ConstructorArguments.Count == 2)
                    .Where(a => string.Equals(a.ConstructorArguments[0].Value as string, "InstallerRelease", StringComparison.OrdinalIgnoreCase))
                    .Select(a => a.ConstructorArguments[1].Value as string)
                    .FirstOrDefault();
                return InstallerRelease.Parse(value);
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"InstalledHost: could not read InstallerRelease from '{hostDllPath}': {ex.GetType().Name}: {ex.Message}");
                return null;
            }
        }

        /// <summary>How the product with <paramref name="upgradeCode"/> is installed for this user.</summary>
        public static InstallKind GetInstallKind(string upgradeCode)
        {
            try
            {
                var product = new StringBuilder(39);
                if (MsiEnumRelatedProducts(upgradeCode, 0, 0, product) != 0) return InstallKind.NotFound;

                int context;
                var sid = new StringBuilder(256);
                int sidLen = sid.Capacity;
                uint rc = MsiEnumProductsEx(product.ToString(), null, MsiContextAll, 0, null, out context, sid, ref sidLen);
                if (rc != 0) return InstallKind.Unknown;
                switch (context)
                {
                    case 1: return InstallKind.ManagedUser;
                    case 2: return InstallKind.PerUser;
                    case 4: return InstallKind.Machine;
                    default: return InstallKind.Unknown;
                }
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"InstalledHost: install context for {upgradeCode} failed: {ex.Message}");
                return InstallKind.Unknown;
            }
        }

        private const int MsiContextAll = 7;   // USERMANAGED | USERUNMANAGED | MACHINE

        [DllImport("msi.dll", CharSet = CharSet.Unicode)]
        private static extern uint MsiEnumRelatedProducts(string upgradeCode, int reserved, int index, StringBuilder productCode);

        [DllImport("msi.dll", CharSet = CharSet.Unicode)]
        private static extern uint MsiEnumProductsEx(string productCode, string userSid, int context, int index,
            StringBuilder installedProductCode, out int installedContext, StringBuilder sid, ref int sidLength);
    }
}
