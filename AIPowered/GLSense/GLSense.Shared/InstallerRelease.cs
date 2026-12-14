using System;
using System.Globalization;
using System.Linq;
using System.Reflection;

namespace GLSense.Shared
{
    /// <summary>
    /// Reads the MSI date a build belongs to: [assembly: AssemblyMetadata("InstallerRelease", "yyyy-MM-dd")]
    /// in GLSenseSharedVersion.cs. See docs/superpowers/specs/2026-12-14-installer-aware-updates-design.md.
    /// </summary>
    public static class InstallerRelease
    {
        public const string DateFormat = "yyyy-MM-dd";

        /// <summary>The InstallerRelease date of <paramref name="assembly"/>, or null when it is missing or unparseable.</summary>
        public static DateTime? Read(Assembly assembly)
        {
            string value = assembly?.GetCustomAttributes<AssemblyMetadataAttribute>()
                .FirstOrDefault(a => string.Equals(a.Key, "InstallerRelease", StringComparison.OrdinalIgnoreCase))?.Value;
            return Parse(value);
        }

        /// <summary><paramref name="text"/> as a yyyy-MM-dd date, or null.</summary>
        public static DateTime? Parse(string text) =>
            DateTime.TryParseExact(text?.Trim(), DateFormat, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date)
                ? date : (DateTime?)null;
    }
}
