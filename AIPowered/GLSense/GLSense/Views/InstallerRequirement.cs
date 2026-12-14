using GLSense.Shared;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.Json;

namespace GLSense
{
    /// <summary>
    /// The "requiresInstaller" date of a release: the MSI its zip was built against. A release whose date is later
    /// than the installed host's can't be loaded with Reload - the user installs the new MSI instead. Missing, blank
    /// or unparseable means no requirement (every zip published before this field existed).
    /// Read from the raw JSON, not VersionInfo: VersionInfo crosses the AppDomain boundary.
    /// See docs/superpowers/specs/2026-12-14-installer-aware-updates-design.md.
    /// </summary>
    public static class InstallerRequirement
    {
        public static DateTime? TryParse(string text) => InstallerRelease.Parse(text);

        public static string Display(DateTime date) => date.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture);

        /// <summary>folderName -> required installer date, for the index entries that have both. Invalid JSON: empty.</summary>
        public static Dictionary<string, DateTime> ReadIndex(string indexJson)
        {
            var result = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
            foreach (JsonElement entry in Entries(indexJson))
            {
                string folder = Text(entry, "folderName");
                DateTime? required = TryParse(Text(entry, "requiresInstaller"));
                if (!string.IsNullOrWhiteSpace(folder) && required.HasValue)
                    result[folder] = required.Value;
            }
            return result;
        }

        /// <summary>The requirement of a manifest.json (one object, or an array: the latest of its entries), or null.</summary>
        public static DateTime? ReadManifest(string manifestJson)
        {
            DateTime? latest = null;
            foreach (JsonElement entry in Entries(manifestJson))
            {
                DateTime? required = TryParse(Text(entry, "requiresInstaller"));
                if (required.HasValue && (!latest.HasValue || required > latest)) latest = required;
            }
            return latest;
        }

        /// <summary>Marks (and unticks) each row whose release needs a later installer than <paramref name="installed"/>.</summary>
        public static void Apply(IEnumerable<OnlineReleaseRow> rows, Dictionary<string, DateTime> requirements, DateTime installed)
        {
            if (rows == null || requirements == null) return;
            foreach (OnlineReleaseRow row in rows)
            {
                row.RequiredInstaller = row.FolderName != null && requirements.TryGetValue(row.FolderName, out DateTime required) && required > installed
                    ? required : (DateTime?)null;
                if (row.NeedsNewerInstaller) row.IsChecked = false; // the classifier may have pre-ticked it
            }
        }

        private static List<JsonElement> Entries(string json)
        {
            var list = new List<JsonElement>();
            try
            {
                using (JsonDocument doc = JsonDocument.Parse(json ?? string.Empty))
                {
                    JsonElement root = doc.RootElement;
                    if (root.ValueKind == JsonValueKind.Array)
                        foreach (JsonElement e in root.EnumerateArray()) list.Add(e.Clone());
                    else if (root.ValueKind == JsonValueKind.Object)
                        list.Add(root.Clone());
                }
            }
            catch (JsonException) { }
            return list;
        }

        private static string Text(JsonElement entry, string name)
        {
            if (entry.ValueKind != JsonValueKind.Object) return null;
            foreach (JsonProperty p in entry.EnumerateObject())
                if (string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase))
                    return p.Value.ValueKind == JsonValueKind.String ? p.Value.GetString() : null;
            return null;
        }
    }
}
