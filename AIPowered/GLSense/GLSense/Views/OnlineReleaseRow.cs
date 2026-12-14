// OnlineReleaseRow.cs in GLSense\Views
using System.ComponentModel;

namespace GLSense
{
    /// <summary>
    /// One row in GLReloadSourcePicker's Online-mode release list. Built by
    /// OnlineReleaseClassifier from a server VersionInfo entry plus the local
    /// ReleaseHistory.json catalog - see
    /// docs/superpowers/specs/2026-09-18-online-reload-multiversion-design.md.
    /// </summary>
    public class OnlineReleaseRow : INotifyPropertyChanged
    {
        private bool _isChecked;

        public string Version { get; set; }
        public string ReleaseDate { get; set; }
        public string ReleaseDateDisplay => VersionDateText.Format(ReleaseDate);
        public bool Mandatory { get; set; }
        public string FolderName { get; set; }
        public string FileName { get; set; }
        public string Checksum { get; set; }

        public bool IsCurrentlyLoaded { get; set; }
        public bool IsAlreadyDownloaded { get; set; }

        /// <summary>Neither currently loaded, already catalogued locally, nor needing a newer installer -
        /// the only state a checkbox can be enabled/checked for.</summary>
        public bool IsSelectable => !IsCurrentlyLoaded && !IsAlreadyDownloaded && !NeedsNewerInstaller;

        /// <summary>The MSI date this release needs when it is later than the installed one (InstallerRequirement.Apply); null otherwise.</summary>
        public System.DateTime? RequiredInstaller { get; set; }
        public bool NeedsNewerInstaller => RequiredInstaller.HasValue;

        public string StatusText =>
            NeedsNewerInstaller ? "Needs installer of " + InstallerRequirement.Display(RequiredInstaller.Value) :
            IsCurrentlyLoaded ? "Currently loaded" :
            IsAlreadyDownloaded ? "Already downloaded" :
            "New";

        public bool IsChecked
        {
            get => _isChecked;
            set
            {
                if (_isChecked == value) return;
                _isChecked = value;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(IsChecked)));
            }
        }

        public event PropertyChangedEventHandler PropertyChanged;
    }
}
