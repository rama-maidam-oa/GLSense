// GLConfiguratorViewModel.cs in GLSense.Addin.Core
// Group H (Balance Configurator) - port of GLSense\ViewModels\GLConfiguratorViewModel.cs
// (FinalWorkingCode, ~3074 lines - the largest ViewModel in the migration). Backs
// GLBalanceConfigurator (ported alongside this file, Views\GLBalanceConfigurator.xaml(.cs)):
// all the field-enable/dependency logic, formula parse/build, and Excel refedit wiring for
// the "GLSense_GetBalance(...)" formula builder pane.
//
// Re-pointed vs. the original (no logic changes otherwise):
//   - GLSense.Base.NotifyBase: NOT ported. This project has no NotifyBase equivalent (see
//     Models\PeriodModels.cs header - NotifyBase drags in the old project's static
//     LogUtility for debug-mode property-change logging). GLConfiguratorViewModel
//     implements INotifyPropertyChanged directly here (it already did - the class
//     declaration was already "class GLConfiguratorViewModel : INotifyPropertyChanged" in
//     the original, so no change was needed there). The old file's THREE NESTED MODEL
//     CLASSES did derive from NotifyBase, handled as follows:
//       - ActivityModel (nested, DisplayName/ShortName parsed from ActivityType): dropped
//         entirely here in favor of the already-ported standalone Models.ActivityModel
//         (Models\PeriodModels.cs, added by Group E for DataRepository.GetActivities) -
//         identical DisplayName/ShortName parsing, just not re-derived from NotifyBase.
//         Activities collection items are only ever constructed once (by
//         DataRepository.GetActivities) and never mutated afterward by this ViewModel, so
//         dropping the old NotifyBase-driven property-change notification on ActivityType
//         is behaviorally inert.
//       - ActualFlagsModel / CurrencyTypeModel (nested, static hardcoded Name/ShortName
//         lists built in InitializeStaticCollections/UpdateCurrencyTypesForBalanceType):
//         kept nested here (Balance-Configurator-specific, not reused anywhere else), but
//         as plain POCOs with auto-properties instead of NotifyBase - these are always
//         constructed via object initializers and never mutated after construction
//         anywhere in this class, so change notification was never actually observed by
//         any binding; dropping it is behaviorally inert here too.
//   - GLSense.Bindings.FieldBinding -> GLSense.Addin.Core.Bindings.FieldBinding (ported
//     alongside this file - see that file's header for why it lives in a second,
//     GLConfiguratorViewModel-specific Bindings\ file rather than reusing
//     Bindings\ComboFieldBindings.cs).
//   - GLSense.Utilities.LogUtility.* (static) -> Infrastructure.ServiceLocator.Logger?.*.
//   - GLSense.Repositories.DataRepository -> GLSense.Addin.Core.Repositories.DataRepository
//     (already ported; GetBudgets/GetJournalSources/GetJournalCategories added to it
//     alongside this pass - see that file's header).
//   - GLSense.Models.* (GenericLedgerModel/SegmentModel/PeriodModel/CurrencyModel/
//     BudgetModel/EncumbranceModel/JournalSourceModel/JournalCategoryModel/LedgerRecord) ->
//     GLSense.Addin.Core.Models.* (all already ported; EncumbranceModel extended with a
//     notifying IsSelected property alongside this pass - multi-select Encumbrances combo
//     needs it, same as GenericLedgerModel.IsSelected already had).
//   - GLSense.Helpers.ExcelRangeHelper -> GLSense.Addin.Core.Helpers.ExcelRangeHelper
//     (already ported, identical signature).
//   - GLSense.Utilities.CommonFunctions -> GLSense.Addin.Core.Utilities.CommonFunctions
//     (already ported, identical signatures for FormulaParameters/FormulaValues).
//   - AppState/AppConstants/GlobalStateViewModel resolve without an explicit "using" here
//     because this namespace (GLSense.Addin.Core.ViewModels) nests directly under
//     GLSense.Addin.Core, where AppState/AppConstants live, and GlobalStateViewModel is in
//     this same namespace - same resolution already relied on by GLSubmittedJobsViewModel.
//   - AppState.Instance.ExcelApp (old, a plain Excel.Application field) does not exist on
//     this project's AppState - ExcelApp is instead set on this ViewModel from
//     GLBalanceConfigurator's constructor via ServiceLocator.ExcelApp, matching the fix
//     already applied by every other ported window/ViewModel that touches Excel COM
//     (GLSubmittedJobsViewModel, GLJobsMonitor.xaml.cs, etc). The ExcelApp property on this
//     class itself is unchanged (still a plain settable property - only the *caller* that
//     populates it changed).
//   - AppState.Instance.SelectedLedger is now GLSense.Addin.Core.Models.LedgerModel
//     (richer than the old monolith's LedgerModel but with the same LedgerId/LedgerName/
//     CoaId/PeriodSetName/CurrencyCode members this class reads) and
//     AppState.Instance.SelectedCube is GLSense.Addin.Core.Models.CubeRecord (same
//     CubeId member) - both already ported, no shape changes needed here.
// No functional/business-logic changes vs. the original.
using GLSense.Addin.Core.Bindings;
using GLSense.Addin.Core.Common;
using GLSense.Addin.Core.Helpers;
using GLSense.Addin.Core.Infrastructure;
using GLSense.Addin.Core.Models;
using GLSense.Addin.Core.Repositories;
using GLSense.Addin.Core.Utilities;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Threading;

namespace GLSense.Addin.Core.ViewModels
{
#nullable enable
    public class GLConfiguratorViewModel : INotifyPropertyChanged
    {
        [ComVisible(false)]
        public delegate bool RefMatch<in T>(T model, string refText);
        public static GlobalStateViewModel GlobalState => GlobalStateViewModel.Instance;

        private const string Budget = "Budget";
        private const string Encumbrance = "Encumbrance";
        private const string AE = "Actual+Encumbrance";

        // ===== Check Sign, Zeroes and Text Factor =====
        private bool _isSignChecked;
        public bool IsSignChecked
        {
            get => _isSignChecked;
            set
            {
                _isSignChecked = value;
                OnPropertyChanged(nameof(IsSignChecked));
                OnFieldChanged(nameof(IsSignChecked));
            }
        }
        private void ValidateDates()
        {
            if (StartDateSelected.HasValue && EndDateSelected.HasValue)
            {
                // If Start Date > End Date, clear End Date
                if (StartDateSelected.Value > EndDateSelected.Value)
                {
                    ShowWarningAction?.Invoke("Start Date cannot be greater than End Date. End Date has been cleared.");

                    // Clear End Date
                    EndDateSelected = null;
                    return;
                }
            }

            // If only End Date is set and Start Date is null, that's fine
            // If only Start Date is set and End Date is null, that's fine
            UpdateParameterSummary();
        }

        // Update StartDateSelected setter
        private DateTime? _startDateSelected;
        public DateTime? StartDateSelected
        {
            get => _startDateSelected;
            set
            {
                if (_startDateSelected != value)
                {
                    _startDateSelected = value;
                    OnPropertyChanged(nameof(StartDateSelected));

                    // Validate dates - this will clear EndDate if invalid
                    ValidateDates();

                    // Reflect selected date into StartDateField combo text (ISO format)
                    if (StartDateField != null)
                    {
                        if (_startDateSelected.HasValue)
                        {
                            var s = _startDateSelected.Value.ToString("yyyy-MM-dd");
                            StartDateField.ComboText = s;
                            StartDateField.ComboValue = s;
                        }
                        else
                        {
                            StartDateField.ComboText = null;
                            StartDateField.ComboValue = null;
                        }
                        StartDateField.RefreshEnableState();
                    }
                }
            }
        }

        // Update EndDateSelected setter
        private DateTime? _endDateSelected;
        public DateTime? EndDateSelected
        {
            get => _endDateSelected;
            set
            {
                if (_endDateSelected != value)
                {
                    _endDateSelected = value;
                    OnPropertyChanged(nameof(EndDateSelected));

                    // Validate dates - this will clear EndDate if invalid
                    ValidateDates();

                    if (EndDateField != null)
                    {
                        if (_endDateSelected.HasValue)
                        {
                            var s = _endDateSelected.Value.ToString("yyyy-MM-dd");
                            EndDateField.ComboText = s;
                            EndDateField.ComboValue = s;
                        }
                        else
                        {
                            EndDateField.ComboText = null;
                            EndDateField.ComboValue = null;
                        }
                        EndDateField.RefreshEnableState();
                    }
                }
            }
        }

        // Add a method to handle date changes from the UI
        public void OnDateChanged()
        {
            ValidateDates();
        }
        private void ProcessStartDate(FieldBinding field, string refText, string? rngValue)
        {
            // If reference provided, keep it. If the referenced cell contains a date value, normalize to ISO format.
            field.RefValue = refText;
            if (!string.IsNullOrWhiteSpace(rngValue))
            {
                if (DateTime.TryParse(rngValue, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime dt))
                {
                    var iso = dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                    field.ComboValue = iso;
                    field.ComboText = iso;
                    // Also set the Selected date so the DatePicker reflects the referenced cell
                    try { _dispatcher.InvokeAsync(() => StartDateSelected = dt); }
                    catch (Exception ex)
                    {
                        ServiceLocator.Logger?.LogWarn($"ProcessStartDate: failed to set StartDateSelected via dispatcher (non-fatal): {ex.Message}");
                    }
                }
                else
                {
                    field.ComboValue = rngValue;
                    field.ComboText = rngValue;
                }
            }
            else
            {
                field.ComboValue = null;
                field.ComboText = null;
                try { _dispatcher.InvokeAsync(() => StartDateSelected = null); }
                catch (Exception ex)
                {
                    ServiceLocator.Logger?.LogWarn($"ProcessStartDate: failed to clear StartDateSelected via dispatcher (non-fatal): {ex.Message}");
                }
            }
            field.RefreshEnableState();
        }

        private void ProcessEndDate(FieldBinding field, string refText, string? rngValue)
        {
            field.RefValue = refText;
            if (!string.IsNullOrWhiteSpace(rngValue))
            {
                if (DateTime.TryParse(rngValue, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime dt))
                {
                    var iso = dt.ToString("yyyy-MM-dd");
                    field.ComboValue = iso;
                    field.ComboText = iso;
                    // Also set the Selected date so the DatePicker reflects the referenced cell
                    try { _dispatcher.InvokeAsync(() => EndDateSelected = dt); }
                    catch (Exception ex)
                    {
                        ServiceLocator.Logger?.LogWarn($"ProcessEndDate: failed to set EndDateSelected via dispatcher (non-fatal): {ex.Message}");
                    }
                }
                else
                {
                    field.ComboValue = rngValue;
                    field.ComboText = rngValue;
                }
            }
            else
            {
                field.ComboValue = null;
                field.ComboText = null;
                try { _dispatcher.InvokeAsync(() => EndDateSelected = null); }
                catch (Exception ex)
                {
                    ServiceLocator.Logger?.LogWarn($"ProcessEndDate: failed to clear EndDateSelected via dispatcher (non-fatal): {ex.Message}");
                }
            }
            field.RefreshEnableState();
        }


        private bool _isZeroesChecked = true;
        public bool IsZeroesChecked
        {
            get => _isZeroesChecked;
            set
            {
                _isZeroesChecked = value;
                OnPropertyChanged(nameof(IsZeroesChecked));
            }
        }

        private string _factorText = string.Empty;
        public string FactorText
        {
            get => _factorText;
            set
            {
                _factorText = value;
                OnPropertyChanged(nameof(FactorText));
            }
        }

        private FlowDocument _parameterDisplayText = new();
        public FlowDocument ParameterDisplayText
        {
            get => _parameterDisplayText;
            set
            {
                _parameterDisplayText = value ?? new FlowDocument();
                OnPropertyChanged(nameof(ParameterDisplayText));
            }
        }

        // Collections (ItemsSource)
        public ObservableCollection<GenericLedgerModel> Ledgers { get; set; }
        public ObservableCollection<SegmentModel> ConfiguratorSegments { get; set; }
        public ObservableCollection<ActivityModel> Activities { get; set; }
        public ObservableCollection<BalanceTypeModel> BalanceTypes { get; set; }
        public ObservableCollection<CurrencyTypeModel> CurrencyTypes { get; set; }
        public ObservableCollection<PeriodModel> Periods { get; set; }
        public ObservableCollection<PeriodModel> EndPeriods { get; set; }
        public ObservableCollection<CurrencyModel> Currencies { get; set; }
        public ObservableCollection<ActualFlagsModel> ActualFlags { get; set; }
        public ObservableCollection<BudgetModel> Budgets { get; set; }
        public ObservableCollection<EncumbranceModel> Encumbrances { get; set; }
        public ObservableCollection<JournalSourceModel> JournalSources { get; set; }
        public ObservableCollection<JournalCategoryModel> JournalCategories { get; set; }

        public IEnumerable<EncumbranceModel> SelectedEncumbrances => Encumbrances.Where(e => e.IsSelected);
        public IEnumerable<GenericLedgerModel> SelectedLedgers => Ledgers.Where(l => l.IsSelected);

        // Row Bindings (one per line)
        public FieldBinding LedgerField { get; set; } = new FieldBinding();
        public FieldBinding ActivityField { get; set; } = new FieldBinding();
        public FieldBinding BalanceTypeField { get; set; } = new FieldBinding();
        public FieldBinding PeriodField { get; set; } = new FieldBinding();
        public FieldBinding EndPeriodField { get; set; } = new FieldBinding();
        public FieldBinding StartDateField { get; set; } = new FieldBinding();
        public FieldBinding EndDateField { get; set; } = new FieldBinding();
        public FieldBinding CurrencyField { get; set; } = new FieldBinding();
        public FieldBinding CurrencyTypeField { get; set; } = new FieldBinding();
        public FieldBinding ActualFlagField { get; set; } = new FieldBinding();
        public FieldBinding BudgetField { get; set; } = new FieldBinding();
        public FieldBinding EncumbranceField { get; set; } = new FieldBinding();
        public FieldBinding JournalSourceField { get; set; } = new FieldBinding();
        public FieldBinding JournalCategoryField { get; set; } = new FieldBinding();
        public FieldBinding AccountAssignmentField { get; set; } = new FieldBinding();

        // OISR-23074: journal line attribute filter - the conditions as text (values or cell references), or one
        // cell that holds the whole filter. The two exclude each other.
        private string _journalLineAttributeText = string.Empty;
        public string JournalLineAttributeText
        {
            get => _journalLineAttributeText;
            set
            {
                if (_journalLineAttributeText == (value ?? string.Empty)) return;
                _journalLineAttributeText = value ?? string.Empty;
                OnPropertyChanged(nameof(JournalLineAttributeText));
                OnPropertyChanged(nameof(IsJournalLineAttributeRefEnabled));
                UpdateParameterSummary();
            }
        }

        private string _journalLineAttributeRef = string.Empty;
        public string JournalLineAttributeRef
        {
            get => _journalLineAttributeRef;
            set
            {
                if (_journalLineAttributeRef == (value ?? string.Empty)) return;
                _journalLineAttributeRef = value ?? string.Empty;
                OnPropertyChanged(nameof(JournalLineAttributeRef));
                OnPropertyChanged(nameof(IsJournalLineAttributeTextEnabled));
                UpdateParameterSummary();
            }
        }

        public bool IsJournalLineAttributeTextEnabled => string.IsNullOrWhiteSpace(JournalLineAttributeRef);
        public bool IsJournalLineAttributeRefEnabled => string.IsNullOrWhiteSpace(JournalLineAttributeText);

        public void ClearJournalLineAttributes()
        {
            JournalLineAttributeText = string.Empty;
            JournalLineAttributeRef = string.Empty;
        }

        // Journal Parameters section (Journal Source/Category/Line Attributes), as in GLSense Online: closed for a new
        // balance, opened when the loaded formula uses any of the three.
        private bool _isJournalParametersExpanded;
        public bool IsJournalParametersExpanded
        {
            get => _isJournalParametersExpanded;
            set
            {
                if (_isJournalParametersExpanded == value) return;
                _isJournalParametersExpanded = value;
                OnPropertyChanged(nameof(IsJournalParametersExpanded));
            }
        }

        private bool HasJournalParameters()
        {
            static bool Has(object? v) => !string.IsNullOrWhiteSpace(v?.ToString());
            return Has(JournalSourceField.ComboValue) || Has(JournalSourceField.RefValue)
                || Has(JournalCategoryField.ComboValue) || Has(JournalCategoryField.RefValue)
                || Has(JournalLineAttributeText) || Has(JournalLineAttributeRef);
        }

        /// <summary>Attribute rows of the selected ledger (ATTRIBUTE1..20 by column name when the cube lists none).</summary>
        public List<JournalLineAttributeModel> GetJournalLineAttributes()
        {
            long cubeId = AppState.Instance.SelectedCube?.CubeId ?? 0;
            long ledgerId = _lastLoadedLedgerId ?? AppState.Instance.SelectedLedger?.LedgerId ?? 0;
            return new DataRepository().GetJournalLineAttributes(cubeId, ledgerId);
        }

        public ObservableCollection<SavedBalanceConfig> SavedConfigurations { get; set; } = new();

        private SavedBalanceConfig? _selectedSavedConfig;
        public SavedBalanceConfig? SelectedSavedConfig
        {
            get => _selectedSavedConfig;
            set
            {
                _selectedSavedConfig = value;
                OnPropertyChanged(nameof(SelectedSavedConfig));
                OnPropertyChanged(nameof(SavedConfigurationsHeaderText));
            }
        }

        /// <summary>
        /// Drives the "Saved Configurations" expander header - includes the loaded
        /// configuration's name so the user has a visible reminder that a saved
        /// configuration (not the active cell's formula/defaults) is what's currently
        /// loaded. Blank/cleared selection falls back to the plain section title.
        /// </summary>
        public string SavedConfigurationsHeaderText =>
            SelectedSavedConfig != null ? $"Saved Configurations: {SelectedSavedConfig.ConfigName}" : "Saved Configurations";

        // Set immediately before SaveNewConfigurationAsync/UpdateSelectedConfigurationAsync
        // assign SelectedSavedConfig themselves (as opposed to a genuine user click on the
        // combo box). Both causes raise the same PropertyChanged for SelectedSavedConfig, and
        // GLBalanceConfigurator.xaml.cs's Vm_PropertyChanged fire-and-forgets a full field
        // reload from the just-saved entry - which can wipe out freehand combo values
        // ProcessFieldAsync just captured (it sets ComboValue to null when a typed value
        // matches no list item). Consumed (read-and-reset) by the View via
        // ConsumeSuppressNextSelectionLoad() so the reload is skipped exactly once.
        private bool _suppressNextSelectionLoad;

        /// <summary>
        /// Returns whether the next SelectedSavedConfig PropertyChanged was caused by this
        /// ViewModel assigning it itself (Save/Update/ResetUIState) - Delete deliberately does
        /// NOT set this, so its own null-assignment falls through to the normal
        /// cell-formula-or-defaults reload like a manual combo clear. Resets the flag once
        /// read. Intended to be called once, at the top of Vm_PropertyChanged.
        /// </summary>
        public bool ConsumeSuppressNextSelectionLoad()
        {
            bool result = _suppressNextSelectionLoad;
            _suppressNextSelectionLoad = false;
            return result;
        }

        // Balance-Configurator-specific static-list models. Kept nested (not reused
        // anywhere else) but as plain POCOs rather than the old NotifyBase-derived
        // versions - see this file's header for why that's behaviorally inert here.
        // (ActivityModel itself is NOT nested here - see header - it uses the shared
        // Models.ActivityModel via the "using GLSense.Addin.Core.Models;" above.)
        //
        // BalanceTypeModel was a plain top-level POCO in the old monolith
        // (GLSense\Models\AllModels.cs, ~line 277 - just a Name property + ToString()),
        // not nested inside GLConfiguratorViewModel. It is not ported to Models\
        // PeriodModels.cs since - like ActualFlagsModel/CurrencyTypeModel below - nothing
        // outside this ViewModel's static hardcoded BalanceTypes list
        // (InitializeStaticCollections) constructs or reads one; nesting it here keeps
        // all three Balance-Configurator-only static-list models together.
        public class BalanceTypeModel
        {
            public string Name { get; set; } = string.Empty;

            public override string? ToString()
            {
                return Name;
            }
        }

        public class ActualFlagsModel
        {
            public string Name { get; set; } = string.Empty;
            public string ShortName { get; set; } = string.Empty;

            public override string? ToString()
            {
                return Name;
            }
        }

        public class CurrencyTypeModel
        {
            public string Name { get; set; } = string.Empty;
            public string ShortName { get; set; } = string.Empty;

            public override string? ToString()
            {
                return Name;
            }
        }

        private string _balanceType = string.Empty;
        public string BalanceType
        {
            get => _balanceType;
            set
            {
                if (_balanceType != value)
                {
                    _balanceType = value;
                    OnPropertyChanged(nameof(BalanceType));
                    OnPropertyChanged(nameof(IsEndPeriodsEnabled));
                }
            }
        }

        private PeriodModel _selectedPeriod = null!;
        public PeriodModel SelectedPeriod
        {
            get => _selectedPeriod;
            set
            {
                _selectedPeriod = value;
                OnPropertyChanged(nameof(SelectedPeriod));
                UpdateEndPeriods();
            }
        }
        private void UpdateEndPeriods()
        {
            EndPeriods.Clear();
            if (!IsBalanceTypeCtd() || SelectedPeriod == null || Periods == null)
                return;

            var nextPeriods = Periods.SkipWhile(p => p.PeriodName != SelectedPeriod.PeriodName).Skip(1);
            foreach (var p in nextPeriods)
            {
                EndPeriods.Add(p);
            }
        }

        private bool IsBalanceTypeCtd()
        {
            var balanceType = GetBalanceTypeText();
            return string.Equals(balanceType, "CTD", StringComparison.OrdinalIgnoreCase);
        }

        private string GetBalanceTypeText()
        {
            var field = BalanceTypeField;
            if (field == null)
                return string.Empty;

            var comboValue = field.ComboValue?.ToString() ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(comboValue))
                return comboValue.Trim();

            var refValue = field.RefValue ?? string.Empty;
            if (string.IsNullOrWhiteSpace(refValue))
                return string.Empty;

            if (ExcelRangeHelper.IsRealRange(refValue))
            {
                var resolvedValue = GetRangeValueSafe(refValue);
                if (!string.IsNullOrWhiteSpace(resolvedValue))
                    return resolvedValue!.Trim();
            }

            return refValue.Trim();
        }

        private bool _IsEndPeriodsEnabled = false;
        public bool IsEndPeriodsEnabled
        {
            get => _IsEndPeriodsEnabled;
            set
            {
                if (_IsEndPeriodsEnabled != value)
                {
                    _IsEndPeriodsEnabled = value;
                    OnPropertyChanged(nameof(IsEndPeriodsEnabled));
                    EndPeriodField.RefreshEnableState();
                }
            }
        }

        private bool _isBudgetEnabled = false;
        public bool IsBudgetEnabled
        {
            get => _isBudgetEnabled;
            set
            {
                if (_isBudgetEnabled != value)
                {
                    _isBudgetEnabled = value;
                    OnPropertyChanged(nameof(IsBudgetEnabled));
                    BudgetField.RefreshEnableState();
                }
            }
        }

        private bool _isEncumbranceEnabled = false;
        public bool IsEncumbranceEnabled
        {
            get => _isEncumbranceEnabled;
            set
            {
                if (_isEncumbranceEnabled != value)
                {
                    _isEncumbranceEnabled = value;
                    OnPropertyChanged(nameof(IsEncumbranceEnabled));
                    EncumbranceField.RefreshEnableState();
                }
            }
        }

        private bool _isLedgerEnabled = false;
        public bool IsLedgerEnabled
        {
            get => _isLedgerEnabled;
            set
            {
                if (_isLedgerEnabled != value)
                {
                    _isLedgerEnabled = value;
                    OnPropertyChanged(nameof(IsLedgerEnabled));
                    LedgerField.RefreshEnableState();
                }
            }
        }
        // Visibility properties to collapse/show rows based on balance type and field enable state
        public bool IsPeriodVisible => !IsBalanceTypeJEDVariant();
        public bool IsStartEndVisible => IsBalanceTypeJEDVariant();
        public bool IsEndPeriodVisible => IsBalanceTypeCtd();

        public bool IsBudgetVisible => (BudgetField != null && (BudgetField.IsComboEnabled || BudgetField.IsRefEnabled));
        public bool IsEncumbranceVisible => (EncumbranceField != null && (EncumbranceField.IsComboEnabled || EncumbranceField.IsRefEnabled));
        public bool IsJournalSourceVisible => (JournalSourceField != null && (JournalSourceField.IsComboEnabled || JournalSourceField.IsRefEnabled));
        public bool IsJournalCategoryVisible => (JournalCategoryField != null && (JournalCategoryField.IsComboEnabled || JournalCategoryField.IsRefEnabled));
        // OISR-23225: the filter is journal-based like Source/Category (the server rejects it for Begin/End Balance).
        public bool IsJournalLineAttributesVisible => IsJournalValidationSatisfied();

        // Evaluate the same logic as JournalValidationConverter so ViewModel can
        // decide whether journal comboboxes should be enabled/visible.
        public bool IsJournalValidationSatisfied()
        {
            try
            {
                // Budget rows have no journal source/category of their own - Journal
                // Source and Category only ever apply to actual (non-budget) balances,
                // so disable them outright whenever Actual Flag is Budget, regardless of
                // Activity/BalanceType/CurrencyType. GetFieldValue (not a raw ComboValue
                // read) so this also respects Actual Flag being set via cell reference.
                // Ported from FinalWorkingCode's identical GLConfiguratorViewModel.cs.
                var actualFlag = GetFieldValue(ActualFlagField);
                if (!string.IsNullOrEmpty(actualFlag) &&
                    (actualFlag.Equals(Budget, StringComparison.OrdinalIgnoreCase) || actualFlag.Equals("B", StringComparison.OrdinalIgnoreCase)))
                {
                    return false;
                }

                var activity = GetFieldValue(ActivityField);
                var balanceType = GetFieldValue(BalanceTypeField);
                var currencyType = GetFieldValue(CurrencyTypeField);

                // Base enable is whether the field is allowed by its own enable state
                // (e.g., ActualFlag / BalanceType). Here we assume callers check
                // the FieldBinding.IsComboEnabled as well; this method focuses on
                // the content validation rules (activity/balanceType/currencyType).

                var validActivities = new[] { "Debit", "DR", "Credit", "CR", "Net" };
                bool isValidActivity = !string.IsNullOrEmpty(activity) && validActivities.Any(v => v.Equals(activity, StringComparison.OrdinalIgnoreCase));

                var validBalanceTypes = new[] {"PTD", "YTD", "CTD", "JED", "JEDP", "JEDU" };
                bool isValidBalanceType = !string.IsNullOrEmpty(balanceType) && validBalanceTypes.Any(v => v.Equals(balanceType, StringComparison.OrdinalIgnoreCase));

                var validCurrencyTypes = new[] { "E", "ENTERED", "TOTAL" };
                bool isValidCurrencyType = !string.IsNullOrEmpty(currencyType) && validCurrencyTypes.Any(v => v.Equals(currencyType, StringComparison.OrdinalIgnoreCase));

                return isValidActivity && isValidBalanceType && isValidCurrencyType;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "GLConfiguratorViewModel.IsJournalValidationSatisfied");
                return false;
            }
        }

        private bool IsBalanceTypeJEDVariant()
        {
            var bt = GetBalanceTypeText();
            return string.Equals(bt, "JED", StringComparison.OrdinalIgnoreCase)
                || string.Equals(bt, "JEDP", StringComparison.OrdinalIgnoreCase)
                || string.Equals(bt, "JEDU", StringComparison.OrdinalIgnoreCase);
        }
        private readonly Dispatcher _dispatcher;

        // Regression fix: the ledger context this Configurator instance is actually working
        // with - captured from LoadConfiguratorAsync's own "ledger" parameter, which is also
        // exactly what LoadDataAsync(ledger) uses to load Currencies (repo.GetCurrencies(cubeId,
        // ledger.LedgerId) - see LoadDataAsync). ApplyDefaultSelections used to instead read
        // AppState.Instance.SelectedLedger.CurrencyCode when defaulting CurrencyField - a
        // DIFFERENT, globally-tracked "currently active ledger" reference that is not
        // guaranteed to be the same ledger this Currencies list was scoped to (e.g. the
        // ribbon's selected ledger can differ from the ledger a specific formula/cell is
        // actually tied to). Whenever they diverged, Currencies.FirstOrDefault(c =>
        // c.CurrencyCode == AppState.Instance.SelectedLedger.CurrencyCode) silently matched
        // nothing, leaving Currency field blank instead of defaulting - reported as "the
        // login/ledger default currency doesn't get selected when Balance Configurator
        // opens". Storing the exact ledger LoadDataAsync used and reading ITS CurrencyCode
        // in ApplyDefaultSelections guarantees the lookup is against the same ledger the
        // Currencies collection was actually populated for.
        private LedgerRecord? _activeLedger;

        // Cube/LedgerId last successfully passed through LoadDataAsync (which includes a
        // real network round-trip via CommonFunctions.FillResponsibilitiesAsync). Lets
        // LoadConfiguratorAsync skip that round-trip - and the visible "fields go blank,
        // then repopulate" gap while it's in flight - whenever it's asked to reload the
        // same ledger it already has in memory this session, whether that's a defaults
        // reset (landed on a plain cell with no balance formula) or a formula reload
        // referencing that same ledger again. Both fields must match (not just LedgerId)
        // since ledger IDs are queried per-cube elsewhere in this codebase and are not
        // guaranteed unique across cubes. Left null/stale is safe: a mismatch just means
        // the normal full reload path runs. Ported from FinalWorkingCode's identical fix.
        private long? _lastLoadedCubeId;
        private long? _lastLoadedLedgerId;

        // Field-change coalescing helpers
        private readonly object _fieldChangeLock = new object();
        private bool _fieldChangeScheduled = false;
        private readonly HashSet<string> _pendingFieldNames = new HashSet<string>(StringComparer.Ordinal);
        // Guard to prevent re-entrant UpdateParameterSummary calls
        private bool _isUpdatingParameterSummary = false;

        // Raw, unfiltered ledger-sourced Activity data (see LoadDataAsync). The public
        // Activities collection is a conditionally-filtered view over this master list -
        // see UpdateActivitiesForConditions(). Ported from FinalWorkingCode's identical
        // GLConfiguratorViewModel.cs (cross-field conditional LOV feature).
        private ObservableCollection<ActivityModel> _allActivities = new ObservableCollection<ActivityModel>();

        // Actions for window overlay controls
        public Action<string>? ShowWarningAction { get; set; }
        public Action<string>? ShowInfoAction { get; set; }
        public Func<string, Func<Task>, Task>? ShowBusyAction { get; set; }
        public Func<Task>? HideBusyAsyncAction { get; set; }
        public GLConfiguratorViewModel(Dispatcher dispatcher)
        {
            ServiceLocator.Logger?.LogDebug("GLConfiguratorViewModel: constructing new instance.");
            _dispatcher = dispatcher;

            // Initialize collections to avoid null refs
            ConfiguratorSegments = new ObservableCollection<SegmentModel>();
            Ledgers = new ObservableCollection<GenericLedgerModel>();
            Activities = new ObservableCollection<ActivityModel>();
            BalanceTypes = new ObservableCollection<BalanceTypeModel>();
            CurrencyTypes = new ObservableCollection<CurrencyTypeModel>();
            Periods = new ObservableCollection<PeriodModel>();
            EndPeriods = new ObservableCollection<PeriodModel>();
            Currencies = new ObservableCollection<CurrencyModel>();
            Budgets = new ObservableCollection<BudgetModel>();
            Encumbrances = new ObservableCollection<EncumbranceModel>();
            JournalSources = new ObservableCollection<JournalSourceModel>();
            JournalCategories = new ObservableCollection<JournalCategoryModel>();
            ActualFlags = new ObservableCollection<ActualFlagsModel>();

            LedgerField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.Ledger };
            ActivityField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.Activity };
            BalanceTypeField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.BalanceType };
            PeriodField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.Period };
            EndPeriodField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.EndPeriod };
            StartDateField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.StartDate };
            EndDateField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.EndDate };
            CurrencyField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.Currency };
            CurrencyTypeField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.CurrencyType };
            ActualFlagField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.ActualFlag };
            BudgetField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.Budgets };
            EncumbranceField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.Encumbrances };
            JournalSourceField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.JournalSources };
            JournalCategoryField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.JournalCategories };
            AccountAssignmentField = new FieldBinding { OwnerViewModel = this, Type = FieldBinding.FieldType.AccountAssignments };

            LedgerField.PropertyChanged += OnFieldChanged;
            ActivityField.PropertyChanged += OnFieldChanged;
            BalanceTypeField.PropertyChanged += OnFieldChanged;
            PeriodField.PropertyChanged += OnFieldChanged;
            EndPeriodField.PropertyChanged += OnFieldChanged;
            StartDateField.PropertyChanged += OnFieldChanged;
            EndDateField.PropertyChanged += OnFieldChanged;
            CurrencyField.PropertyChanged += OnFieldChanged;
            CurrencyTypeField.PropertyChanged += OnFieldChanged;
            ActualFlagField.PropertyChanged += OnFieldChanged;
            BudgetField.PropertyChanged += OnFieldChanged;
            EncumbranceField.PropertyChanged += OnFieldChanged;
            JournalSourceField.PropertyChanged += OnFieldChanged;
            JournalCategoryField.PropertyChanged += OnFieldChanged;
            AccountAssignmentField.PropertyChanged += OnFieldChanged;
        }

        private void OnFieldChanged(string propertyName)
        {
            OnFieldChanged(this, new PropertyChangedEventArgs(propertyName));
        }

        private void OnFieldChanged(object sender, PropertyChangedEventArgs e)
        {
            // Coalesce rapid property-change events into a single update to avoid
            // repeated UpdateParameterSummary calls which can cause re-entrancy
            // and StackOverflow. We collect property names and schedule a single
            // dispatcher callback at Background priority.
            try
            {
                var propName = e?.PropertyName ?? string.Empty;
                lock (_fieldChangeLock)
                {
                    if (!string.IsNullOrEmpty(propName))
                        _pendingFieldNames.Add(propName);

                    if (_fieldChangeScheduled)
                        return;

                    _fieldChangeScheduled = true;
                    _dispatcher.BeginInvoke(new Action(ProcessPendingFieldChanges), DispatcherPriority.Background);
                }
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"OnFieldChanged scheduling failed (non-fatal): {ex.Message}");
            }
        }

        private void ProcessPendingFieldChanges()
        {
            try
            {
                // Clear the pending set and mark scheduling flag reset.
                // We previously captured the pending names into a local
                // variable for possible per-field handling, but currently
                // we only need to clear the set and proceed with a single
                // summary update — so avoid allocating an unused list.
                lock (_fieldChangeLock)
                {
                    _pendingFieldNames.Clear();
                    _fieldChangeScheduled = false;
                }

                // Perform a single update for all pending changes
                UpdateParameterSummary();

                // Notify visibility properties so bound UI elements can collapse/show rows
                OnPropertyChanged(nameof(IsPeriodVisible));
                OnPropertyChanged(nameof(IsStartEndVisible));
                OnPropertyChanged(nameof(IsEndPeriodVisible));
                OnPropertyChanged(nameof(IsBudgetVisible));
                OnPropertyChanged(nameof(IsEncumbranceVisible));
                OnPropertyChanged(nameof(IsJournalSourceVisible));
                OnPropertyChanged(nameof(IsJournalCategoryVisible));
                OnPropertyChanged(nameof(IsJournalLineAttributesVisible));

                // Refresh enable state for fields that may depend on other fields
                try
                {
                    PeriodField?.RefreshEnableState();
                    StartDateField?.RefreshEnableState();
                    EndDateField?.RefreshEnableState();
                    EndPeriodField?.RefreshEnableState();
                    BudgetField?.RefreshEnableState();
                    EncumbranceField?.RefreshEnableState();
                    JournalSourceField?.RefreshEnableState();
                    JournalCategoryField?.RefreshEnableState();
                }
                catch (Exception ex)
                {
                    ServiceLocator.Logger?.LogWarn($"GLConfiguratorViewModel: failed to refresh field enable states (non-fatal): {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"ProcessPendingFieldChanges failed (non-fatal): {ex.Message}");
            }
        }
        // Single source of truth for "has this exact cube/ledger already been loaded
        // (via LoadDataAsync) by this ViewModel instance this session" - used both by
        // LoadConfiguratorAsync itself and by GLBalanceConfigurator.ReLoadConfigurator
        // to decide, BEFORE calling in, whether the reload actually needs a busy overlay
        // (showing one for a reload that turns out to be fully in-memory/instant just
        // flashes on/off, since the overlay's own show/hide animation has a nonzero
        // minimum visible duration regardless of how fast the underlying work is).
        // Ported from FinalWorkingCode's identical fix.
        public bool NeedsFullReload(long? cubeId, long ledgerId)
        {
            return !(_lastLoadedCubeId.HasValue && _lastLoadedCubeId.Value == cubeId
                && _lastLoadedLedgerId.HasValue && _lastLoadedLedgerId.Value == ledgerId);
        }

        public async Task LoadConfiguratorAsync(bool ZeroesChecked, LedgerRecord ledger, List<string>? FuncArgs = null, List<string>? FuncValues = null)
        {
            ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.LoadConfiguratorAsync: started. LedgerId={ledger?.LedgerId}, CoaId={ledger?.Coaid}, ZeroesChecked={ZeroesChecked}, FuncArgsCount={FuncArgs?.Count.ToString() ?? "null"}, FuncValuesCount={FuncValues?.Count.ToString() ?? "null"}");

            if (ledger == null)
            {
                ServiceLocator.Logger?.LogWarn("GLConfiguratorViewModel.LoadConfiguratorAsync: ledger is null, aborting configurator load.");
                return;
            }

            // Capture the exact ledger context LoadDataAsync below will scope Currencies
            // (and everything else) to - see _activeLedger's own comment for why
            // ApplyDefaultSelections must read CurrencyCode from this, not from
            // AppState.Instance.SelectedLedger.
            _activeLedger = ledger;

            long? currentCubeId = AppState.Instance.SelectedCube?.CubeId;
            bool ledgerAlreadyLoaded = !NeedsFullReload(currentCubeId, ledger.LedgerId);

            await ResetWindowAsync();

            if (ledgerAlreadyLoaded)
            {
                // Same cube/ledger this ViewModel already has loaded this session -
                // Ledgers/Periods/Activities/etc. are already populated, so skip
                // LoadDataAsync's network round-trip (FillResponsibilitiesAsync)
                // entirely, regardless of whether this is a defaults reset (plain cell,
                // no formula) or a formula reload referencing this same ledger again
                // (e.g. clicking between several formula cells that all use it). This is
                // separate from EnsureFormulaLedgersLoadedAsync's own SQLite-existence
                // check (GLBalanceConfigurator.xaml.cs) - that one still runs first and
                // still fetches a ledger this ViewModel has never seen before; this only
                // avoids re-fetching the SAME ledger a second time a moment later.
                // Deliberately does NOT skip based on SQLite existence alone (row count >
                // 0) - that is what caused the GOV Calendar bug on FinalWorkingCode
                // (periods present but stale after the source system's fiscal calendar
                // grew) - "loaded earlier THIS session" is safe because periods don't
                // grow again within one open Excel session, but a fresh pane/session, or
                // switching to a different ledger and back, still forces a real refresh.
                ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.LoadConfiguratorAsync: cube {currentCubeId}/ledger {ledger.LedgerId} already loaded this session - skipping LoadDataAsync.");
            }
            else
            {
                await LoadDataAsync(ledger);
                _lastLoadedCubeId = currentCubeId;
                _lastLoadedLedgerId = ledger.LedgerId;
            }

            await UpdateUIAsync();

            if (FuncArgs == null && FuncValues == null)
            {
                ServiceLocator.Logger?.LogDebug("GLConfiguratorViewModel.LoadConfiguratorAsync: no formula params supplied - applying default selections (new formula path).");
                // Root cause of the reopen bug: ApplyDefaultSelections synchronously sets
                // GenericLedgerModel.IsSelected, which fires PropertyChanged ->
                // Ledger_PropertyChanged -> UpdateParameterSummary() -> SetValue on a
                // DependencyObject. On a fresh open this happened to run on the UI
                // thread by luck, but on reopen the preceding awaits (LoadDataAsync's
                // parallel repo fetch, etc.) can resume on a ThreadPool thread - same
                // "no reliable DispatcherSynchronizationContext" root cause documented
                // in section 2.4 - so the SetValue call throws
                // InvalidOperationException ("calling thread cannot access this
                // object"). That exception was being swallowed by
                // ApplyDefaultSelections' own try/catch (logged only, no toast), which
                // is why it looked like "nothing happened" instead of a visible error,
                // and why every field after the ledger selection in that method
                // (Activity/BalanceType/Currency/etc.) was left unpopulated - the
                // exception aborted the method partway through. Wrapping the whole call
                // in _dispatcher.InvokeAsync guarantees it (and everything it
                // synchronously triggers) runs on the UI thread, matching the pattern
                // used everywhere else in this class.
                await _dispatcher.InvokeAsync(() => ApplyDefaultSelections());
            }
            else if (FuncArgs != null && FuncValues != null)
            {
                ServiceLocator.Logger?.LogDebug("GLConfiguratorViewModel.LoadConfiguratorAsync: formula params supplied - re-hydrating fields from existing formula (edit path).");
                await ApplyFormulaParamsAsync(ZeroesChecked, FuncArgs, FuncValues);
            }

            // Same reasoning as the ApplyDefaultSelections wrap above: RefreshAllFields raises
            // OnPropertyChanged for each field's IsRefEnabled/IsComboEnabled, which WPF's
            // binding engine pushes synchronously into the bound (DependencyObject) controls'
            // IsEnabled - unsafe to call without marshaling for the same reason (confirmed via
            // the FinalWorkingCode port of this same reload pipeline).
            await _dispatcher.InvokeAsync(() => RefreshAllFields());
            ServiceLocator.Logger?.LogDebug("GLConfiguratorViewModel.LoadConfiguratorAsync: completed.");
        }

        private async Task UpdateUIAsync()
        {
            ServiceLocator.Logger?.LogDebug("GLConfiguratorViewModel.UpdateUIAsync: resetting UI state and re-initializing static collections (BalanceTypes/CurrencyTypes/ActualFlags).");
            await _dispatcher.InvokeAsync(() =>
            {
                ResetUIState();
                InitializeStaticCollections();

                // Populates the filtered Activities view from the freshly-loaded
                // _allActivities master list and notifies (replaces the previous plain
                // OnPropertyChanged - Activities is no longer assigned directly).
                UpdateActivitiesForConditions();
                OnPropertyChanged(nameof(Periods));
                OnPropertyChanged(nameof(Currencies));
                OnPropertyChanged(nameof(Budgets));
                OnPropertyChanged(nameof(JournalSources));
                OnPropertyChanged(nameof(JournalCategories));
            });
        }

        private void ResetUIState()
        {
            IsSignChecked = false;
            IsZeroesChecked = true;
            FactorText = "1";

            // The combo starts blank on every launch. Suppressed the same way Save/Update
            // suppress their own self-triggered reload (see _suppressNextSelectionLoad) -
            // the fields are populated separately, right after this, by
            // ApplyDefaultSelections()/ApplyFormulaParamsAsync, so this assignment must not
            // itself trigger another reload on top of that.
            _suppressNextSelectionLoad = true;
            SelectedSavedConfig = null;
        }

        private async Task LoadDataAsync(LedgerRecord ledger)
        {
            ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.LoadDataAsync: entry. LedgerId={ledger?.LedgerId}, Coaid={ledger?.Coaid}");
            if (ledger == null)
            {
                ServiceLocator.Logger?.LogWarn("GLConfiguratorViewModel.LoadDataAsync: ledger is null, aborting data load.");
                return;
            }
            var repo = new DataRepository();
            var appState = AppState.Instance;

            if (appState.SelectedCube == null)
            {
                ServiceLocator.Logger?.LogWarn("GLConfiguratorViewModel.LoadDataAsync: AppState.Instance.SelectedCube is null, aborting data load.");
                return;
            }

            // Capture the ledger/cube identifiers into value-type locals before spinning up the
            // Task.Run lambdas below: these are simple long values, so the lambdas no longer need
            // to dereference "ledger" or "appState.SelectedCube" (reference types) from within the
            // closures, which keeps nullable flow analysis (and any concurrent access) unambiguous.
            long cubeId = appState.SelectedCube.CubeId;
            long ledgerId = ledger.LedgerId;
            long coaid = ledger.Coaid;

            try
            {
                var workbookForRead = ExcelApp?.ActiveWorkbook;
                if (workbookForRead != null && BalanceConfigXmlStore.TryRead(workbookForRead, cubeId, out var savedConfigs))
                {
                    await _dispatcher.InvokeAsync(() =>
                    {
                        SavedConfigurations.Clear();
                        foreach (var saved in savedConfigs)
                            SavedConfigurations.Add(saved);
                    });
                }
                else
                {
                    await _dispatcher.InvokeAsync(() => SavedConfigurations.Clear());
                }
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "GLConfiguratorViewModel.LoadDataAsync: failed to load saved configurations (non-fatal)");
            }

            // Force a fresh pull of ledger setup data (Periods, Activity, Currencies, etc.)
            // from the source system every time the configurator loads for a ledger, instead
            // of relying on whatever was cached the first time this ledger was ever opened.
            // Some ledgers use custom fiscal calendars that get extended with new future
            // periods over time (e.g. a "GOV Calendar" period set growing past its original
            // last period); without this refresh, PERIODS (and the other tables below) stayed
            // frozen at whatever was cached on first load, so the Start/End Date pickers in
            // GLBalanceConfigurator silently capped out at stale data even though the source
            // system had newer periods available.
            // LedgerDataRepository.InsertLedgerDataAsync (called at the end of this pipeline)
            // already does a proper DELETE-then-INSERT per cubeId/ledgerId/table (see its
            // ClearExistingData step), so it's safe to invoke on every load, not just the first.
            // Failures here (e.g. offline, API error) are logged and swallowed so the
            // configurator still falls back to whatever is already cached instead of blocking.
            // Ported from FinalWorkingCode's identical fix.
            try
            {
                using var refreshCts = new CancellationHelper();
                await CommonFunctions.FillResponsibilitiesAsync(ledgerId, cubeId, refreshCts.GetToken());
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, $"GLConfiguratorViewModel.LoadDataAsync: failed to refresh ledger setup data from source for CubeId={cubeId}, LedgerId={ledgerId}; falling back to cached data.");
            }

            ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.LoadDataAsync: starting parallel repo fetch. CubeId={cubeId}, LedgerId={ledgerId}, CoaId={coaid}");

            var tasks = new Task<object>[]
            {
                Task.Run(() => (object)repo.GetSegments(cubeId, ledgerId)),
                Task.Run(() => (object)repo.GetConfiguratorLedgers(cubeId, coaid, false)),
                Task.Run(() => (object)repo.GetActivities(cubeId, ledgerId)),
                Task.Run(() => (object)repo.GetPeriods(cubeId, ledgerId)),
                Task.Run(() => (object)repo.GetCurrencies(cubeId, ledgerId)),
                Task.Run(() => (object)repo.GetBudgets(cubeId, ledgerId)),
                Task.Run(() => (object)repo.GetEncumbrances(cubeId, ledgerId)),
                Task.Run(() => (object)repo.GetJournalSources(cubeId, ledgerId)),
                Task.Run(() => (object)repo.GetJournalCategories(cubeId, ledgerId))
            };

            var results = await Task.WhenAll(tasks);

            ServiceLocator.Logger?.LogDebug("GLConfiguratorViewModel.LoadDataAsync: parallel repo fetch completed, populating collections.");

            // Marshal back onto the UI/Dispatcher thread before touching any of the
            // ObservableCollection-backed properties below. Unlike FinalWorkingCode (which
            // hosts this control via ElementHost, reliably installing a
            // DispatcherSynchronizationContext on the Excel STA thread), AIPowered's WPF host
            // reparents the HWND directly without pumping the Dispatcher via
            // Application.Run()/Dispatcher.Run(), so a captured SynchronizationContext is not
            // guaranteed here - "await Task.WhenAll(tasks)" above could otherwise resume this
            // continuation on an arbitrary ThreadPool thread. That is exactly what caused
            // PopulateDynamicCollections(Ledgers, ...)/(Encumbrances, ...) to throw
            // "System.NotSupportedException: This type of CollectionView does not support
            // changes to its SourceCollection from a thread different from the Dispatcher
            // thread" when reopening the Balance Configurator (GLBalanceConfigurator.
            // ReLoadConfigurator). Wrapping in _dispatcher.InvokeAsync matches the pattern
            // already used everywhere else in this class.
            await _dispatcher.InvokeAsync(() =>
            {
                ConfiguratorSegments = results[0] as ObservableCollection<SegmentModel> ?? new ObservableCollection<SegmentModel>();
                var ledgersData = results[1] as ObservableCollection<GenericLedgerModel> ?? new ObservableCollection<GenericLedgerModel>();
                PopulateDynamicCollections(Ledgers, ledgersData, l => l.PropertyChanged += Ledger_PropertyChanged);
                // Stored into the master list, not directly into the publicly-bound Activities
                // collection - Activities is a conditionally-filtered view rebuilt by
                // UpdateActivitiesForConditions() (called from UpdateUIAsync below), which
                // hides Begin/End Balance while Balance Type is a JED variant.
                _allActivities = results[2] as ObservableCollection<ActivityModel> ?? new ObservableCollection<ActivityModel>();
                Periods = results[3] as ObservableCollection<PeriodModel> ?? new ObservableCollection<PeriodModel>();
                Currencies = results[4] as ObservableCollection<CurrencyModel> ?? new ObservableCollection<CurrencyModel>();
                Budgets = results[5] as ObservableCollection<BudgetModel> ?? new ObservableCollection<BudgetModel>();

                var encumbrancesData = results[6] as ObservableCollection<EncumbranceModel> ?? new ObservableCollection<EncumbranceModel>();
                PopulateDynamicCollections(Encumbrances, encumbrancesData, e => e.PropertyChanged += Encumbrance_PropertyChanged);
                // Enable ledger combo/ref if ledgers exist
                try
                {
                    IsLedgerEnabled = Ledgers != null && Ledgers.Any();
                    LedgerField.RefreshEnableState();
                }
                catch (Exception ex)
                {
                    ServiceLocator.Logger?.LogWarn($"GLConfiguratorViewModel: failed to refresh ledger field enable state (non-fatal): {ex.Message}");
                }
                JournalSources = results[7] as ObservableCollection<JournalSourceModel> ?? new ObservableCollection<JournalSourceModel>();
                JournalCategories = results[8] as ObservableCollection<JournalCategoryModel> ?? new ObservableCollection<JournalCategoryModel>();

                ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.LoadDataAsync: counts - Segments={ConfiguratorSegments?.Count ?? 0}, Ledgers={Ledgers?.Count ?? 0}, Activities={Activities?.Count ?? 0}, Periods={Periods?.Count ?? 0}, Currencies={Currencies?.Count ?? 0}, Budgets={Budgets?.Count ?? 0}, Encumbrances={Encumbrances?.Count ?? 0}, JournalSources={JournalSources?.Count ?? 0}, JournalCategories={JournalCategories?.Count ?? 0}");
            });
        }

        private static void PopulateDynamicCollections<T>(ObservableCollection<T> collection, IEnumerable<T> data, Action<T> onAdd)
        {
            collection ??= new ObservableCollection<T>();
            collection.Clear();

            foreach (var item in data)
            {
                collection.Add(item);
                onAdd(item);
            }
        }

        private void ApplyDefaultSelections()
        {
            ServiceLocator.Logger?.LogDebug("GLConfiguratorViewModel.ApplyDefaultSelections: applying default field selections (Activity=NET, BalanceType=PTD, CurrencyType=Total, ActualFlag=Actual).");
            try
            {
                ApplyDefaultLedgerSelection();
                ActivityField.ComboValue = Activities.FirstOrDefault(a => a.DisplayName == "NET");
                BalanceTypeField.ComboValue = BalanceTypes.FirstOrDefault(b => b.Name == "PTD");
                CurrencyField.ComboValue = Currencies.FirstOrDefault(c => c.CurrencyCode == _activeLedger?.CurrencyCode);
                CurrencyTypeField.ComboValue = CurrencyTypes.FirstOrDefault(c => c.Name == "Total");
                ActualFlagField.ComboValue = ActualFlags.FirstOrDefault(a => a.Name == "Actual");
                IsSignChecked = false;
                IsZeroesChecked = true;
                FactorText = "1";
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "ApplyDefaultSelections failed - default field values may be incomplete.");
                // This used to fail completely silently to the user (log-only) - the
                // exact symptom reported: fields simply didn't populate on reopen, with
                // no visible indication anything went wrong. Surface it via the same
                // toast mechanism used elsewhere in this class.
                ShowWarningAction?.Invoke("Some default values could not be applied automatically. Please check/select the fields manually.");
            }
        }

        private void RefreshAllFields()
        {
            ServiceLocator.Logger?.LogDebug("GLConfiguratorViewModel.RefreshAllFields: refreshing enable state for all row bindings.");
            var fields = new[]
            {
                LedgerField, ActivityField, BalanceTypeField, EndPeriodField,
                CurrencyField, CurrencyTypeField, ActualFlagField, BudgetField, EncumbranceField,
                StartDateField, EndDateField
            };

            foreach (var field in fields)
            {
                try { field.RefreshEnableState(); }
                catch (Exception ex) { ServiceLocator.Logger?.LogException(ex); }
            }
        }

        private void InitializeStaticCollections()
        {
            BalanceTypes = new ObservableCollection<BalanceTypeModel>
            {
                new BalanceTypeModel { Name = "PTD" },
                new BalanceTypeModel { Name = "YTD" },
                new BalanceTypeModel { Name = "QTD" },
                new BalanceTypeModel { Name = "PJTD" },
                new BalanceTypeModel { Name = "CTD" },
                new BalanceTypeModel { Name = "JED" },
                new BalanceTypeModel { Name = "JEDP" },
                new BalanceTypeModel { Name = "JEDU" }
            };
            OnPropertyChanged(nameof(BalanceTypes));

            CurrencyTypes = new ObservableCollection<CurrencyTypeModel>
            {
                new CurrencyTypeModel { Name = "Total", ShortName = "Total" },
                new CurrencyTypeModel { Name = "Entered", ShortName = "E" },
                new CurrencyTypeModel { Name = "Translated", ShortName = "T" },
                new CurrencyTypeModel { Name = "Converted", ShortName = "C" }
            };
            OnPropertyChanged(nameof(CurrencyTypes));

            ActualFlags = new ObservableCollection<ActualFlagsModel>
            {
                new ActualFlagsModel { Name = "Actual", ShortName = "A" },
                new ActualFlagsModel { Name = Budget, ShortName = "B" },
                new ActualFlagsModel { Name = Encumbrance, ShortName = "E" },
                new ActualFlagsModel { Name = AE, ShortName = "A+E" }
            };
            OnPropertyChanged(nameof(ActualFlags));
        }

        private async Task ResetWindowAsync()
        {
            ServiceLocator.Logger?.LogDebug("GLConfiguratorViewModel.ResetWindowAsync: resetting all fields to blank state.");
            await _dispatcher.InvokeAsync(() =>
            {
                try
                {
                    IsSignChecked = false;
                    FactorText = "1";
                    SelectedPeriod = null!;

                    LedgerField.ComboText = string.Empty;

                    if (Ledgers != null && Ledgers.Any())
                    {
                        foreach (var led in Ledgers)
                        {
                            led.IsSelected = false;
                        }
                    }
                    LedgerField.ComboValue = null;
                    LedgerField.RefValue = null;

                    ActivityField.ComboText = string.Empty;
                    ActivityField.ComboValue = null;
                    ActivityField.RefValue = null;

                    PeriodField.ComboText = string.Empty;
                    PeriodField.ComboValue = null;
                    PeriodField.RefValue = null;

                    EndPeriodField.ComboText = string.Empty;
                    EndPeriodField.ComboValue = null;
                    EndPeriodField.RefValue = null;

                    StartDateField.ComboText = string.Empty;
                    StartDateField.ComboValue = null;
                    StartDateField.RefValue = null;
                    StartDateSelected = null;

                    EndDateField.ComboText = string.Empty;
                    EndDateField.ComboValue = null;
                    EndDateField.RefValue = null;
                    EndDateSelected = null;

                    BalanceTypeField.ComboText = string.Empty;
                    BalanceTypeField.ComboValue = null;
                    BalanceTypeField.RefValue = null;

                    CurrencyField.ComboText = string.Empty;
                    CurrencyField.ComboValue = null;
                    CurrencyField.RefValue = null;

                    CurrencyTypeField.ComboText = string.Empty;
                    CurrencyTypeField.ComboValue = null;
                    CurrencyTypeField.RefValue = null;

                    ActualFlagField.ComboText = string.Empty;
                    ActualFlagField.ComboValue = null;
                    ActualFlagField.RefValue = null;

                    BudgetField.ComboText = string.Empty;
                    BudgetField.ComboValue = null;
                    BudgetField.RefValue = null;

                    if (Encumbrances != null && Encumbrances.Any())
                    {
                        foreach (var encum in Encumbrances)
                        {
                            encum.IsSelected = false;
                        }
                    }

                    EncumbranceField.ComboText = string.Empty;
                    EncumbranceField.ComboValue = null;
                    EncumbranceField.RefValue = null;

                    JournalSourceField.ComboText = string.Empty;
                    JournalSourceField.ComboValue = null;
                    JournalSourceField.RefValue = null;

                    JournalCategoryField.ComboText = string.Empty;
                    JournalCategoryField.ComboValue = null;
                    JournalCategoryField.RefValue = null;

                    AccountAssignmentField.ComboText = string.Empty;
                    AccountAssignmentField.ComboValue = null;
                    AccountAssignmentField.RefValue = null;

                    ClearJournalLineAttributes();
                    IsJournalParametersExpanded = false;
                }
                catch (Exception ex)
                {
                    ServiceLocator.Logger?.LogException(ex);
                }
            });
        }

        private async Task ApplyFormulaParamsAsync(bool zeroesChecked, List<string> FuncArgs, List<string> FuncValues)
        {
            ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.ApplyFormulaParamsAsync: parsing existing formula params. ZeroesChecked={zeroesChecked}, ArgsCount={FuncArgs?.Count}, ValuesCount={FuncValues?.Count}, BalanceTypeRaw='{(FuncValues != null && FuncValues.Count > 4 ? FuncValues[4] : "<n/a>")}'");
            if (FuncArgs == null || FuncValues == null)
            {
                ServiceLocator.Logger?.LogWarn("GLConfiguratorViewModel.ApplyFormulaParamsAsync: FuncArgs or FuncValues is null, aborting formula param application.");
                return;
            }

            await _dispatcher.InvokeAsync(() =>
            {
                IsZeroesChecked = zeroesChecked;
            });

            await ProcessSignAndFactor(FuncValues[0]);
            await ProcessLedgerFieldAsync(1, FuncArgs, FuncValues);
            await ProcessFieldAsync_Activity(2, ActivityField, Activities, x => x.DisplayName ?? x.ShortName, FuncArgs, FuncValues);
            await ProcessBalanceTypeAndPeriod(FuncArgs, FuncValues);
            await ProcessFieldAsync(5, CurrencyField, Currencies, x => x.CurrencyCode, FuncArgs, FuncValues);
            await ProcessFieldAsync_CurrencyType(6, CurrencyTypeField, CurrencyTypes, x => x.Name ?? x.ShortName, FuncArgs, FuncValues);
            await ProcessActualFlagAndBudgetEncumbrance(FuncArgs, FuncValues);
            await ProcessJls(FuncArgs, FuncValues); //Process Journal Sources and Categories
            await ProcessAccountAssignments(FuncArgs, FuncValues);
            await ProcessJournalLineAttributes(FuncArgs);

            // Same class of bug as ApplyDefaultSelections/RefreshAllFields (see
            // LoadConfiguratorAsync/LoadDataAsync above): UpdateParameterSummary does a direct
            // DependencyObject SetValue, and every other statement in this method already
            // wraps itself in _dispatcher.InvokeAsync - this trailing bare call was the one
            // gap, confirmed by a logged VerifyAccess() InvalidOperationException on the
            // FinalWorkingCode port of this same reload pipeline.
            await _dispatcher.InvokeAsync(() =>
            {
                UpdateParameterSummary();
                IsJournalParametersExpanded = HasJournalParameters();
            });
            ServiceLocator.Logger?.LogDebug("GLConfiguratorViewModel.ApplyFormulaParamsAsync: completed parsing formula params.");
        }

        // Sign and Factor Processing from formula
        private async Task ProcessSignAndFactor(string rawValue)
        {
            string cleanedArg = rawValue.Replace("\"", "");
            string operatorStr = "+";
            string valueStr = cleanedArg;

            if (!string.IsNullOrEmpty(cleanedArg))
            {
                char firstChar = cleanedArg[0];
                if (firstChar == '+' || firstChar == '-')
                {
                    operatorStr = firstChar.ToString();
                    valueStr = cleanedArg.Substring(1);
                }
            }

            await _dispatcher.InvokeAsync(() =>
            {
                IsSignChecked = operatorStr == "-";
                FactorText = valueStr;
            });
        }

        // End of Sign and Factor Processing from formula
        // Ledger Field Processing from formula
        private async Task ProcessLedgerFieldAsync(int index, List<string> FuncArgs, List<string> FuncValues)
        {
            string arg = FuncArgs[index].Replace("\"", "");
            string value = FuncValues[index].Replace("\"", "").Trim();

            if (ExcelRangeHelper.IsRealRange(arg))
            {
                ServiceLocator.Logger?.LogDebug($"ProcessLedgerFieldAsync: reference branch taken (arg='{arg}').");
                await SetLedgerField(arg, value);
            }
            else
            {
                ServiceLocator.Logger?.LogDebug($"ProcessLedgerFieldAsync: literal-value branch taken (value='{value}').");
                await HandleLedgerValue(value);
            }
        }

        private async Task SetLedgerField(string? refValue, string? comboValue)
        {
            await _dispatcher.InvokeAsync(() =>
            {
                // Set RefValue - if null, set as null
                LedgerField.RefValue = refValue;

                // Handle comboValue - if null or empty, set both ComboValue and ComboText to null
                if (string.IsNullOrWhiteSpace(comboValue))
                {
                    LedgerField.ComboValue = null;
                    LedgerField.ComboText = null;
                    return;
                }

                // Parse comboValue (e.g. "Ledger1;Ledger2")
                var parts = (comboValue ?? string.Empty).Split(';').Select(p => p?.Trim() ?? string.Empty)
                    .Where(p => !string.IsNullOrEmpty(p)).ToList();

                // Track which parts actually exist in ledgers collection
                var existingParts = new List<string>();

                // Reset all IsSelected to false first
                if (Ledgers != null && Ledgers.Any())
                {
                    foreach (var ledger in Ledgers)
                    {
                        var isSelectedProp = ledger.GetType().GetProperty("IsSelected");
                        if (isSelectedProp != null)
                        {
                            isSelectedProp.SetValue(ledger, false);
                        }
                    }

                    // Update IsSelected for each ledger based on existing parts
                    foreach (var ledger in Ledgers)
                    {
                        // Get ledger name property (adjust based on your Ledger class)
                        var ledgerName = ledger.GetType().GetProperty("LedgerName")?.GetValue(ledger)?.ToString();

                        if (!string.IsNullOrWhiteSpace(ledgerName))
                        {
                        var matchedPart = parts.FirstOrDefault(part =>
                                string.Equals(ledgerName, part, StringComparison.OrdinalIgnoreCase));

                            bool isMatched = !string.IsNullOrEmpty(matchedPart);

                            if (isMatched)
                            {
                                var isSelectedProp = ledger.GetType().GetProperty("IsSelected");
                                if (isSelectedProp != null)
                                {
                                    isSelectedProp.SetValue(ledger, true);
                                }
                                existingParts.Add(matchedPart!);
                            }
                        }
                    }
                }

                // Set ComboValue and ComboText based on existing parts
                var finalComboValue = existingParts.Any()
                    ? string.Join(";", existingParts)
                    : null;

                LedgerField.ComboValue = finalComboValue;
                LedgerField.ComboText = finalComboValue;
            });
        }

        private async Task HandleLedgerValue(string value)
        {
            // Don't clear here - let the processing methods handle it
            if (string.IsNullOrWhiteSpace(value))
            {
                ServiceLocator.Logger?.LogDebug("HandleLedgerValue: empty value branch - clearing ledger selections.");
                await ProcessEmptyValue();
                return;
            }

            if (value.Contains(";"))
            {
                ServiceLocator.Logger?.LogDebug($"HandleLedgerValue: multi-ledger branch (value='{value}').");
                await ProcessMultipleLedgers(value);
            }
            else
            {
                ServiceLocator.Logger?.LogDebug($"HandleLedgerValue: single-ledger branch (value='{value}').");
                await ProcessSingleLedger(value);
            }
        }
        private async Task ProcessEmptyValue()
        {
            // Reset all IsSelected to false. Wrapped in _dispatcher.InvokeAsync - see
            // ProcessSingleLedger's comment below for why: this reflection SetValue
            // synchronously fires GenericLedgerModel.OnPropertyChanged ->
            // Ledger_PropertyChanged -> UpdateParameterSummary()'s DependencyObject.SetValue,
            // which throws "The calling thread cannot access this object because a
            // different thread owns it" if this method happens to be running off the UI
            // thread (e.g. reached via GLBalanceConfigurator.ReLoadConfigurator, itself
            // triggered by an Excel SheetSelectionChange/double-click event, not a WPF UI
            // event - see CLAUDE.md's Balance Configurator reload-on-selection-change fix).
            if (Ledgers != null)
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    foreach (var ledger in Ledgers)
                    {
                        var isSelectedProp = ledger.GetType().GetProperty("IsSelected");
                        if (isSelectedProp != null)
                        {
                            isSelectedProp.SetValue(ledger, false);
                        }
                    }
                });
            }

            // Set all fields to null
            await SetLedgerField(null, null);
        }

        private async Task ProcessMultipleLedgers(string value)
        {
            // Parse the input values
            var names = value.Split(';')
                .Select(n => n.Trim())
                .Where(n => !string.IsNullOrWhiteSpace(n))
                .ToList();

            if (Ledgers == null || !Ledgers.Any())
            {
                ServiceLocator.Logger?.LogWarn("ProcessMultipleLedgers: Ledgers collection is empty - cannot re-select any ledger from formula.");
                await SetLedgerField(null, null);
                return;
            }

            // Reset/match/select all run on the UI thread together (single InvokeAsync) -
            // see ProcessSingleLedger's comment for why this reflection SetValue needs to be
            // dispatcher-marshaled.
            var existingNames = new List<string>();

            await _dispatcher.InvokeAsync(() =>
            {
                // Reset all IsSelected to false
                foreach (var ledger in Ledgers)
                {
                    var isSelectedProp = ledger.GetType().GetProperty("IsSelected");
                    if (isSelectedProp != null)
                    {
                        isSelectedProp.SetValue(ledger, false);
                    }
                }

                // Find existing ledgers and set IsSelected true
                foreach (string name in names)
                {
                    var ledgerMatch = Ledgers.FirstOrDefault(x =>
                    {
                        var ledgerName = x.GetType().GetProperty("LedgerName")?.GetValue(x)?.ToString();
                        return ledgerName == name;
                    });

                    if (ledgerMatch != null)
                    {
                        var isSelectedProp = ledgerMatch.GetType().GetProperty("IsSelected");
                        if (isSelectedProp != null)
                        {
                            isSelectedProp.SetValue(ledgerMatch, true);
                        }
                        existingNames.Add(name);
                    }
                    else
                    {
                        ServiceLocator.Logger?.LogWarn($"ProcessMultipleLedgers: formula ledger name '{name}' not found in current Ledgers collection (dropped from selection).");
                    }
                }
            });

            // Set ComboValue only with existing names
            var comboValueToSet = existingNames.Any()
                ? string.Join(";", existingNames)
                : null;

            ServiceLocator.Logger?.LogDebug($"ProcessMultipleLedgers: requested={names.Count}, matched={existingNames.Count}, result='{comboValueToSet}'.");
            await SetLedgerField(null, comboValueToSet);
        }

        private async Task ProcessSingleLedger(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                await ProcessEmptyValue();
                return;
            }

            if (Ledgers == null || !Ledgers.Any())
            {
                ServiceLocator.Logger?.LogWarn("ProcessSingleLedger: Ledgers collection is empty - cannot re-select ledger from formula.");
                await SetLedgerField(null, null);
                return;
            }

            // Regression fix: this whole reset+match+select block used to run un-marshaled,
            // directly on whatever thread called ProcessSingleLedger. That's fine when the
            // Balance Configurator pane first opens (already on the WPF thread), but
            // GLBalanceConfigurator.ReLoadConfigurator can also be re-entered while the pane
            // is ALREADY open - e.g. the user selects/double-clicks a different balance-
            // formula cell (see AddinModule.adxExcelAppEvents1_SheetSelectionChange's
            // "keep the pane synced to the active cell" logic) - and that path's await chain
            // isn't guaranteed to resume on the same UI thread (this project's HWND-
            // reparented WPF host doesn't reliably install a DispatcherSynchronizationContext
            // - same root cause as the reopen bug documented elsewhere in this ViewModel/
            // CLAUDE.md). `isSelectedProp.SetValue(...)` below synchronously fires
            // GenericLedgerModel.OnPropertyChanged -> Ledger_PropertyChanged ->
            // UpdateParameterSummary()'s DependencyObject.SetValue, which throws
            // "InvalidOperationException: The calling thread cannot access this object
            // because a different thread owns it" off the UI thread - exactly the exception
            // reported (and the reason the pane's fields appeared to clear instead of
            // updating: the exception aborted ApplyFormulaParamsAsync partway through).
            // Wrapping the whole reset+match+select block in one _dispatcher.InvokeAsync
            // guarantees it (and everything it synchronously triggers) runs on the UI
            // thread, matching every other mutation in this class (SetLedgerField above,
            // ApplyDefaultSelections's fix in LoadConfiguratorAsync, etc.).
            var trimmedValue = value.Trim();
            string? matchedLedgerName = null;

            await _dispatcher.InvokeAsync(() =>
            {
                // Reset all IsSelected to false first
                foreach (var ledger in Ledgers)
                {
                    var isSelectedProp = ledger.GetType().GetProperty("IsSelected");
                    if (isSelectedProp != null)
                    {
                        isSelectedProp.SetValue(ledger, false);
                    }
                }

                var match = Ledgers.FirstOrDefault(x =>
                {
                    var ledgerName = x.GetType().GetProperty("LedgerName")?.GetValue(x)?.ToString();
                    return ledgerName == trimmedValue;
                });

                if (match != null)
                {
                    var isSelectedProp = match.GetType().GetProperty("IsSelected");
                    if (isSelectedProp != null)
                    {
                        isSelectedProp.SetValue(match, true);
                    }
                    matchedLedgerName = match.GetType().GetProperty("LedgerName")?.GetValue(match)?.ToString();
                }
            });

            if (matchedLedgerName != null)
            {
                await SetLedgerField(null, matchedLedgerName);
            }
            else
            {
                ServiceLocator.Logger?.LogWarn($"ProcessSingleLedger: formula ledger name '{trimmedValue}' not found in current Ledgers collection - field cleared.");
                await SetLedgerField(null, null);
            }
        }

        // End of Ledger Field Processing from formula
        // Processing Period and BalanceType from formula
        private async Task ProcessBalanceTypeAndPeriod(List<string> FuncArgs, List<string> FuncValues)
        {
            string btText = FuncValues[4].Replace("\"", "").Trim();
            await ProcessFieldAsync(4, BalanceTypeField, BalanceTypes, x => x.Name, FuncArgs, FuncValues);

            // Handle CTD (end period) logic
            if (string.Equals(btText, "CTD", StringComparison.OrdinalIgnoreCase) || IsBalanceTypeCtd())
            {
                ServiceLocator.Logger?.LogDebug($"ProcessBalanceTypeAndPeriod: CTD branch taken (btText='{btText}') - parsing Period~EndPeriod.");
                await _dispatcher.InvokeAsync(() => IsEndPeriodsEnabled = true);
                string periodArg = FuncArgs[3].Replace("\"", "");
                string periodValues = FuncValues[3].Replace("\"", "");
                if (!string.IsNullOrEmpty(periodArg) && periodArg.Contains("~"))
                {
                    var parts = periodArg.Split('~');
                    var valueParts = periodValues.Split('~');
                    await ProcessPeriodPart(parts[0].Replace("&", ""), valueParts[0].Replace("&", ""), PeriodField, Periods);
                    if (parts.Length > 1)
                    {
                        await ProcessPeriodPart(parts[1].Replace("&", ""), valueParts[1].Replace("&", ""), EndPeriodField, Periods);
                    }
                }
            }
            else if (!string.IsNullOrWhiteSpace(btText) && (btText.Equals("JED", StringComparison.OrdinalIgnoreCase) || btText.Equals("JEDP", StringComparison.OrdinalIgnoreCase) || btText.Equals("JEDU", StringComparison.OrdinalIgnoreCase)))
            {
                ServiceLocator.Logger?.LogDebug($"ProcessBalanceTypeAndPeriod: JED-variant branch taken (btText='{btText}') - parsing StartDate~EndDate.");
                // JED variants: Period is not used. Parse StartDate~EndDate from arg/values (index 3)
                await _dispatcher.InvokeAsync(() =>
                {
                    // disable end periods UI
                    IsEndPeriodsEnabled = false;
                    EndPeriodField.ComboValue = null;
                    EndPeriodField.RefValue = null;

                    // clear period field
                    PeriodField.ComboValue = null;
                    PeriodField.RefValue = null;

                // OISR-22998: the Start/End date setters below must run on the UI thread too
                // (StartDateSelected -> ValidateDates -> UpdateParameterSummary does a DependencyObject.SetValue);
                // after the awaits above this method can be on a ThreadPool thread.
                string periodArg = FuncArgs[3].Replace("\"", "");
                string periodValues = FuncValues[3].Replace("\"", "");
                if (!string.IsNullOrEmpty(periodArg) && periodArg.Contains("~"))
                {
                    var parts = periodArg.Split('~');
                    var valueParts = periodValues.Split('~');

                    // Left part -> StartDate
                    var startArg = parts[0].Replace("&", "");
                    var startVal = valueParts.Length > 0 ? valueParts[0].Replace("&", "") : string.Empty;
                    if (ExcelRangeHelper.IsRealRange(startArg))
                    {
                        StartDateField.ComboValue = null;
                        StartDateField.RefValue = startArg;
                    }
                    else
                    {
                        StartDateField.RefValue = null;
                        StartDateField.ComboValue = startVal;
                        // try parse iso date into SelectedDate
                        if (DateTime.TryParse(startVal, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime sd))
                            StartDateSelected = sd;
                    }

                    // Right part -> EndDate
                    if (parts.Length > 1)
                    {
                        var endArg = parts[1].Replace("&", "");
                        var endVal = valueParts.Length > 1 ? valueParts[1].Replace("&", "") : string.Empty;
                        if (ExcelRangeHelper.IsRealRange(endArg))
                        {
                            EndDateField.ComboValue = null;
                            EndDateField.RefValue = endArg;
                        }
                        else
                        {
                            EndDateField.RefValue = null;
                            EndDateField.ComboValue = endVal;
                            if (DateTime.TryParse(endVal, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime ed))
                                EndDateSelected = ed;
                        }
                    }
                }
                });
            }
            else
            {
                ServiceLocator.Logger?.LogDebug($"ProcessBalanceTypeAndPeriod: default (single Period) branch taken (btText='{btText}').");
                await _dispatcher.InvokeAsync(() =>
                {
                    IsEndPeriodsEnabled = false;
                    EndPeriodField.ComboValue = null;
                    EndPeriodField.RefValue = null;
                });
                await ProcessFieldAsync(3, PeriodField, Periods, x => x.PeriodName, FuncArgs, FuncValues);
            }
        }
        private async Task ProcessJls(List<string> FuncArgs, List<string> FuncValues)
        {
            string btText = FuncValues[4].Replace("\"", "").Trim();
            var validBtTypes = new[] { "PTD", "YTD", "CTD", "JED", "JEDP", "JEDU" };
            bool validBt = validBtTypes.Any(valid => valid.Equals(btText, StringComparison.OrdinalIgnoreCase));

            string activityText = FuncValues[2].Replace("\"", "").Trim();
            var validActivities = new[] { "Debit", "DR", "Credit", "CR", "Net" };
            bool validActivity = validActivities.Any(valid => valid.Equals(activityText, StringComparison.OrdinalIgnoreCase));

            string currencyTypeText = FuncValues[6].Replace("\"", "").Trim();
            var validCurrencyTypes = new[] { "E", "ENTERED", "TOTAL" }; // Example currency types
            bool validCurrencyType = validCurrencyTypes.Any(valid => valid.Equals(currencyTypeText, StringComparison.OrdinalIgnoreCase));

            if (!validBt || !validActivity || !validCurrencyType)
            {
                ServiceLocator.Logger?.LogDebug($"ProcessJls: journal fields cleared - validation failed (validBt={validBt}, validActivity={validActivity}, validCurrencyType={validCurrencyType}, btText='{btText}', activityText='{activityText}', currencyTypeText='{currencyTypeText}').");
                await _dispatcher.InvokeAsync(() =>
                {
                    JournalSourceField.ComboValue = null;
                    JournalSourceField.RefValue = null;

                    JournalCategoryField.ComboValue = null;
                    JournalCategoryField.RefValue = null;
                });
            }
            else
            {
                ServiceLocator.Logger?.LogDebug("ProcessJls: validation passed - parsing Journal Source/Category from formula.");
                await ProcessFieldAsync(9, JournalSourceField, JournalSources, x => x.SourceName, FuncArgs, FuncValues);
                await ProcessFieldAsync(10, JournalCategoryField, JournalCategories, x => x.CategoryName, FuncArgs, FuncValues);
            }
        }
        private async Task ProcessPeriodPart(string partArg, string partValue, dynamic field, IEnumerable<dynamic> periods)
        {
            string cleanArg = partArg.Replace("\"", "");
            string cleanValue = partValue.Replace("\"", "");
            if (ExcelRangeHelper.IsRealRange(cleanArg))
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.ComboValue = null;
                    field.RefValue = cleanArg;
                });
            }
            else
            {
                await _dispatcher.InvokeAsync(() => field.RefValue = null);
            }
            var match = periods.FirstOrDefault(x => x.PeriodName == cleanValue);
            if (match != null)
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.ComboValue = match;
                    if (field == PeriodField)
                    {
                        SelectedPeriod = match;
                        if (field == PeriodField)
                        {
                            UpdateEndPeriods();
                        }
                    }
                });
            }
        }

        // End of Processing Period and BalanceType from formula

        private async Task ProcessFieldAsync<T>(int index, dynamic field, IEnumerable<T> items, Func<T, string> selector, List<string> FuncArgs, List<string> FuncValues) where T : class
        {
            string arg = FuncArgs[index].Replace("\"", "");
            string value = FuncValues[index].Replace("\"", "").Trim();
            bool isRange = ExcelRangeHelper.IsRealRange(arg);
            ServiceLocator.Logger?.LogDebug($"ProcessFieldAsync[index={index}]: isRange={isRange}, arg='{arg}', value='{value}'.");

            if (isRange)
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.ComboValue = null;
                    field.RefValue = arg;
                });
            }
            else
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.RefValue = null;
                    field.ComboValue = null;
                });
            }
            var match = items.FirstOrDefault(x => selector(x) == value);

            if (match != null)
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.ComboValue = match;
                });
            }
            else if (!isRange && !string.IsNullOrWhiteSpace(value))
            {
                ServiceLocator.Logger?.LogWarn($"ProcessFieldAsync[index={index}]: no match found for value '{value}' in supplied collection (field left unset).");
            }
        }
        private async Task ProcessFieldAsync_Activity<T>(int index, dynamic field, IEnumerable<T> items, Func<T, string> selector, List<string> FuncArgs, List<string> FuncValues) where T : class
        {
            string arg = FuncArgs[index].Replace("\"", "");
            string value = FuncValues[index].Replace("\"", "").Trim();

            if (ExcelRangeHelper.IsRealRange(arg))
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.ComboValue = null;
                    field.RefValue = arg;
                });
            }
            else
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.RefValue = null;
                    field.ComboValue = null;
                });

                var match = items.FirstOrDefault(x =>
                {
                    var selectedValue = selector(x);
                    if (!string.IsNullOrWhiteSpace(selectedValue) && selectedValue.Equals(value, StringComparison.OrdinalIgnoreCase))
                        return true;

                    var nameProp = x.GetType().GetProperty("DisplayName");
                    var shortNameProp = x.GetType().GetProperty("ShortName");
                    var nameVal = nameProp?.GetValue(x)?.ToString();
                    var shortNameVal = shortNameProp?.GetValue(x)?.ToString();

                    return (!string.IsNullOrWhiteSpace(nameVal) && string.Equals(nameVal, value, StringComparison.OrdinalIgnoreCase)) ||
                           (!string.IsNullOrWhiteSpace(shortNameVal) && string.Equals(shortNameVal, value, StringComparison.OrdinalIgnoreCase));
                });

                if (match != null)
                {
                    await _dispatcher.InvokeAsync(() =>
                    {
                        field.ComboValue = match;
                    });
                }
            }
        }
        private async Task ProcessFieldAsync_CurrencyType<T>(int index, dynamic field, IEnumerable<T> items, Func<T, string> selector, List<string> FuncArgs, List<string> FuncValues) where T : class
        {
            string arg = FuncArgs[index].Replace("\"", "");
            string value = FuncValues[index].Replace("\"", "").Trim();

            if (ExcelRangeHelper.IsRealRange(arg))
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.ComboValue = null;
                    field.RefValue = arg;
                });
            }
            else
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.RefValue = null;
                    field.ComboValue = null;
                });

                var match = items.FirstOrDefault(x =>
                {
                    var selectedValue = selector(x);
                    if (!string.IsNullOrWhiteSpace(selectedValue) && selectedValue.Equals(value, StringComparison.OrdinalIgnoreCase))
                        return true;

                    var nameProp = x.GetType().GetProperty("Name");
                    var shortNameProp = x.GetType().GetProperty("ShortName");
                    var nameVal = nameProp?.GetValue(x)?.ToString();
                    var shortNameVal = shortNameProp?.GetValue(x)?.ToString();

                    return (!string.IsNullOrWhiteSpace(nameVal) && string.Equals(nameVal, value, StringComparison.OrdinalIgnoreCase)) ||
                           (!string.IsNullOrWhiteSpace(shortNameVal) && string.Equals(shortNameVal, value, StringComparison.OrdinalIgnoreCase));
                });

                if (match != null)
                {
                    await _dispatcher.InvokeAsync(() =>
                    {
                        field.ComboValue = match;
                    });
                }
            }
        }
        private async Task ProcessActualFlagFieldAsync(int index, dynamic field, List<string> FuncArgs, List<string> FuncValues)
        {
            string arg = FuncArgs[index].Replace("\"", "");
            string value = FuncValues[index].Replace("\"", "").Trim();

            if (ExcelRangeHelper.IsRealRange(arg))
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.ComboValue = null;
                    field.RefValue = arg;
                });
            }
            else
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.RefValue = null;
                    field.ComboValue = null;
                });

                var match = ActualFlags.FirstOrDefault(x => x.Name == value || x.ShortName == value);

                if (match != null)
                {
                    await _dispatcher.InvokeAsync(() =>
                    {
                        field.ComboValue = match;
                    });
                }
            }
        }
        private static bool ValidateBudgetForCurrencyType(List<string> FuncValues)
        {
            var currencyTypeValue = FuncValues[6].Replace("\"", "").Trim();
            if (!string.IsNullOrEmpty(currencyTypeValue) && currencyTypeValue.Equals("Total", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
                return false;
        }
        private async Task ProcessActualFlagAndBudgetEncumbrance(List<string> FuncArgs, List<string> FuncValues)
        {
            string afText = FuncValues[7].Replace("\"", "").Trim();
            var matchAF = ActualFlags.FirstOrDefault(x => (x.Name ?? "") == afText || (x.ShortName ?? "") == afText);

            if (matchAF != null)
            {
                string afType = matchAF.ShortName;
                ServiceLocator.Logger?.LogDebug($"ProcessActualFlagAndBudgetEncumbrance: afText='{afText}' resolved to afType='{afType}'.");

                if (afType == "B" && !ValidateBudgetForCurrencyType(FuncValues))
                {
                    ServiceLocator.Logger?.LogDebug("ProcessActualFlagAndBudgetEncumbrance: Budget actual-flag rejected because Currency Type != 'Total' - clearing ActualFlag/Budget/Encumbrance fields.");
                    await _dispatcher.InvokeAsync(() =>
                    {
                        ActualFlagField.ComboValue = null;
                        ActualFlagField.RefValue = null;

                        IsBudgetEnabled = false;
                        BudgetField.ComboValue = null;
                        BudgetField.RefValue = null;

                        ClearEncumbranceSelections();
                    });
                    return;
                }

                await ProcessActualFlagFieldAsync(7, ActualFlagField, FuncArgs, FuncValues);

                if (afType == "B")
                {
                    ServiceLocator.Logger?.LogDebug("ProcessActualFlagAndBudgetEncumbrance: Budget branch - enabling Budget field, disabling Encumbrance.");
                    await _dispatcher.InvokeAsync(() =>
                    {
                        IsBudgetEnabled = true;
                        IsEncumbranceEnabled = false;
                        ClearEncumbranceSelections();
                    });
                    await ProcessSimpleField(8, BudgetField, FuncArgs, FuncValues);
                }
                else if (afType == "E" || afType == "A+E")
                {
                    ServiceLocator.Logger?.LogDebug($"ProcessActualFlagAndBudgetEncumbrance: Encumbrance branch (afType='{afType}') - enabling Encumbrance field, disabling Budget.");
                    await _dispatcher.InvokeAsync(() =>
                    {
                        IsBudgetEnabled = false;
                        IsEncumbranceEnabled = true;
                        BudgetField.ComboValue = null;
                        BudgetField.RefValue = null;
                    });
                    await ProcessEncumbranceField(8, FuncArgs, FuncValues);
                }
                else
                {
                    ServiceLocator.Logger?.LogDebug($"ProcessActualFlagAndBudgetEncumbrance: default branch (afType='{afType}') - disabling both Budget and Encumbrance.");
                    await _dispatcher.InvokeAsync(() =>
                    {
                        IsBudgetEnabled = false;
                        IsEncumbranceEnabled = false;
                        BudgetField.ComboValue = null;
                        BudgetField.RefValue = null;
                        ClearEncumbranceSelections();
                    });
                }
            }
            else
            {
                ServiceLocator.Logger?.LogWarn($"ProcessActualFlagAndBudgetEncumbrance: no ActualFlags match found for afText='{afText}' (non-fatal, field left unset).");
            }
        }

        private async Task ProcessSimpleField(int index, dynamic field, List<string> FuncArgs, List<string> FuncValues)
        {
            string arg = FuncArgs[index].Replace("\"", "");
            string value = FuncValues[index].Replace("\"", "").Trim();

            if (ExcelRangeHelper.IsRealRange(arg))
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.ComboValue = null;
                    field.RefValue = arg;
                });
            }
            else
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    field.RefValue = null;
                    field.ComboValue = value;
                });
            }
        }

        private async Task ProcessEncumbranceField(int index, List<string> FuncArgs, List<string> FuncValues)
        {
            string arg = FuncArgs[index].Replace("\"", "");
            string value = FuncValues[index].Replace("\"", "");

            if (ExcelRangeHelper.IsRealRange(arg))
            {
                ServiceLocator.Logger?.LogDebug($"ProcessEncumbranceField: reference branch taken (arg='{arg}').");
                await _dispatcher.InvokeAsync(() =>
                {
                    EncumbranceField.ComboValue = null;
                    EncumbranceField.RefValue = arg;
                });
                return;
            }

            await _dispatcher.InvokeAsync(() =>
            {
                EncumbranceField.RefValue = null;

                if (Encumbrances != null)
                {
                    foreach (var encumbrance in Encumbrances)
                    {
                        encumbrance.IsSelected = false;
                    }
                }

                EncumbranceField.ComboValue = null;
                EncumbranceField.ComboText = string.Empty;
            });

            var selectedEncumbrances = new List<EncumbranceModel>();

            // match.IsSelected = true (below, both branches) synchronously fires
            // EncumbranceModel's own PropertyChanged -> Encumbrance_PropertyChanged ->
            // UpdateParameterSummary()'s DependencyObject.SetValue - same cross-thread
            // hazard as ProcessSingleLedger's IsSelected mutation above (see its comment
            // for the full explanation) if this method is reached off the UI thread (e.g.
            // via GLBalanceConfigurator.ReLoadConfigurator triggered by a SheetSelectionChange
            // while the pane is already open). Wrapped in _dispatcher.InvokeAsync so the
            // match-and-select step runs on the UI thread regardless of caller thread.
            if (value.Contains(";"))
            {
                var names = value.Split(';').Select(n => n.Trim()).Where(n => !string.IsNullOrWhiteSpace(n)).ToList();

                await _dispatcher.InvokeAsync(() =>
                {
                    foreach (string name in names)
                    {
                        var match = Encumbrances.FirstOrDefault(x => x.EncumbranceType == name);
                        if (match != null)
                        {
                            match.IsSelected = true;
                            selectedEncumbrances.Add(match);
                        }
                        else
                        {
                            ServiceLocator.Logger?.LogWarn($"ProcessEncumbranceField: formula encumbrance type '{name}' not found in current Encumbrances collection (dropped from selection).");
                        }
                    }
                });

                var selectedText = string.Join(";", selectedEncumbrances.Select(e => e.EncumbranceType));
                ServiceLocator.Logger?.LogDebug($"ProcessEncumbranceField: multi-select branch (value='{value}') - matched {selectedEncumbrances.Count} of {names.Count}.");
                await _dispatcher.InvokeAsync(() =>
                {
                    EncumbranceField.ComboText = selectedText;
                    EncumbranceField.ComboValue = selectedEncumbrances.FirstOrDefault();
                });
            }
            else
            {
                EncumbranceModel? match = null;

                await _dispatcher.InvokeAsync(() =>
                {
                    match = Encumbrances.FirstOrDefault(x => x.EncumbranceType == value.Trim());
                    if (match != null)
                    {
                        match.IsSelected = true;
                    }
                });

                if (match != null)
                {
                    ServiceLocator.Logger?.LogDebug($"ProcessEncumbranceField: single-select branch matched '{value}'.");
                    await _dispatcher.InvokeAsync(() =>
                    {
                        EncumbranceField.ComboText = match.EncumbranceType;
                        EncumbranceField.ComboValue = match;
                    });
                }
                else
                {
                    ServiceLocator.Logger?.LogWarn($"ProcessEncumbranceField: formula encumbrance type '{value}' not found in current Encumbrances collection (field left cleared).");
                }
            }
        }

        private void ProcessAccountAssignments(FieldBinding field, string refText, string? rngValue)
        {
            AccountAssignmentField.RefValue = refText;
            AccountAssignmentField.ComboValue = rngValue;
            AccountAssignmentField.RefreshEnableState();
        }

        private async Task ProcessAccountAssignments(List<string> FuncArgs, List<string> FuncValues)
        {
            string arg11 = GetFormulaTextAt(FuncArgs, 11);
            string val11 = GetFormulaTextAt(FuncValues, 11);

            if (ExcelRangeHelper.IsRealRange(arg11) && val11.Contains(";"))
            {
                ServiceLocator.Logger?.LogDebug($"ProcessAccountAssignments: single-range branch taken (arg11='{arg11}').");
                await _dispatcher.InvokeAsync(() =>
                {
                    AccountAssignmentField.RefValue = arg11;
                    AccountAssignmentField.ComboValue = val11;
                });
            }
            else
            {
                var segList = new List<string>();
                for (int i = 0; i < ConfiguratorSegments.Count; i++)
                {
                    segList.Add(GetFormulaTextAt(FuncArgs, 11 + i));
                }

                string finalResult = string.Join(";", segList);
                ServiceLocator.Logger?.LogDebug($"ProcessAccountAssignments: per-segment branch taken. SegmentCount={ConfiguratorSegments.Count}, Result='{finalResult}'.");
                await _dispatcher.InvokeAsync(() =>
                {
                    AccountAssignmentField.RefValue = null;
                    AccountAssignmentField.ComboValue = finalResult;
                });
            }
        }

        // OISR-23074: the filter is the argument after the segments, read as written (its quotes tell a value from a
        // reference): index 12 when the segments are one account reference, otherwise 11 + segment count.
        private async Task ProcessJournalLineAttributes(List<string> FuncArgs)
        {
            string arg11 = GetFormulaTextAt(FuncArgs, 11);
            // OISR-23247: only ProcessAccountAssignments' one-reference branch sets RefValue (to arg11); the per-segment
            // branch joins the segments with ";" too, so ComboValue can't tell the two forms apart.
            bool oneAccountReference = ExcelRangeHelper.IsRealRange(arg11)
                && string.Equals(AccountAssignmentField.RefValue?.Trim(), arg11, StringComparison.OrdinalIgnoreCase);
            int index = oneAccountReference ? 12 : 11 + (ConfiguratorSegments?.Count ?? 0);
            string raw = FuncArgs != null && index < FuncArgs.Count ? FuncArgs[index] : string.Empty;

            JournalLineAttributeFilter.FromFormulaArgument(raw, out string text, out string wholeRef);
            if (!JournalLineAttributeFilter.IsFilter(text))
                text = string.Empty; // not a filter (e.g. a hand-written formula with an extra segment argument)
            ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.ProcessJournalLineAttributes: index={index}, raw={raw}, text={text}, ref={wholeRef}");
            await _dispatcher.InvokeAsync(() =>
            {
                JournalLineAttributeRef = wholeRef;
                JournalLineAttributeText = text;
            });
        }

        private static string GetFormulaTextAt(IReadOnlyList<string> values, int index)
        {
            if (values == null || index < 0 || index >= values.Count)
                return string.Empty;

            return values[index].Replace("\"", "").Trim();
        }

        private void ApplyDefaultLedgerSelection()
        {
            if (AppState.Instance.SelectedLedger == null)
                return;

            var match = Ledgers.FirstOrDefault(x => x.LedgerId == AppState.Instance.SelectedLedger.LedgerId);

            if (match != null)
            {
                match.IsSelected = true;
                LedgerField.ComboValue = match.LedgerName;
                LedgerField.ComboText = match.LedgerName;
                OnPropertyChanged(nameof(IsLedgerEnabled));
            }
        }

        private void Ledger_PropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName == nameof(GenericLedgerModel.IsSelected))
            {
                OnPropertyChanged(nameof(SelectedLedgers));
                UpdateParameterSummary();
                // Ensure the LedgerField enable state is refreshed so refedit becomes enabled
                try { LedgerField?.RefreshEnableState(); } catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"GLConfiguratorViewModel: failed to refresh ledger field enable state (non-fatal): {ex.Message}"); }
            }
        }

        private void Encumbrance_PropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName == nameof(EncumbranceModel.IsSelected))
            {
                OnPropertyChanged(nameof(SelectedEncumbrances));
                UpdateParameterSummary();
                // Ensure the EncumbranceField enable state is refreshed so refedit becomes enabled
                try { EncumbranceField?.RefreshEnableState(); } catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"GLConfiguratorViewModel: failed to refresh encumbrance field enable state (non-fatal): {ex.Message}"); }
            }
        }

        public virtual void OnFieldDependencyChanged(FieldBinding changedField)
        {
            if (changedField == null) return;

            ServiceLocator.Logger?.LogDebug($"OnFieldDependencyChanged: FieldType={changedField.Type}, ComboValue='{changedField.ComboValue}', RefValue='{changedField.RefValue}'");

            switch (changedField.Type)
            {
                case FieldBinding.FieldType.AccountAssignments:
                    if ((changedField.ComboValue == null || string.IsNullOrWhiteSpace(changedField.ComboValue.ToString())) &&
                        (changedField.RefValue == null || string.IsNullOrWhiteSpace(changedField.RefValue.ToString())))
                    {
                        ResetField(changedField);
                    }
                    break;
                case FieldBinding.FieldType.Activity:
                    ValidateJournalFields();
                    // Issue-1: Activity=Begin/End Balance hides JED/JEDP/JEDU in Balance Type.
                    try { UpdateBalanceTypesForConditions(); }
                    catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"OnFieldDependencyChanged: UpdateBalanceTypesForConditions (Activity) failed (non-fatal): {ex.Message}"); }
                    break;
                case FieldBinding.FieldType.CurrencyType:
                    ValidateJournalFields();
                    // Issue-2: CurrencyType=Translated/Converted hides JED/JEDP/JEDU in Balance Type.
                    try { UpdateBalanceTypesForConditions(); }
                    catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"OnFieldDependencyChanged: UpdateBalanceTypesForConditions (CurrencyType) failed (non-fatal): {ex.Message}"); }
                    // Issue-4: CurrencyType=Translated/Converted/Entered hides Budget in Actual Flag.
                    try { UpdateActualFlagsForConditions(); }
                    catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"OnFieldDependencyChanged: UpdateActualFlagsForConditions (CurrencyType) failed (non-fatal): {ex.Message}"); }
                    break;
                case FieldBinding.FieldType.ActualFlag:
                    var val = changedField.ComboValue?.ToString();

                    // Handle dependency clearing only — no enable toggles
                    switch (val)
                    {
                        case Budget:
                        case "B":
                            ServiceLocator.Logger?.LogDebug("OnFieldDependencyChanged/ActualFlag: Budget branch - enabling Budget, disabling Encumbrance.");
                            IsBudgetEnabled = true;
                            IsEncumbranceEnabled = false;
                            ClearEncumbranceSelections();
                            // Budget rows have no journal source/category of their own -
                            // IsJournalValidationSatisfied() now disables both fields
                            // whenever Actual Flag is Budget, so clear any selection made
                            // before switching to Budget instead of leaving it stuck
                            // (greyed out but still holding a stale value). Ported from
                            // FinalWorkingCode's identical GLConfiguratorViewModel.cs.
                            ResetField(JournalSourceField);
                            ResetField(JournalCategoryField);
                            ClearJournalLineAttributes();
                            break;
                        case Encumbrance:
                        case "E":
                        case AE:
                        case "A+E":
                            ServiceLocator.Logger?.LogDebug($"OnFieldDependencyChanged/ActualFlag: Encumbrance branch (val='{val}') - enabling Encumbrance, disabling Budget.");
                            IsBudgetEnabled = false;
                            IsEncumbranceEnabled = true;
                            ResetField(BudgetField);
                            break;
                        case "Actual":
                        case "A":
                        case null:
                        case "":
                        default:
                            ServiceLocator.Logger?.LogDebug($"OnFieldDependencyChanged/ActualFlag: default branch (val='{val}') - disabling both Budget and Encumbrance.");
                            IsBudgetEnabled = false;
                            IsEncumbranceEnabled = false;
                            ResetField(BudgetField);
                            ClearEncumbranceSelections();
                            break;
                    }

                    // Journal Source/Category's enable state now depends on Actual Flag
                    // too (via IsJournalValidationSatisfied) - refresh unconditionally so
                    // switching AWAY from Budget re-enables them again, not just switching
                    // to it. Ported from FinalWorkingCode's identical
                    // GLConfiguratorViewModel.cs.
                    JournalSourceField?.RefreshEnableState();
                    JournalCategoryField?.RefreshEnableState();

                    // Currency Type's available list now also depends on Actual Flag
                    // (Budget restricts it to Total-only, inside
                    // UpdateCurrencyTypesForBalanceType) - recompute immediately on every
                    // Actual Flag change, not just the next Balance Type/Journal change,
                    // so switching to/away from Budget updates the list right away. The
                    // isJED base value still needs to come from the current Balance Type,
                    // same computation the BalanceType case below uses.
                    try
                    {
                        var balanceTypeForCurrency = GetBalanceTypeText();
                        var isJedForCurrency = !string.IsNullOrWhiteSpace(balanceTypeForCurrency) && (
                            balanceTypeForCurrency.Equals(AppConstants.BalanceTypeJED, StringComparison.OrdinalIgnoreCase) ||
                            balanceTypeForCurrency.Equals(AppConstants.BalanceTypeJEDP, StringComparison.OrdinalIgnoreCase) ||
                            balanceTypeForCurrency.Equals(AppConstants.BalanceTypeJEDU, StringComparison.OrdinalIgnoreCase)
                        );
                        UpdateCurrencyTypesForBalanceType(isJedForCurrency);
                    }
                    catch (Exception ex)
                    {
                        ServiceLocator.Logger?.LogWarn($"OnFieldDependencyChanged: UpdateCurrencyTypesForBalanceType (ActualFlag) failed (non-fatal): {ex.Message}");
                    }

                    // Issue-3: ActualFlag=Budget restricts Balance Type to PTD/YTD/QTD/CTD/PJTD.
                    try { UpdateBalanceTypesForConditions(); }
                    catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"OnFieldDependencyChanged: UpdateBalanceTypesForConditions (ActualFlag) failed (non-fatal): {ex.Message}"); }
                    break;

                case FieldBinding.FieldType.BalanceType:
                    // Handle BalanceType → EndPeriod dependency and also journal enabling
                    var balanceVal = GetBalanceTypeText();
                    var isCtd = string.Equals(balanceVal, "CTD", StringComparison.OrdinalIgnoreCase);
                    var isJED = !string.IsNullOrWhiteSpace(balanceVal) && (
                        balanceVal.Equals("JED", StringComparison.OrdinalIgnoreCase) ||
                        balanceVal.Equals("JEDP", StringComparison.OrdinalIgnoreCase) ||
                        balanceVal.Equals("JEDU", StringComparison.OrdinalIgnoreCase)
                    );

                    ServiceLocator.Logger?.LogDebug($"OnFieldDependencyChanged/BalanceType: balanceVal='{balanceVal}', isCtd={isCtd}, isJED={isJED}.");

                    // Clear/Reset fields depending on balance type
                    if (isJED)
                    {
                        // JED uses dates - clear any period selections
                        ResetField(PeriodField);
                        ResetField(EndPeriodField);
                        IsEndPeriodsEnabled = false;
                        EndPeriods.Clear();

                        // Ensure date fields refresh their enable state
                        StartDateField?.RefreshEnableState();
                        EndDateField?.RefreshEnableState();
                    }
                    else
                    {
                        // Non-JED use periods - clear date selections
                        ResetField(StartDateField);
                        ResetField(EndDateField);

                        // EndPeriod enabled only for CTD
                        ResetField(EndPeriodField);
                        IsEndPeriodsEnabled = isCtd;
                        if (!isCtd)
                            EndPeriods.Clear();
                        else
                            // This case fires on every interactive Balance Type combo pick
                            // (FieldBinding.ComboValue's setter calls OnFieldDependencyChanged).
                            // Previously only ResetField/IsEndPeriodsEnabled ran here, so
                            // switching to CTD enabled the End Period row but never actually
                            // populated its EndPeriods collection - UpdateEndPeriods() was only
                            // wired up for the Period-changed case, ApplyDefaultSelections, and
                            // formula-param loading, not for this direct BalanceType change.
                            UpdateEndPeriods();
                    }

                    OnPropertyChanged(nameof(IsEndPeriodsEnabled));
                    // Refresh period/date enable states
                    PeriodField?.RefreshEnableState();
                    EndPeriodField?.RefreshEnableState();
                    StartDateField?.RefreshEnableState();
                    EndDateField?.RefreshEnableState();

                    ValidateJournalFields();
                    // Update available currency types depending on whether this is a JED variant.
                    try
                    {
                        UpdateCurrencyTypesForBalanceType(isJED);
                    }
                    catch (Exception ex)
                    {
                        ServiceLocator.Logger?.LogWarn($"UpdateCurrencyTypesForBalanceType failed (non-fatal): {ex.Message}");
                    }

                    // Issue-5: BalanceType=JED/JEDP/JEDU hides Begin/End Balance in Activity.
                    try { UpdateActivitiesForConditions(); }
                    catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"OnFieldDependencyChanged: UpdateActivitiesForConditions (BalanceType) failed (non-fatal): {ex.Message}"); }

                    // Issue-6: BalanceType other than PTD/YTD/QTD/PJTD/CTD hides Budget in Actual Flag.
                    try { UpdateActualFlagsForConditions(); }
                    catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"OnFieldDependencyChanged: UpdateActualFlagsForConditions (BalanceType) failed (non-fatal): {ex.Message}"); }

                    break;

                case FieldBinding.FieldType.Period:
                    // Handle BalanceType → EndPeriod dependency
                    ResetField(EndPeriodField);
                    SelectedPeriod = (PeriodModel)changedField.OwnerViewModel.PeriodField.ComboValue;
                    UpdateEndPeriods();
                    break;
            }
        }
        private void ValidateJournalFields()
        {
            var activityValue = GetFieldValue(ActivityField);
            var balanceTypeValue = GetFieldValue(BalanceTypeField);
            var currencyTypeValue = GetFieldValue(CurrencyTypeField);

            bool IsJournalActivityValid;
            bool IsJournalBalanceTypeValid;
            bool IsJournalCurrencyTypeValid;

            // Validate Activity for Journals
            if (!string.IsNullOrEmpty(activityValue))
            {
                var validActivities = new[] { "DEBIT", "DR", "CREDIT", "CR", "NET" };
                IsJournalActivityValid = validActivities.Any(valid => valid.Equals(activityValue, StringComparison.OrdinalIgnoreCase));
            }
            else
            {
                IsJournalActivityValid = true; // No activity selected, don't block
            }

            // Validate Balance Type for Journals
            if (!string.IsNullOrEmpty(balanceTypeValue))
            {
                var validBalanceTypes = new[] { "PTD", "YTD", "CTD" };
                IsJournalBalanceTypeValid = validBalanceTypes.Any(valid => valid.Equals(balanceTypeValue, StringComparison.OrdinalIgnoreCase));
            }
            else
            {
                IsJournalBalanceTypeValid = true; // No balance type selected, don't block
            }

            if (!string.IsNullOrEmpty(currencyTypeValue))
            {
                var validCurrencyTypes = new[] { "E", "ENTERED", "TOTAL"};
                IsJournalCurrencyTypeValid = validCurrencyTypes.Any(valid => valid.Equals(currencyTypeValue, StringComparison.OrdinalIgnoreCase));
            }
            else
            {
                IsJournalCurrencyTypeValid = true; // No currency type selected, don't block
            }

            if (!IsJournalActivityValid || !IsJournalBalanceTypeValid || !IsJournalCurrencyTypeValid)
            {
                ServiceLocator.Logger?.LogDebug($"ValidateJournalFields: invalid combination - clearing Journal Source/Category (ActivityValid={IsJournalActivityValid}, BalanceTypeValid={IsJournalBalanceTypeValid}, CurrencyTypeValid={IsJournalCurrencyTypeValid}, Activity='{activityValue}', BalanceType='{balanceTypeValue}', CurrencyType='{currencyTypeValue}').");
                ResetField(JournalSourceField);
                ResetField(JournalCategoryField);
                ClearJournalLineAttributes();
            }
            else
            {
                // If all are valid, we can allow the user to select Journal Source and Category
                JournalSourceField.RefreshEnableState();
                JournalCategoryField.RefreshEnableState();
            }
        }
        public void OnRefEditTextChanged(FieldBinding field, string refText)
        {
            ServiceLocator.Logger?.LogDebug($"OnRefEditTextChanged: FieldType={field?.Type}, refText='{refText}'");
            if (field == null)
            {
                ServiceLocator.Logger?.LogWarn("OnRefEditTextChanged: field is null, ignoring ref-edit text change.");
                return;
            }

            if (string.IsNullOrWhiteSpace(refText))
            {
                // Reset if cleared
                ResetField(field);
                return;
            }

            string? rngValue = GetRangeValueSafe(refText, IsDateField(field));
            if (string.IsNullOrWhiteSpace(rngValue))
            {
                ServiceLocator.Logger?.LogWarn($"OnRefEditTextChanged: could not resolve a value from range '{refText}' for field {field?.Type} - field reset.");
                // field was already confirmed non-null by the guard at the top of this
                // method; null-forgiving here just satisfies flow analysis across the
                // intervening GetRangeValueSafe call.
                ResetField(field!);
                return;
            }

            ProcessFieldReference(field, refText, rngValue);
        }

        private void ProcessFieldReference(FieldBinding field, string refText, string? rngValue)
        {
            ServiceLocator.Logger?.LogDebug($"ProcessFieldReference: FieldType={field?.Type}, refText={refText}, rngValue={rngValue}");
            if (field == null)
            {
                ServiceLocator.Logger?.LogWarn("ProcessFieldReference: field is null, cannot resolve a field processor.");
                return;
            }
            var processor = GetFieldProcessor(field.Type);
            processor?.Invoke(field, refText, rngValue);
        }

        private Action<FieldBinding, string, string?>? GetFieldProcessor(FieldBinding.FieldType type)
        {
            return type switch
            {
                FieldBinding.FieldType.Ledger => ProcessLedger,
                FieldBinding.FieldType.Activity => ProcessActivity,
                FieldBinding.FieldType.BalanceType => ProcessBalanceType,
                FieldBinding.FieldType.Period => ProcessPeriod,
                FieldBinding.FieldType.EndPeriod => ProcessEndPeriod,
                FieldBinding.FieldType.StartDate => (f, r, v) => ProcessStartDate(f, r, v),
                FieldBinding.FieldType.EndDate => (f, r, v) => ProcessEndDate(f, r, v),
                FieldBinding.FieldType.Currency => (f, r, v) => ApplyRefHelper(f, Currencies, r, v, (c, v) => c.CurrencyCode.Equals(v, StringComparison.OrdinalIgnoreCase), false),
                FieldBinding.FieldType.CurrencyType => ProcessCurrencyType,
                FieldBinding.FieldType.ActualFlag => (f, r, v) => ApplyRefHelper(f, ActualFlags, r, v, (a, v) => a.Name.Equals(v, StringComparison.OrdinalIgnoreCase) || a.ShortName.Equals(v, StringComparison.OrdinalIgnoreCase), false),
                FieldBinding.FieldType.Budgets => (f, r, v) => ApplyRefHelper(f, Budgets, r, v, (b, v) => b.BudgetName.Equals(v, StringComparison.OrdinalIgnoreCase), false),
                FieldBinding.FieldType.Encumbrances => ProcessEncumbrances,
                FieldBinding.FieldType.JournalSources => (f, r, v) => ApplyRefHelper(f, JournalSources, r, v, (j, v) => j.JeSourceName.Equals(v, StringComparison.OrdinalIgnoreCase) || j.SourceName.Equals(v, StringComparison.OrdinalIgnoreCase), false),
                FieldBinding.FieldType.JournalCategories => (f, r, v) => ApplyRefHelper(f, JournalCategories, r, v, (j, v) => j.JeCategoryName.Equals(v, StringComparison.OrdinalIgnoreCase) || j.CategoryName.Equals(v, StringComparison.OrdinalIgnoreCase), false),
                FieldBinding.FieldType.AccountAssignments => ProcessAccountAssignments,
                _ => null
            };
        }

        private void ProcessLedger(FieldBinding field, string refText, string? rngValue)
        {
            ApplyRefHelper(field, Ledgers, refText, rngValue,
                (l, t) => l.LedgerName.Equals(t, StringComparison.OrdinalIgnoreCase), true);
        }

        private void ProcessActivity(FieldBinding field, string refText, string? rngValue)
        {
            ApplyRefHelper(field, Activities, refText, rngValue,
                (a, t) =>
                {
                    if (a == null || a.ActivityType == null || string.IsNullOrEmpty(a.ActivityType)) return false;
                    var parts = a.ActivityType.Split(':');
                    var left = parts[0];
                    var right = parts.Length > 1 ? parts[1] : "";
                    return left.Equals(t, StringComparison.OrdinalIgnoreCase) || right.Equals(t, StringComparison.OrdinalIgnoreCase);
                }, false);

            ValidateJournalFields();
            // Issue-1: Activity=Begin/End Balance hides JED/JEDP/JEDU in Balance Type.
            try { UpdateBalanceTypesForConditions(); }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"ProcessActivity: UpdateBalanceTypesForConditions failed (non-fatal): {ex.Message}"); }
        }

        private void ProcessBalanceType(FieldBinding field, string refText, string? rngValue)
        {
            ApplyRefHelper(field, BalanceTypes, refText, rngValue,
                (b, t) => b.Name.Equals(t, StringComparison.OrdinalIgnoreCase), false);

            if (!string.Equals(field.ComboValue?.ToString(), "CTD", StringComparison.OrdinalIgnoreCase))
            {
                ResetField(EndPeriodField);
                OnPropertyChanged(nameof(IsEndPeriodsEnabled));
            }

            ValidateJournalFields();
            // Ensure currency types are updated when balance type is set via refedit
            try
            {
                var bt = GetBalanceTypeText();
                var isJED = !string.IsNullOrWhiteSpace(bt) && (
                    bt.Equals("JED", StringComparison.OrdinalIgnoreCase) ||
                    bt.Equals("JEDP", StringComparison.OrdinalIgnoreCase) ||
                    bt.Equals("JEDU", StringComparison.OrdinalIgnoreCase)
                );

                UpdateCurrencyTypesForBalanceType(isJED);
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"ProcessBalanceType: UpdateCurrencyTypesForBalanceType failed (non-fatal): {ex.Message}");
            }

            // Issue-5: BalanceType=JED/JEDP/JEDU hides Begin/End Balance in Activity.
            try { UpdateActivitiesForConditions(); }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"ProcessBalanceType: UpdateActivitiesForConditions failed (non-fatal): {ex.Message}"); }

            // Issue-6: BalanceType other than PTD/YTD/QTD/PJTD/CTD hides Budget in Actual Flag.
            try { UpdateActualFlagsForConditions(); }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"ProcessBalanceType: UpdateActualFlagsForConditions failed (non-fatal): {ex.Message}"); }
        }
        private void ProcessCurrencyType(FieldBinding field, string refText, string? rngValue)
        {
            ApplyRefHelper(field, CurrencyTypes, refText, rngValue,
                (c, v) => c.Name.Equals(v, StringComparison.OrdinalIgnoreCase) || c.ShortName.Equals(v, StringComparison.OrdinalIgnoreCase), false);

            ValidateJournalFields();

            // Issue-2: CurrencyType=Translated/Converted hides JED/JEDP/JEDU in Balance Type.
            try { UpdateBalanceTypesForConditions(); }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"ProcessCurrencyType: UpdateBalanceTypesForConditions failed (non-fatal): {ex.Message}"); }
            // Issue-4: CurrencyType=Translated/Converted/Entered hides Budget in Actual Flag.
            try { UpdateActualFlagsForConditions(); }
            catch (Exception ex) { ServiceLocator.Logger?.LogWarn($"ProcessCurrencyType: UpdateActualFlagsForConditions failed (non-fatal): {ex.Message}"); }
        }

        private void ProcessPeriod(FieldBinding field, string refText, string? rngValue)
        {
            ApplyRefHelper(field, Periods, refText, rngValue,
                (p, t) => p.PeriodName.Equals(t, StringComparison.OrdinalIgnoreCase), false);
            UpdateEndPeriods();
        }

        private void ProcessEndPeriod(FieldBinding field, string refText, string? rngValue)
        {
            if (!IsValidEndPeriodSequence(GetFieldValue(PeriodField), rngValue))
            {
                ShowWarningAction?.Invoke("Please select or reference a Period before selecting End Period.");
                ResetField(field);
                return;
            }

            ApplyRefHelper(field, Periods, refText, rngValue,
                (p, t) => p.PeriodName.Equals(t, StringComparison.OrdinalIgnoreCase), false);
        }

        private bool IsValidEndPeriodSequence(string? periodVal, string? endPeriodValue)
        {
            if (Periods == null)
                return true;

            if (string.IsNullOrWhiteSpace(periodVal) || string.IsNullOrWhiteSpace(endPeriodValue))
                return false;

            // periodVal arrives already resolved to the Period's text value (GetFieldValue
            // resolves any cell reference through Excel before returning it), so it should
            // be matched directly against Periods rather than re-resolved as a range here.
            var startPeriod = Periods?.FirstOrDefault(p => p.PeriodName.Equals(periodVal, StringComparison.OrdinalIgnoreCase));
            var endPeriod = Periods?.FirstOrDefault(p => p.PeriodName.Equals(endPeriodValue, StringComparison.OrdinalIgnoreCase));

            if (startPeriod == null || endPeriod == null)
                return true; // Can't validate without matches, allow

            if (Periods == null)
                return true;

            int startIdx = Periods.IndexOf(startPeriod);
            int endIdx = Periods.IndexOf(endPeriod);

            return startIdx < 0 || endIdx < 0 || endIdx >= startIdx;
        }

        private void ProcessEncumbrances(FieldBinding field, string refText, string? rngValue)
        {
            ApplyRefHelper(EncumbranceField, Encumbrances, refText, rngValue,
                (e, t) => e.EncumbranceType.Equals(t, StringComparison.OrdinalIgnoreCase) ||
                          (int.TryParse(t, out int id) && e.EncumbranceTypeId == id), true);
        }

        private void ClearEncumbranceSelections()
        {
            EncumbranceField.ComboValue = null;
            EncumbranceField.ComboText = null;
            EncumbranceField.RefValue = null;

            if (Encumbrances != null)
            {
                foreach (var encumbrance in Encumbrances)
                {
                    encumbrance.IsSelected = false;
                }
            }

            EncumbranceField.ComboText = string.Empty;
            OnPropertyChanged(nameof(SelectedEncumbrances));
            EncumbranceField.RefreshEnableState();
        }

        // OISR-23022: a number in the referenced cell is a date only for Start Date / End Date; Period and End Period are text period names (e.g. "Jan-24").
        private static bool IsDateField(FieldBinding? field) =>
            field != null && (field.Type == FieldBinding.FieldType.StartDate || field.Type == FieldBinding.FieldType.EndDate);

        private string? GetRangeValueSafe(string refText, bool asDate = false)
        {
            try
            {
                var val = _excelApp?.Range[refText]?.Value2;
                if (val == null)
                    return null;

                // If Excel returns a string, return it directly
                if (val is string s)
                    return s;

                // If Excel returns a DateTime, format to ISO yyyy-MM-dd
                if (val is DateTime dt)
                    return dt.ToString("yyyy-MM-dd");

                // Excel returns dates as doubles (OADate). OISR-23022: only a date-type field reads a number as a
                // date, and only within Excel's date range. Converting every number threw for large values (account
                // codes) - a WARN and a log flush per call, ~170/s while the Balance Configurator was open - and turned
                // small numbers (1110) into dates.
                if (val is double d && asDate && d >= -657435.0 && d < 2958466.0)
                    return DateTime.FromOADate(d).ToString("yyyy-MM-dd");

                // Fallback: attempt to convert to string
                return val.ToString();
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"GetRangeValueSafe: failed to read range '{refText}' (non-fatal): {ex.Message}");
                return null;
            }
        }

        private void ResetField(FieldBinding field)
        {
            if (field == null) return;

            if (field.Type == FieldBinding.FieldType.Ledger && field.ComboValue is GenericLedgerModel)
            {
                if (Ledgers != null)
                {
                    foreach (var ledgerItem in Ledgers)
                    {
                        ledgerItem.IsSelected = false;
                    }
                }
            }

            if (field.Type == FieldBinding.FieldType.Encumbrances && field.ComboValue is IEnumerable<EncumbranceModel>)
            {
                if (Encumbrances != null)
                {
                    foreach (var encumbrance in Encumbrances)
                    {
                        encumbrance.IsSelected = false;
                    }
                }
            }

            // Clear core field tokens
            field.RefValue = null;
            field.ComboText = null;
            field.ComboValue = null;

            // Clear any related selected properties so UI controls (DatePickers, Period selection) reflect the reset
            try
            {
                switch (field.Type)
                {
                    case FieldBinding.FieldType.StartDate:
                        StartDateSelected = null;
                        // Also clear combo tokens already done above
                        break;
                    case FieldBinding.FieldType.EndDate:
                        EndDateSelected = null;
                        break;
                    case FieldBinding.FieldType.Period:
                        // Clear selected period and update end periods
                        SelectedPeriod = null!;
                        UpdateEndPeriods();
                        // Reset EndPeriod as well
                        if (EndPeriodField != null)
                        {
                            EndPeriodField.ComboValue = null;
                            EndPeriodField.ComboText = null;
                            EndPeriodField.RefValue = null;
                        }
                        IsEndPeriodsEnabled = false;
                        OnPropertyChanged(nameof(IsEndPeriodsEnabled));
                        break;
                    case FieldBinding.FieldType.EndPeriod:
                        // Nothing extra beyond clearing combo/ref
                        break;
                    case FieldBinding.FieldType.Ledger:
                        // Ensure all ledger selections cleared
                        try
                        {
                            if (Ledgers != null)
                            {
                                foreach (var led in Ledgers)
                                    led.IsSelected = false;
                            }
                        }
                        catch (Exception ex)
                        {
                            ServiceLocator.Logger?.LogWarn($"ResetField: failed to clear ledger selections (non-fatal): {ex.Message}");
                        }
                        break;
                    case FieldBinding.FieldType.Encumbrances:
                        // Ensure encumbrance selections cleared
                        try
                        {
                            if (Encumbrances != null)
                            {
                                foreach (var enc in Encumbrances)
                                    enc.IsSelected = false;
                            }
                        }
                        catch (Exception ex)
                        {
                            ServiceLocator.Logger?.LogWarn($"ResetField: failed to clear encumbrance selections (non-fatal): {ex.Message}");
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"ResetField: failed to clear dependent state for {field.Type}: {ex.Message}");
            }

            // Refresh enable state for this field and any related fields so UI enables are updated
            field.RefreshEnableState();
            try { StartDateField?.RefreshEnableState(); }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"ResetField: failed to refresh StartDateField enable state (non-fatal): {ex.Message}");
            }
            try { EndDateField?.RefreshEnableState(); }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"ResetField: failed to refresh EndDateField enable state (non-fatal): {ex.Message}");
            }
            try { PeriodField?.RefreshEnableState(); }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"ResetField: failed to refresh PeriodField enable state (non-fatal): {ex.Message}");
            }
            try { EndPeriodField?.RefreshEnableState(); }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"ResetField: failed to refresh EndPeriodField enable state (non-fatal): {ex.Message}");
            }
        }

        // Update CurrencyTypes collection based on whether BalanceType is a JED variant,
        // further restricted to Total-only when Actual Flag is Budget. Budget takes
        // precedence over the JED-based list (a Budget row only ever reports a single
        // Total figure - Entered/Translated/Converted don't apply to it - so this
        // overrides isJED entirely rather than combining with it). Clears the field
        // binding if the currently selected currency type is no longer allowed. Ported
        // from FinalWorkingCode's identical GLConfiguratorViewModel.cs.
        private void UpdateCurrencyTypesForBalanceType(bool isJED)
        {
            var actualFlag = GetFieldValue(ActualFlagField);
            bool isBudget = !string.IsNullOrEmpty(actualFlag) &&
                (actualFlag.Equals(Budget, StringComparison.OrdinalIgnoreCase) || actualFlag.Equals("B", StringComparison.OrdinalIgnoreCase));

            try
            {
                // Ensure operation runs on UI thread
                _dispatcher.InvokeAsync(() =>
                {
                    if (CurrencyTypes == null)
                        CurrencyTypes = new System.Collections.ObjectModel.ObservableCollection<CurrencyTypeModel>();

                    CurrencyTypes.Clear();

                    if (isBudget)
                    {
                        CurrencyTypes.Add(new CurrencyTypeModel { Name = AppConstants.CurrencyTypeTotal, ShortName = AppConstants.CurrencyTypeTotal });

                        // If current currency type isn't Total, clear it
                        var current = GetFieldValue(CurrencyTypeField);
                        if (!string.IsNullOrWhiteSpace(current) && !current.Equals(AppConstants.CurrencyTypeTotal, StringComparison.OrdinalIgnoreCase))
                        {
                            ResetField(CurrencyTypeField);
                        }
                    }
                    else if (isJED)
                    {
                        CurrencyTypes.Add(new CurrencyTypeModel { Name = "Total", ShortName = "Total" });
                        CurrencyTypes.Add(new CurrencyTypeModel { Name = "Entered", ShortName = "E" });

                        // If current currency type is not allowed for JED, clear it
                        var current = GetFieldValue(CurrencyTypeField);
                        if (!string.IsNullOrWhiteSpace(current))
                        {
                            var allowed = new[] { "Total", "Entered", "E" };
                            if (!allowed.Any(a => a.Equals(current, StringComparison.OrdinalIgnoreCase)))
                            {
                                ResetField(CurrencyTypeField);
                            }
                        }
                    }
                    else
                    {
                        CurrencyTypes.Add(new CurrencyTypeModel { Name = "Total", ShortName = "Total" });
                        CurrencyTypes.Add(new CurrencyTypeModel { Name = "Entered", ShortName = "E" });
                        CurrencyTypes.Add(new CurrencyTypeModel { Name = "Translated", ShortName = "T" });
                        CurrencyTypes.Add(new CurrencyTypeModel { Name = "Converted", ShortName = "C" });
                    }

                    OnPropertyChanged(nameof(CurrencyTypes));
                    CurrencyTypeField?.RefreshEnableState();
                });
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"UpdateCurrencyTypesForBalanceType: failed (non-fatal): isJED={isJED}, isBudget={isBudget}: {ex.Message}");
            }
        }

        // ===== Cross-field conditional LOV helpers (Activity/BalanceType/CurrencyType/ActualFlag) =====
        // Ported from FinalWorkingCode's identical GLConfiguratorViewModel.cs. Ledger's real
        // ACTIVITY table stores "BB:BEGIN_BALANCE"/"EB:END_BALANCE" (confirmed against the
        // FinalWorkingCode local SQLite cache and GLSenseExcelFunctions.Designer.cs's own
        // parameter description "DEBIT, CREDIT, NET, BEGIN_BALANCE and END_BALANCE") - so
        // ShortName is "BB"/"EB" and DisplayName is "BEGIN_BALANCE"/"END_BALANCE". Checking
        // both mirrors this file's existing multi-variant string checks (e.g.
        // ValidateJournalFields' validCurrencyTypes above).
        private bool IsActivityBeginOrEndBalance()
        {
            var t = GetFieldValue(ActivityField).Trim();
            if (string.IsNullOrWhiteSpace(t)) return false;
            return t.Equals("BB", StringComparison.OrdinalIgnoreCase) ||
                   t.Equals("EB", StringComparison.OrdinalIgnoreCase) ||
                   t.Equals("BEGIN_BALANCE", StringComparison.OrdinalIgnoreCase) ||
                   t.Equals("END_BALANCE", StringComparison.OrdinalIgnoreCase);
        }

        private bool IsCurrencyTypeTranslatedOrConverted()
        {
            var t = GetFieldValue(CurrencyTypeField).Trim();
            if (string.IsNullOrWhiteSpace(t)) return false;
            return t.Equals("Translated", StringComparison.OrdinalIgnoreCase) ||
                   t.Equals("T", StringComparison.OrdinalIgnoreCase) ||
                   t.Equals("Converted", StringComparison.OrdinalIgnoreCase) ||
                   t.Equals("C", StringComparison.OrdinalIgnoreCase);
        }

        private bool IsCurrencyTypeTranslatedConvertedOrEntered()
        {
            if (IsCurrencyTypeTranslatedOrConverted()) return true;
            var t = GetFieldValue(CurrencyTypeField).Trim();
            if (string.IsNullOrWhiteSpace(t)) return false;
            return t.Equals(AppConstants.CurrencyTypeEntered, StringComparison.OrdinalIgnoreCase) ||
                   t.Equals("E", StringComparison.OrdinalIgnoreCase);
        }

        // Budget is supported for PTD/YTD/QTD/PJTD/CTD Balance Types. An empty/unselected
        // Balance Type is treated as supported so this doesn't restrict the Actual Flag LOV
        // before the user has actually picked an unsupported Balance Type.
        private bool IsBalanceTypeUnsupportedForBudget()
        {
            var bt = GetBalanceTypeText();
            if (string.IsNullOrWhiteSpace(bt)) return false;
            var budgetSupportedTypes = new[] { AppConstants.BalanceTypePTD, AppConstants.BalanceTypeYTD, "QTD", "PJTD", AppConstants.BalanceTypeCTD };
            return !budgetSupportedTypes.Any(v => v.Equals(bt, StringComparison.OrdinalIgnoreCase));
        }

        private bool IsActualFlagBudget()
        {
            var t = GetFieldValue(ActualFlagField).Trim();
            if (string.IsNullOrWhiteSpace(t)) return false;
            return t.Equals(Budget, StringComparison.OrdinalIgnoreCase) ||
                   t.Equals("B", StringComparison.OrdinalIgnoreCase);
        }

        private bool IsBalanceTypeJedGroup()
        {
            var bt = GetBalanceTypeText();
            return !string.IsNullOrWhiteSpace(bt) && (
                bt.Equals(AppConstants.BalanceTypeJED, StringComparison.OrdinalIgnoreCase) ||
                bt.Equals(AppConstants.BalanceTypeJEDP, StringComparison.OrdinalIgnoreCase) ||
                bt.Equals(AppConstants.BalanceTypeJEDU, StringComparison.OrdinalIgnoreCase));
        }

        // Issue-1/2/3: Balance Type excludes JED/JEDP/JEDU whenever Activity is Begin/End
        // Balance, Currency Type is Translated/Converted, or Actual Flag is Budget. Clears
        // BalanceTypeField if its current value is no longer in the rebuilt list.
        //
        // Uses synchronous _dispatcher.Invoke (not InvokeAsync/fire-and-forget): callers such
        // as ApplyDefaultSelections() read BalanceTypes immediately afterward and need the
        // rebuilt list to already be in place, not merely queued - see
        // UpdateActivitiesForConditions()'s comment for the exact bug this avoids
        // (FinalWorkingCode hit it for Activities specifically).
        private void UpdateBalanceTypesForConditions()
        {
            bool hideJed = IsActivityBeginOrEndBalance() || IsCurrencyTypeTranslatedOrConverted() || IsActualFlagBudget();
            try
            {
                _dispatcher.Invoke(() =>
                {
                    if (BalanceTypes == null)
                        BalanceTypes = new ObservableCollection<BalanceTypeModel>();

                    BalanceTypes.Clear();
                    BalanceTypes.Add(new BalanceTypeModel { Name = AppConstants.BalanceTypePTD });
                    BalanceTypes.Add(new BalanceTypeModel { Name = AppConstants.BalanceTypeYTD });
                    BalanceTypes.Add(new BalanceTypeModel { Name = "QTD" });
                    BalanceTypes.Add(new BalanceTypeModel { Name = "PJTD" });
                    BalanceTypes.Add(new BalanceTypeModel { Name = AppConstants.BalanceTypeCTD });
                    if (!hideJed)
                    {
                        BalanceTypes.Add(new BalanceTypeModel { Name = AppConstants.BalanceTypeJED });
                        BalanceTypes.Add(new BalanceTypeModel { Name = AppConstants.BalanceTypeJEDP });
                        BalanceTypes.Add(new BalanceTypeModel { Name = AppConstants.BalanceTypeJEDU });
                    }

                    var current = GetFieldValue(BalanceTypeField);
                    if (!string.IsNullOrWhiteSpace(current) &&
                        !BalanceTypes.Any(b => b.Name.Equals(current, StringComparison.OrdinalIgnoreCase)))
                    {
                        ResetField(BalanceTypeField);
                    }

                    OnPropertyChanged(nameof(BalanceTypes));
                    BalanceTypeField?.RefreshEnableState();
                });
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"UpdateBalanceTypesForConditions: failed (non-fatal). hideJed={hideJed}: {ex.Message}");
            }
        }

        // Issue-4: Actual Flag excludes Budget whenever Currency Type is
        // Translated/Converted/Entered.
        // Issue-6: Actual Flag also excludes Budget whenever Balance Type is anything other
        // than PTD/YTD/QTD/PJTD (CTD/JED/JEDP/JEDU) - Budget balances aren't supported for
        // those. Clears ActualFlagField if its current value is no longer in the rebuilt list
        // (ResetField naturally re-runs the existing OnFieldDependencyChanged ActualFlag
        // cascade - IsBudgetEnabled/BudgetField/etc.).
        private void UpdateActualFlagsForConditions()
        {
            bool hideBudget = IsCurrencyTypeTranslatedConvertedOrEntered() || IsBalanceTypeUnsupportedForBudget();
            try
            {
                _dispatcher.Invoke(() =>
                {
                    if (ActualFlags == null)
                        ActualFlags = new ObservableCollection<ActualFlagsModel>();

                    ActualFlags.Clear();
                    ActualFlags.Add(new ActualFlagsModel { Name = AppConstants.ActivityFlagActual, ShortName = "A" });
                    if (!hideBudget)
                        ActualFlags.Add(new ActualFlagsModel { Name = Budget, ShortName = "B" });
                    ActualFlags.Add(new ActualFlagsModel { Name = Encumbrance, ShortName = "E" });
                    ActualFlags.Add(new ActualFlagsModel { Name = AE, ShortName = AppConstants.ActualEncumbranceShort });

                    var current = GetFieldValue(ActualFlagField);
                    if (!string.IsNullOrWhiteSpace(current) &&
                        !ActualFlags.Any(a => a.Name.Equals(current, StringComparison.OrdinalIgnoreCase) || a.ShortName.Equals(current, StringComparison.OrdinalIgnoreCase)))
                    {
                        ResetField(ActualFlagField);
                    }

                    OnPropertyChanged(nameof(ActualFlags));
                    ActualFlagField?.RefreshEnableState();
                });
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"UpdateActualFlagsForConditions: failed (non-fatal). hideBudget={hideBudget}: {ex.Message}");
            }
        }

        // Issue-5: Activity excludes Begin/End Balance whenever Balance Type is a JED
        // variant. Rebuilds the publicly-bound Activities collection as a filtered view
        // over the master _allActivities list. Clears ActivityField if its current value is
        // no longer in the rebuilt list.
        //
        // Uses synchronous _dispatcher.Invoke, not fire-and-forget InvokeAsync: an earlier
        // version of this fix (FinalWorkingCode) used InvokeAsync here, which only queued
        // the rebuild instead of completing it - since UpdateUIAsync calls this method and
        // then ApplyDefaultSelections() immediately reads Activities.FirstOrDefault(NET)
        // right after, the queued rebuild hadn't run yet and Activity silently defaulted to
        // nothing on first open. Invoke (synchronous) fixes that at the source here.
        private void UpdateActivitiesForConditions()
        {
            bool hideBeginEnd = IsBalanceTypeJedGroup();
            try
            {
                _dispatcher.Invoke(() =>
                {
                    if (Activities == null)
                        Activities = new ObservableCollection<ActivityModel>();

                    Activities.Clear();
                    foreach (var a in _allActivities ?? new ObservableCollection<ActivityModel>())
                    {
                        if (hideBeginEnd && IsBeginOrEndBalanceActivity(a))
                            continue;
                        Activities.Add(a);
                    }

                    var current = GetFieldValue(ActivityField);
                    if (!string.IsNullOrWhiteSpace(current) &&
                        !Activities.Any(a => (a.ShortName?.Equals(current, StringComparison.OrdinalIgnoreCase) ?? false) ||
                                              (a.DisplayName?.Equals(current, StringComparison.OrdinalIgnoreCase) ?? false)))
                    {
                        ResetField(ActivityField);
                    }

                    OnPropertyChanged(nameof(Activities));
                    ActivityField?.RefreshEnableState();
                });
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"UpdateActivitiesForConditions: failed (non-fatal). hideBeginEnd={hideBeginEnd}: {ex.Message}");
            }
        }

        private static bool IsBeginOrEndBalanceActivity(ActivityModel a)
        {
            if (a == null) return false;
            return (a.ShortName?.Equals("BB", StringComparison.OrdinalIgnoreCase) ?? false) ||
                   (a.ShortName?.Equals("EB", StringComparison.OrdinalIgnoreCase) ?? false) ||
                   (a.DisplayName?.Equals("BEGIN_BALANCE", StringComparison.OrdinalIgnoreCase) ?? false) ||
                   (a.DisplayName?.Equals("END_BALANCE", StringComparison.OrdinalIgnoreCase) ?? false);
        }

        private static void ApplyRefHelper<T>(
                FieldBinding field,
                IEnumerable<T> collection,
                string refText, string? rngValue,
                RefMatch<T> matchFunc,
                bool isMultiSelect = false) where T : class
        {
            if (collection == null) return;

            if (isMultiSelect)
            {
                // Split input (e.g. Ledger1;Ledger2)
                var parts = rngValue?.Split(';').Select(p => p.Trim())
                    .Where(p => !string.IsNullOrEmpty(p)).ToList() ?? new List<string>();

                // Track which parts exist in collection
                var existingParts = new List<string>();

                foreach (var item in collection)
                {
                    var prop = item.GetType().GetProperty("IsSelected");
                    if (prop != null)
                    {
                        // Check if this item matches any part
                        var matchedPart = parts.FirstOrDefault(part => matchFunc(item, part));
                        bool isMatched = matchedPart != null;
                        prop.SetValue(item, isMatched);

                        // If matched, add the original part value to existingParts
                        if (isMatched && matchedPart != null)
                        {
                            existingParts.Add(matchedPart);
                        }
                    }
                }

                field.RefValue = refText;

                // Set ComboValue based on existing parts
                field.ComboValue = existingParts.Any()
                    ? string.Join(";", existingParts)
                    : null;
                field.ComboText = existingParts.Any()
                    ? string.Join(";", existingParts)
                    : null;
            }
            else
            {
                var match = collection?.FirstOrDefault(m => matchFunc(m, rngValue ?? string.Empty));
                field.RefValue = refText;
                if (match != null)
                {
                    field.ComboValue = match;
                }
                else
                {
                    field.ComboValue = default;
                }
            }
        }

        public void UpdateParameterSummary()
        {
            // Prevent re-entrant updates that can cause recursive PropertyChanged
            // calls and lead to StackOverflowException. If an update is already
            // in progress, skip this invocation.
            if (_isUpdatingParameterSummary)
            {
                ServiceLocator.Logger?.LogDebug("UpdateParameterSummary: re-entrant call skipped (update already in progress).");
                return;
            }

            try
            {
                _isUpdatingParameterSummary = true;

                var fieldValues = CollectAllFieldValues();
                // Not logged: this is the data the user already sees rendered live in
                // the parameter summary text on the window itself, so logging it here
                // too was pure duplication of what's already visible on screen.
                // (Matches the same removal in FinalWorkingCode's
                // GLConfiguratorViewModel.cs, made there first after log review.)

                // Use existing FlowDocument instance to avoid re-assigning the
                // document property (which can trigger bindings and layout).
                var doc = ParameterDisplayText ?? CreateFormattedDocument();

                // Ensure basic formatting is applied. Right padding deliberately larger
                // than the other 3 sides - the parameter summary text was rendering right
                // up against (and visually appearing to run past) the RichTextBox's own
                // right edge, confirmed via screenshots even after widening the whole pane
                // 10-25px, so the extra buffer is applied here directly rather than relying
                // on the pane's own outer width.
                doc.PagePadding = new Thickness(4, 4, 14, 4);
                doc.TextAlignment = TextAlignment.Left;
                doc.FontSize = 11;
                doc.FontFamily = new FontFamily("Segoe UI");

                var blueBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString(AppConstants.GLAccentHex));
                var blackBrush = Brushes.Black;

                // Create the main paragraph
                var paragraph = new Paragraph
                {
                    Margin = new Thickness(0),
                    LineHeight = 18, // Consistent line height
                    TextAlignment = TextAlignment.Left
                };

                // Format each parameter with proper spacing
                for (int i = 0; i < fieldValues.Count; i++)
                {
                    var kvp = fieldValues.ElementAt(i);

                    // Add comma and space for all except first item
                    if (i > 0)
                    {
                        paragraph.Inlines.Add(new Run(", ") { Foreground = blackBrush, FontSize = 11 });
                    }

                    // Add parameter name in black
                    paragraph.Inlines.Add(new Run(kvp.Key) { Foreground = blackBrush, FontSize = 11, FontWeight = FontWeights.Normal });

                    // Add equals sign and space
                    paragraph.Inlines.Add(new Run(" = ") { Foreground = blackBrush, FontSize = 11 });

                    // Add quoted value in blue
                    paragraph.Inlines.Add(new Run($"\"{kvp.Value}\"") { Foreground = blueBrush, FontSize = 11 });
                }

                // Add final period
                paragraph.Inlines.Add(new Run(".") { Foreground = blackBrush, FontSize = 11 });

                // Replace blocks on existing document instead of assigning new instance
                try
                {
                    doc.Blocks.Clear();
                    doc.Blocks.Add(paragraph);
                }
                catch (Exception ex)
                {
                    ServiceLocator.Logger?.LogWarn($"UpdateParameterSummary: failed to update FlowDocument blocks: {ex.Message}");
                }

                // Ensure ParameterDisplayText points to the current doc instance.
                if (!ReferenceEquals(ParameterDisplayText, doc))
                {
                    ParameterDisplayText = doc;
                }
            }
            finally
            {
                _isUpdatingParameterSummary = false;
            }
        }

        private static FlowDocument CreateFormattedDocument()
        {
            return new FlowDocument
            {
                PagePadding = new Thickness(4, 4, 4, 4),
                ColumnWidth = double.PositiveInfinity,
                TextAlignment = TextAlignment.Left,
                FontSize = 11,
                FontFamily = new FontFamily("Segoe UI"),
                IsOptimalParagraphEnabled = true,
                IsHyphenationEnabled = false
            };
        }

        private Dictionary<string, string> CollectAllFieldValues()
        {
            var values = new Dictionary<string, string>();

            values["Change Sign"] = IsSignChecked ? "True" : "False";
            values["Ledger"] = GetFieldValue(LedgerField);
            values["Activity"] = GetFieldValue(ActivityField);
            values["Balance Type"] = GetFieldValue(BalanceTypeField);
            // Period handling: always expose a single key "Periods". Prefer references, then values.
            var btType = BalanceTypeField?.ComboValue?.ToString() ?? string.Empty;
            string periodsValue = string.Empty;
            bool isJED = !string.IsNullOrWhiteSpace(btType) && (
                btType.Equals("JED", StringComparison.OrdinalIgnoreCase) ||
                btType.Equals("JEDP", StringComparison.OrdinalIgnoreCase) ||
                btType.Equals("JEDU", StringComparison.OrdinalIgnoreCase));

            // NOTE: this "Periods" token is the one summary value with its own explicit
            // "prefer references, then values" contract (FormatSummaryToken's own comment,
            // just below) - it needs the RAW reference (GetFormulaFieldValue), not
            // GetFieldValue's resolved value, or FormatSummaryToken's own IsRealRange check
            // would never see a reference to prefer in the first place. Every other field in
            // this summary intentionally shows GetFieldValue's resolved value (this panel is
            // a read-only preview of current values, not the formula itself).
            if (isJED)
            {
                var startRaw = GetFormulaFieldValue(StartDateField);
                var endRaw = GetFormulaFieldValue(EndDateField);
                periodsValue = FormatSummaryToken(startRaw) + "~" + FormatSummaryToken(endRaw);
            }
            else if (!string.IsNullOrWhiteSpace(btType) && btType.Equals("CTD", StringComparison.OrdinalIgnoreCase))
            {
                var periodRaw = GetFormulaFieldValue(PeriodField);
                var endPeriodRaw = GetFormulaFieldValue(EndPeriodField);
                periodsValue = FormatSummaryToken(periodRaw) + "~" + FormatSummaryToken(endPeriodRaw);
            }
            else
            {
                periodsValue = FormatSummaryToken(GetFormulaFieldValue(PeriodField));
            }

            values["Periods"] = periodsValue;
            values["Currency"] = GetFieldValue(CurrencyField);
            values["Currency Type"] = GetFieldValue(CurrencyTypeField);
            values["Actual Flag"] = GetFieldValue(ActualFlagField);
            AddConditionalBudgetEncumbrance(values);
            values["Journal Source"] = GetFieldValue(JournalSourceField);
            values["Journal Category"] = GetFieldValue(JournalCategoryField);
            if (IsJournalValidationSatisfied() && (!string.IsNullOrWhiteSpace(JournalLineAttributeRef) || !string.IsNullOrWhiteSpace(JournalLineAttributeText)))
                values["Journal Line Attributes"] = JournalLineAttributeFilter.ToFormulaArgument(JournalLineAttributeText, JournalLineAttributeRef);

            // Conditional fields
            AddAccountSegments(values);

            return values;
        }

        private void AddConditionalBudgetEncumbrance(Dictionary<string, string> values)
        {
            var afType = GetActualFlagType();
            if (string.IsNullOrWhiteSpace(afType)) return;

            switch (afType)
            {
                case Budget:
                case "B":
                    values[Budget] = GetFieldValue(BudgetField);
                    break;

                case Encumbrance:
                case "E":
                case AE:
                case "A+E":
                    var encVal = GetFieldValue(EncumbranceField) ?? "";
                    // Only collect value for summary — do NOT mutate field state here.
                    // Mutating field properties while building the summary can cause
                    // recursive PropertyChanged notifications and lead to stack
                    // overflow. Keep UpdateParameterSummary read-only.
                    values[Encumbrance] = encVal;
                    break;
            }
        }

        private void AddConditionalBalanceType(Dictionary<string, string> values)
        {
            var btType = BalanceTypeField?.ComboValue?.ToString() ?? string.Empty;

            if (!string.IsNullOrWhiteSpace(btType))
            {
                if (btType.Equals("JED", StringComparison.OrdinalIgnoreCase) ||
                    btType.Equals("JEDP", StringComparison.OrdinalIgnoreCase) ||
                    btType.Equals("JEDU", StringComparison.OrdinalIgnoreCase))
                {
                    // Show StartDate~EndDate for JED variants
                    var startDate = GetFieldValue(StartDateField);
                    var endDate = GetFieldValue(EndDateField);
                    if (!string.IsNullOrWhiteSpace(startDate) && !string.IsNullOrWhiteSpace(endDate))
                    {
                        values["Date Range"] = $"{startDate}~{endDate}";
                    }
                }
                else if (btType.Equals("CTD", StringComparison.OrdinalIgnoreCase))
                {
                    values["End Period"] = GetFieldValue(EndPeriodField);
                }
            }
        }

        private void AddAccountSegments(Dictionary<string, string> values)
        {
            string accountVal = GetResolvedAccountAssignmentValue();

            string[] segments;

            if (string.IsNullOrWhiteSpace(accountVal))
            {
                segments = new string[ConfiguratorSegments.Count];
            }
            else
            {
                segments = accountVal.Split(new[] { ';' }, StringSplitOptions.None);
            }

            for (int i = 0; i < ConfiguratorSegments.Count; i++)
            {
                string segmentValue = i < segments.Length && !string.IsNullOrWhiteSpace(segments[i])
                    ? segments[i].Replace("\"", "")
                    : "";
                values[ConfiguratorSegments[i].SegmentName] = segmentValue;
            }
        }

        // Captures one field's current state the same way GetFormulaFieldValue already
        // resolves it for formula-building: Reference wins outright when present.
        private (string? Combo, string? Ref) CaptureField(FieldBinding field)
        {
            if (field == null) return (null, null);

            if (!string.IsNullOrWhiteSpace(field.RefValue))
                return (null, field.RefValue);

            var comboText = GetFieldValue(field);
            return (string.IsNullOrWhiteSpace(comboText) ? null : comboText, null);
        }

        private SavedBalanceConfig CaptureCurrentAsSavedConfig(string configName)
        {
            var (ledgerCombo, ledgerRef) = CaptureField(LedgerField);
            var (activityCombo, activityRef) = CaptureField(ActivityField);
            var (btCombo, btRef) = CaptureField(BalanceTypeField);
            var (periodCombo, periodRef) = CaptureField(PeriodField);
            var (endPeriodCombo, endPeriodRef) = CaptureField(EndPeriodField);
            var (startDateCombo, startDateRef) = CaptureField(StartDateField);
            var (endDateCombo, endDateRef) = CaptureField(EndDateField);
            var (currencyCombo, currencyRef) = CaptureField(CurrencyField);
            var (currencyTypeCombo, currencyTypeRef) = CaptureField(CurrencyTypeField);
            var (actualFlagCombo, actualFlagRef) = CaptureField(ActualFlagField);
            var (budgetCombo, budgetRef) = CaptureField(BudgetField);
            var (encumbranceCombo, encumbranceRef) = CaptureField(EncumbranceField);
            var (journalSourceCombo, journalSourceRef) = CaptureField(JournalSourceField);
            var (journalCategoryCombo, journalCategoryRef) = CaptureField(JournalCategoryField);
            var (accountCombo, accountRef) = CaptureField(AccountAssignmentField);

            return new SavedBalanceConfig
            {
                ConfigName = configName,
                LedgerCombo = ledgerCombo,
                LedgerRef = ledgerRef,
                ActivityCombo = activityCombo,
                ActivityRef = activityRef,
                BalanceTypeCombo = btCombo,
                BalanceTypeRef = btRef,
                PeriodCombo = periodCombo,
                PeriodRef = periodRef,
                EndPeriodCombo = endPeriodCombo,
                EndPeriodRef = endPeriodRef,
                StartDateCombo = startDateCombo,
                StartDateRef = startDateRef,
                EndDateCombo = endDateCombo,
                EndDateRef = endDateRef,
                CurrencyCombo = currencyCombo,
                CurrencyRef = currencyRef,
                CurrencyTypeCombo = currencyTypeCombo,
                CurrencyTypeRef = currencyTypeRef,
                ActualFlagCombo = actualFlagCombo,
                ActualFlagRef = actualFlagRef,
                BudgetCombo = budgetCombo,
                BudgetRef = budgetRef,
                EncumbranceCombo = encumbranceCombo,
                EncumbranceRef = encumbranceRef,
                JournalSourceCombo = journalSourceCombo,
                JournalSourceRef = journalSourceRef,
                JournalCategoryCombo = journalCategoryCombo,
                JournalCategoryRef = journalCategoryRef,
                AccountAssignmentCombo = accountCombo,
                AccountAssignmentRef = accountRef,
                IsSignChecked = IsSignChecked,
                FactorText = string.IsNullOrWhiteSpace(FactorText) ? "1" : FactorText,
                IsZeroesChecked = IsZeroesChecked
            };
        }

        private void PersistSavedConfigurations()
        {
            var cube = AppState.Instance.SelectedCube;
            if (cube == null)
            {
                ServiceLocator.Logger?.LogWarn("GLConfiguratorViewModel.PersistSavedConfigurations: no cube selected, cannot persist.");
                return;
            }

            var workbookForSave = ExcelApp?.ActiveWorkbook;
            if (workbookForSave == null)
            {
                ServiceLocator.Logger?.LogWarn("GLConfiguratorViewModel.PersistSavedConfigurations: no active workbook, cannot persist.");
                return;
            }

            BalanceConfigXmlStore.Save(workbookForSave, cube.CubeId, cube.CubeName, new List<SavedBalanceConfig>(SavedConfigurations));
        }

        public const int MaxSavedConfigNameLength = 32;

        /// <summary>
        /// Saves the current field selections as a new named configuration for the current
        /// cube. Returns false (and raises ShowWarningAction) if the name is blank, longer
        /// than MaxSavedConfigNameLength, or already used by another saved configuration for
        /// this cube.
        /// </summary>
        public Task<bool> SaveNewConfigurationAsync(string name)
        {
            var trimmedName = (name ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(trimmedName))
            {
                ShowWarningAction?.Invoke("Please enter a name for the saved configuration.");
                return Task.FromResult(false);
            }

            if (trimmedName.Length > MaxSavedConfigNameLength)
            {
                ShowWarningAction?.Invoke($"Configuration name cannot exceed {MaxSavedConfigNameLength} characters.");
                return Task.FromResult(false);
            }

            bool nameExists = SavedConfigurations.Any(c =>
                string.Equals(c.ConfigName, trimmedName, StringComparison.OrdinalIgnoreCase));

            if (nameExists)
            {
                ShowWarningAction?.Invoke($"A saved configuration named \"{trimmedName}\" already exists for this cube. Choose a different name.");
                return Task.FromResult(false);
            }

            var newConfig = CaptureCurrentAsSavedConfig(trimmedName);
            SavedConfigurations.Add(newConfig);
            PersistSavedConfigurations();
            _suppressNextSelectionLoad = true;
            SelectedSavedConfig = newConfig;

            ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.SaveNewConfigurationAsync: saved '{trimmedName}'.");
            return Task.FromResult(true);
        }

        /// <summary>
        /// Overwrites SelectedSavedConfig's stored values with the current field selections.
        /// Name is unchanged. No-op (with a warning) if nothing is selected.
        /// </summary>
        public Task UpdateSelectedConfigurationAsync()
        {
            if (SelectedSavedConfig == null)
            {
                ShowWarningAction?.Invoke("Select a saved configuration to update first.");
                return Task.CompletedTask;
            }

            var index = SavedConfigurations.IndexOf(SelectedSavedConfig);
            if (index < 0)
            {
                ServiceLocator.Logger?.LogWarn("GLConfiguratorViewModel.UpdateSelectedConfigurationAsync: selected configuration no longer present in the list.");
                return Task.CompletedTask;
            }

            var updated = CaptureCurrentAsSavedConfig(SelectedSavedConfig.ConfigName);
            SavedConfigurations[index] = updated;
            PersistSavedConfigurations();
            _suppressNextSelectionLoad = true;
            SelectedSavedConfig = updated;

            ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.UpdateSelectedConfigurationAsync: updated '{updated.ConfigName}'.");
            return Task.CompletedTask;
        }

        /// <summary>
        /// Removes SelectedSavedConfig from the list and persists the change. Confirmation
        /// (are you sure?) is the View's responsibility (GLBalanceConfigurator.xaml.cs) - this
        /// method performs the delete unconditionally once invoked. No-op if nothing selected.
        /// </summary>
        public Task DeleteSelectedConfigurationAsync()
        {
            if (SelectedSavedConfig == null)
            {
                ShowWarningAction?.Invoke("Select a saved configuration to delete first.");
                return Task.CompletedTask;
            }

            var removedName = SelectedSavedConfig.ConfigName;
            SavedConfigurations.Remove(SelectedSavedConfig);
            // Deliberately NOT suppressed: deleting the active selection is meant to behave
            // exactly like clearing the combo text (Vm_PropertyChanged's null branch) - fall
            // back to whatever the active cell says now (its formula params, or real defaults
            // if there's no formula or it's not a single-GetBalance one).
            SelectedSavedConfig = null;
            PersistSavedConfigurations();

            ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.DeleteSelectedConfigurationAsync: deleted '{removedName}'.");
            return Task.CompletedTask;
        }

        // Mirrors ProcessLedgerFieldAsync/ProcessFieldAsync's own arg-vs-value split: when a
        // reference was saved, the FORMULA-ARGUMENT slot is the raw reference text (so
        // downstream Process* methods recognize it as live via ExcelRangeHelper.IsRealRange),
        // and the VALUE slot is that reference's CURRENT resolved value - re-read from Excel
        // now, never a frozen value from save time, since the whole point of preserving a
        // reference is that it stays live. When a literal was saved, both slots are the same
        // plain text (IsRealRange on it is false, so Process* naturally treats it as
        // ComboValue-mode - exactly like today's "read an existing formula with a literal
        // argument" path).
        private (string Arg, string Val) ResolveSavedField(string? combo, string? refValue, bool asDate = false)
        {
            if (refValue is not null && refValue.Trim().Length > 0)
            {
                var resolved = GetRangeValueSafe(refValue, asDate) ?? string.Empty;
                return (refValue, resolved);
            }

            var literal = combo ?? string.Empty;
            return (literal, literal);
        }

        /// <summary>
        /// Builds the same positional FuncArgs/FuncValues shape CommonFunctions.FormulaParameters/
        /// FormulaValues would produce from a real =@GLSense_GetBalance(...) formula, from a
        /// saved configuration instead of formula text. Indices match BuildFormulaArguments()
        /// exactly: 0=sign+factor, 1=ledger, 2=activity, 3=period (or JED start~end, or CTD
        /// period~endPeriod), 4=balanceType, 5=currency, 6=currencyType, 7=actualFlag,
        /// 8=budget/encumbrance, 9=journalSource, 10=journalCategory, 11+=account segments.
        /// </summary>
        private (List<string> FuncArgs, List<string> FuncValues) BuildFuncArgsFromSavedConfig(SavedBalanceConfig config)
        {
            var signVal = (config.IsSignChecked ? "-" : "+") + (string.IsNullOrWhiteSpace(config.FactorText) ? "1" : config.FactorText);
            var (ledgerArg, ledgerVal) = ResolveSavedField(config.LedgerCombo, config.LedgerRef);
            var (activityArg, activityVal) = ResolveSavedField(config.ActivityCombo, config.ActivityRef);
            var (btArg, btVal) = ResolveSavedField(config.BalanceTypeCombo, config.BalanceTypeRef);
            var (currencyArg, currencyVal) = ResolveSavedField(config.CurrencyCombo, config.CurrencyRef);
            var (currencyTypeArg, currencyTypeVal) = ResolveSavedField(config.CurrencyTypeCombo, config.CurrencyTypeRef);
            var (actualFlagArg, actualFlagVal) = ResolveSavedField(config.ActualFlagCombo, config.ActualFlagRef);
            var (journalSourceArg, journalSourceVal) = ResolveSavedField(config.JournalSourceCombo, config.JournalSourceRef);
            var (journalCategoryArg, journalCategoryVal) = ResolveSavedField(config.JournalCategoryCombo, config.JournalCategoryRef);

            // Period (index 3) - branches on the (possibly reference-resolved) balance type text,
            // same three-way split GetFinalPeriodValue() already uses for Insert.
            string btText = (btVal ?? string.Empty).Trim();
            string periodArg, periodVal;

            if (btText.Equals(AppConstants.BalanceTypeJED, StringComparison.OrdinalIgnoreCase) ||
                btText.Equals(AppConstants.BalanceTypeJEDP, StringComparison.OrdinalIgnoreCase) ||
                btText.Equals(AppConstants.BalanceTypeJEDU, StringComparison.OrdinalIgnoreCase))
            {
                var (startArg, startVal) = ResolveSavedField(config.StartDateCombo, config.StartDateRef, asDate: true);
                var (endArg, endVal) = ResolveSavedField(config.EndDateCombo, config.EndDateRef, asDate: true);
                periodArg = $"{startArg}~{endArg}";
                periodVal = $"{startVal}~{endVal}";
            }
            else if (btText.Equals(AppConstants.BalanceTypeCTD, StringComparison.OrdinalIgnoreCase))
            {
                var (pArg, pVal) = ResolveSavedField(config.PeriodCombo, config.PeriodRef);
                var (epArg, epVal) = ResolveSavedField(config.EndPeriodCombo, config.EndPeriodRef);
                periodArg = $"{pArg}~{epArg}";
                periodVal = $"{pVal}~{epVal}";
            }
            else
            {
                (periodArg, periodVal) = ResolveSavedField(config.PeriodCombo, config.PeriodRef);
            }

            // Budget/Encumbrance (index 8) - branches on the resolved actual-flag text, same
            // switch GetBudgetEncumbranceValue() already uses for Insert.
            string afText = (actualFlagVal ?? string.Empty).Trim();
            string budEncumArg, budEncumVal;

            if (afText.Equals(Budget, StringComparison.OrdinalIgnoreCase) || afText == "B")
            {
                (budEncumArg, budEncumVal) = ResolveSavedField(config.BudgetCombo, config.BudgetRef);
            }
            else if (afText.Equals(Encumbrance, StringComparison.OrdinalIgnoreCase) || afText == "E" ||
                     afText.Equals(AE, StringComparison.OrdinalIgnoreCase) ||
                     afText.Equals(AppConstants.ActualEncumbranceShort, StringComparison.OrdinalIgnoreCase))
            {
                (budEncumArg, budEncumVal) = ResolveSavedField(config.EncumbranceCombo, config.EncumbranceRef);
            }
            else
            {
                budEncumArg = string.Empty;
                budEncumVal = string.Empty;
            }

            var funcArgs = new List<string>
            {
                signVal, ledgerArg, activityArg, periodArg, btArg,
                currencyArg, currencyTypeArg, actualFlagArg, budEncumArg,
                journalSourceArg, journalCategoryArg
            };
            var funcValues = new List<string>
            {
                signVal, ledgerVal, activityVal, periodVal, btVal ?? string.Empty,
                currencyVal, currencyTypeVal, actualFlagVal ?? string.Empty, budEncumVal,
                journalSourceVal, journalCategoryVal
            };

            // Account assignment (index 11+) - mirrors ProcessAccountAssignments' own two shapes:
            // a single range (index 11 only) when a reference was saved, or one plain literal
            // per COA segment starting at index 11 when a delimited combo string was saved.
            var accountAssignmentRef = config.AccountAssignmentRef;
            var accountAssignmentCombo = config.AccountAssignmentCombo;

            if (accountAssignmentRef is not null && accountAssignmentRef.Trim().Length > 0)
            {
                var resolved = GetRangeValueSafe(accountAssignmentRef) ?? string.Empty;
                funcArgs.Add(accountAssignmentRef);
                funcValues.Add(resolved);
            }
            else if (accountAssignmentCombo is not null && accountAssignmentCombo.Trim().Length > 0)
            {
                var segments = accountAssignmentCombo
                    .Split(new[] { ';' }, StringSplitOptions.None);

                foreach (var segment in segments)
                {
                    var trimmed = segment.Trim();
                    funcArgs.Add(trimmed);
                    funcValues.Add(trimmed);
                }
            }
            // else: no account assignment was ever saved (both Combo and Ref blank) - emit no
            // segments at index 11+ at all, instead of Split("")'s single empty-string element.
            // LoadSavedConfigurationAsync below also explicitly clears AccountAssignmentField
            // afterward for this same case, since ProcessAccountAssignments' per-segment branch
            // synthesizes its own ";;;;" placeholder from ConfiguratorSegments.Count regardless
            // of how many entries FuncArgs/FuncValues actually have at index 11+.

            return (funcArgs, funcValues);
        }

        /// <summary>
        /// Loads a saved configuration into every field, via the exact same
        /// ApplyFormulaParamsAsync path used when the active cell already contains a balance
        /// formula - every cascading Process* call (Journal Source/Category enablement, CTD
        /// End Period population, ledger-change side effects) fires identically, since this
        /// is the same method, unchanged, just fed from a saved configuration instead of a
        /// parsed formula string.
        /// </summary>
        public async Task LoadSavedConfigurationAsync(SavedBalanceConfig config)
        {
            if (config == null)
            {
                ServiceLocator.Logger?.LogWarn("GLConfiguratorViewModel.LoadSavedConfigurationAsync: config is null, aborting.");
                return;
            }

            var (funcArgs, funcValues) = BuildFuncArgsFromSavedConfig(config);
            ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.LoadSavedConfigurationAsync: loading '{config.ConfigName}'.");
            await ApplyFormulaParamsAsync(config.IsZeroesChecked, funcArgs, funcValues);

            // A config saved with no Account Assignment set at all (both Combo and Ref
            // blank) still drives ProcessAccountAssignments' per-segment branch, which
            // synthesizes a ";;;;"-shaped placeholder (one empty slot per COA segment) from
            // ConfiguratorSegments.Count regardless of how short FuncArgs/FuncValues are -
            // that placeholder is non-whitespace, so HasValidAccountAssignment would wrongly
            // treat it as "set". Explicitly restore the field to the same null state a fresh
            // dialog starts in.
            if (string.IsNullOrWhiteSpace(config.AccountAssignmentCombo) && string.IsNullOrWhiteSpace(config.AccountAssignmentRef))
            {
                await _dispatcher.InvokeAsync(() =>
                {
                    AccountAssignmentField.ComboValue = null;
                    AccountAssignmentField.ComboText = null;
                    AccountAssignmentField.RefValue = null;
                    AccountAssignmentField.RefreshEnableState();
                });
            }
        }

        public void WriteFormulaToCell(Microsoft.Office.Interop.Excel.Range rng)
        {
            string targetAddress = "<unknown>";
            try
            {
                targetAddress = rng?.Address ?? "<null range>";
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogWarn($"WriteFormulaToCell: failed to read target range address for logging (non-fatal): {ex.Message}");
            }
            ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.WriteFormulaToCell: started. TargetRange={targetAddress}");

            if (rng == null)
            {
                ServiceLocator.Logger?.LogWarn("GLConfiguratorViewModel.WriteFormulaToCell: rng is null, aborting formula write.");
                return;
            }

            try
            {
                var formulaArgs = BuildFormulaArguments();

                if (formulaArgs.Count == 0)
                {
                    // Error already shown in BuildFormulaArguments
                    ServiceLocator.Logger?.LogWarn("WriteFormulaToCell: BuildFormulaArguments returned no arguments (validation failed) - formula not written.");
                    return;
                }

                // OISR-23074: the last argument carries the journal line attribute filter (was always "").
                string? jlaError = ValidateJournalLineAttributes();
                if (jlaError != null)
                {
                    IsJournalParametersExpanded = true; // show the row the warning is about
                    ShowWarningAction?.Invoke(jlaError);
                    return;
                }
                // OISR-23225: no filter when the balance isn't journal-based (Begin/End Balance, Budget...): the server rejects it.
                string jlaArg = IsJournalValidationSatisfied()
                    ? JournalLineAttributeFilter.ToFormulaArgument(JournalLineAttributeText, JournalLineAttributeRef)
                    : JournalLineAttributeFilter.ToFormulaArgument(string.Empty, string.Empty);

                //--- Step 9: Construct and write formula
                var finalFormula = "=@" + "GLSense_GetBalance(" + string.Join(",", formulaArgs) + "," + jlaArg + ")";
                ServiceLocator.Logger?.LogDebug($"WriteFormulaToCell: writing formula to {targetAddress}: {finalFormula}");
                // Live Calc applies only here: writing the formula calculates the cell, which then fetches from the server (OISR-23100).
                AppState.Instance.ForceServerBalance = AppState.Instance.SingleRefresh;
                try
                {
                    rng.Formula = finalFormula;
                }
                catch (Exception ex)
                {
                    ShowWarningAction?.Invoke("Failed to write formula to the specified cell.");
                    ServiceLocator.Logger?.LogException(ex, $"Failed to set formula on Excel range. Formula : {finalFormula}");
                    return;
                }
                finally
                {
                    AppState.Instance.ForceServerBalance = false;
                }
                rng.EntireColumn.ColumnWidth = 20;
                rng.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignRight;
                rng.VerticalAlignment = Microsoft.Office.Interop.Excel.XlVAlign.xlVAlignBottom;
                ServiceLocator.Logger?.LogDebug($"WriteFormulaToCell: formula written successfully to {targetAddress}.");
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "Failed to write formula to excel cell.");
            }
        }

        // null when the filter text is valid (or empty / given by a whole-filter reference), else the message to show.
        private string? ValidateJournalLineAttributes()
        {
            if (!IsJournalValidationSatisfied() || !string.IsNullOrWhiteSpace(JournalLineAttributeRef) || string.IsNullOrWhiteSpace(JournalLineAttributeText))
                return null;

            var conditions = JournalLineAttributeFilter.Parse(JournalLineAttributeText, out string error);
            if (conditions == null)
                return error;

            var withQuote = conditions.FirstOrDefault(c => c.Value.Contains("\""));
            return withQuote.Value != null
                ? $"The value of ATTRIBUTE{withQuote.Key} cannot contain | or a double quote."
                : null;
        }

        private List<string> BuildFormulaArguments()
        {
            var signChecked = GetSignFactor();

            try
            {
                ValidateMandatoryFields();
            }
            catch (InvalidOperationException ex)
            {
                ServiceLocator.Logger?.LogWarn($"BuildFormulaArguments: mandatory field validation failed: {ex.Message}");
                ShowWarningAction?.Invoke(ex.Message);
                return new List<string>();
            }

            var finalPeriodVal = GetFinalPeriodValue();
            var budEncum = GetBudgetEncumbranceValue();
            var accountSegments = GetAccountSegments();

            ServiceLocator.Logger?.LogDebug($"BuildFormulaArguments: Ledger='{GetFieldValue(LedgerField)}', Activity='{GetFieldValue(ActivityField)}', BalanceType='{GetFieldValue(BalanceTypeField)}', Period='{finalPeriodVal}', Currency='{GetFieldValue(CurrencyField)}', CurrencyType='{GetFieldValue(CurrencyTypeField)}', ActualFlag='{GetFieldValue(ActualFlagField)}', BudgetOrEncumbrance='{budEncum}', JournalSource='{GetFieldValue(JournalSourceField)}', JournalCategory='{GetFieldValue(JournalCategoryField)}', AccountSegmentCount={accountSegments.Count}");

            var formulaParts = new List<string>
            {
                FormatFormulaArg(signChecked),
                FormatFormulaArg(GetFormulaFieldValue(LedgerField)),
                FormatFormulaArg(GetFormulaFieldValue(ActivityField)),
                finalPeriodVal, // already formatted (may be a period&"~"&endPeriod concatenation)
                FormatFormulaArg(GetFormulaFieldValue(BalanceTypeField)),
                FormatFormulaArg(GetFormulaFieldValue(CurrencyField)),
                FormatFormulaArg(GetFormulaFieldValue(CurrencyTypeField)),
                FormatFormulaArg(GetFormulaFieldValue(ActualFlagField)),
                FormatFormulaArg(budEncum),
                FormatFormulaArg(GetFormulaFieldValue(JournalSourceField)),
                FormatFormulaArg(GetFormulaFieldValue(JournalCategoryField))
            };

            formulaParts.AddRange(accountSegments);
            return formulaParts;
        }

        private string GetSignFactor()
        {
            var textFactor = string.IsNullOrWhiteSpace(FactorText) ? "1" : FactorText;
            return (IsSignChecked ? "-" : "+") + textFactor;
        }
        private bool IsBtJournalsType()
        {
            var bt = GetFieldValue(BalanceTypeField);
            if (!string.IsNullOrWhiteSpace(bt) &&
                (bt.Equals("JED", StringComparison.OrdinalIgnoreCase) ||
                 bt.Equals("JEDP", StringComparison.OrdinalIgnoreCase) ||
                 bt.Equals("JEDU", StringComparison.OrdinalIgnoreCase)))
            {
                return true;
            }

            return false;
        }
        private void ValidateMandatoryFields()
        {
            ValidateRequiredFields(
                (LedgerField, "Ledger"),
                (ActivityField, "Activity"),
                (BalanceTypeField, "Balance Type"),
                (CurrencyField, "Currency"),
                (CurrencyTypeField, "Currency Type"),
                (ActualFlagField, "Actual Flag"));

            ValidateActualFlagSpecificFields();

            ValidateBalanceTypeSpecificFields();

            if (!HasValidAccountAssignment())
                throw new InvalidOperationException("Account Assignments not selected.");
        }

        // Budget / Encumbrance / Actual+Encumbrance need their Budget or Encumbrance value,
        // otherwise the formula is written with an empty "" argument in that slot.
        private void ValidateActualFlagSpecificFields()
        {
            var afType = GetActualFlagType();
            ServiceLocator.Logger?.LogDebug($"GLConfiguratorViewModel.ValidateActualFlagSpecificFields: afType={afType}");

            switch (afType)
            {
                case Budget:
                    ValidateRequired(BudgetField, "Budget is required when Actual Flag is Budget.");
                    break;
                case Encumbrance:
                    ValidateRequired(EncumbranceField, "Encumbrance is required when Actual Flag is Encumbrance.");
                    break;
                case AE:
                    ValidateRequired(EncumbranceField, "Encumbrance is required when Actual Flag is Actual+Encumbrance.");
                    break;
            }
        }

        // Actual Flag as Budget / Encumbrance / Actual+Encumbrance (or the raw value otherwise).
        // Read through GetFieldValue so a flag supplied by cell reference counts too - reading
        // only ComboValue left the Budget/Encumbrance argument empty for a referenced flag.
        private string GetActualFlagType()
        {
            var af = GetFieldValue(ActualFlagField)?.Trim() ?? string.Empty;

            if (af.Equals(Budget, StringComparison.OrdinalIgnoreCase) ||
                af.Equals("B", StringComparison.OrdinalIgnoreCase))
                return Budget;
            if (af.Equals(Encumbrance, StringComparison.OrdinalIgnoreCase) ||
                af.Equals("E", StringComparison.OrdinalIgnoreCase))
                return Encumbrance;
            if (af.Equals(AE, StringComparison.OrdinalIgnoreCase) ||
                af.Equals("A+E", StringComparison.OrdinalIgnoreCase))
                return AE;

            return af;
        }

        private void ValidateBalanceTypeSpecificFields()
        {
            if (IsBtJournalsType())
            {
                ValidateRequired(StartDateField, "Start Date is required for selected Balance Type.");
                ValidateRequired(EndDateField, "End Date is required for selected Balance Type.");
                ValidateDateRange();
                return;
            }

            ValidateRequired(PeriodField, "Period");

            var bt = GetFieldValue(BalanceTypeField);
            if (!string.IsNullOrWhiteSpace(bt) && bt.Equals(AppConstants.BalanceTypeCTD, StringComparison.OrdinalIgnoreCase))
            {
                ValidateRequired(EndPeriodField, "End Period is required for CTD Balance Type.");
            }
        }

        private void ValidateDateRange()
        {
            if (StartDateSelected.HasValue &&
                EndDateSelected.HasValue &&
                StartDateSelected.Value > EndDateSelected.Value)
            {
                throw new InvalidOperationException("Start Date cannot be greater than End Date.");
            }
        }

        private void ValidateRequiredFields(params (FieldBinding Field, string NameOrMessage)[] fields)
        {
            foreach (var (field, nameOrMessage) in fields)
                ValidateRequired(field, nameOrMessage);
        }

        private void ValidateRequired(FieldBinding field, string nameOrMessage)
        {
            if (field == null)
                throw new InvalidOperationException("Field binding is missing.");

            if (!string.IsNullOrWhiteSpace(GetFieldValue(field)))
                return;

            var message = nameOrMessage.IndexOf("required", StringComparison.OrdinalIgnoreCase) >= 0
                ? nameOrMessage
                : $"{nameOrMessage} is required.";

            throw new InvalidOperationException(message);
        }
        private string GetFinalPeriodValue()
        {
            var btType = BalanceTypeField?.ComboValue?.ToString() ?? string.Empty;

            // JED variants use StartDate~EndDate instead of Period
            if (!string.IsNullOrWhiteSpace(btType) &&
                (btType.Equals("JED", StringComparison.OrdinalIgnoreCase) ||
                 btType.Equals("JEDP", StringComparison.OrdinalIgnoreCase) ||
                 btType.Equals("JEDU", StringComparison.OrdinalIgnoreCase)))
            {
                var s = GetFormulaFieldValue(StartDateField);
                var e = GetFormulaFieldValue(EndDateField);

                if (string.IsNullOrWhiteSpace(s) || string.IsNullOrWhiteSpace(e))
                    throw new InvalidOperationException("Start Date and End Date are required for selected Balance Type.");

                // Return formatted as StartDate~EndDate
                return CombinePeriod(s, e);
            }

            // CTD Balance Type uses Period~EndPeriod
            if (btType?.Equals("CTD", StringComparison.OrdinalIgnoreCase) == true)
            {
                var endPeriodVal = GetFormulaFieldValue(EndPeriodField);
                if (string.IsNullOrWhiteSpace(endPeriodVal))
                    throw new InvalidOperationException("End Period is required for CTD Balance Type.");
                return CombinePeriod(GetFormulaFieldValue(PeriodField), endPeriodVal);
            }

            // Other balance types use single Period
            // Returned already formatted (like the CombinePeriod results) so the caller doesn't re-format it.
            return FormatFormulaArg(GetFormulaFieldValue(PeriodField));
        }

        private string GetBudgetEncumbranceValue()
        {
            var afType = GetActualFlagType();
            if (string.IsNullOrWhiteSpace(afType)) return "";

            return afType switch
            {
                Budget or "B" => GetFormulaFieldValue(BudgetField),
                Encumbrance or "E" or AE or "A+E" => GetFormulaFieldValue(EncumbranceField),
                _ => ""
            };
        }

        private List<string> GetAccountSegments()
        {
            var accountVal = GetFormulaFieldValue(AccountAssignmentField);
            if (string.IsNullOrWhiteSpace(accountVal)) return new List<string>();

            if (ExcelRangeHelper.IsRealRange(accountVal))
            {
                return new List<string> { accountVal.Trim() };
            }

            var segments = SplitAccountAssignmentSegments(accountVal);
            if (segments.Count == 0)
                return new List<string>();

            return segments
                .Select(p => FormatFormulaArg(p.Replace("\"", "").Trim()))
                .ToList();
        }

        private bool HasValidAccountAssignment()
        {
            var accountVal = GetFieldValue(AccountAssignmentField);
            return !string.IsNullOrWhiteSpace(accountVal);
        }

        private static string FormatFormulaArg(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                // Truly empty argument → ""
                return "\"\"";
            }

            // Real cell/range reference -> do not quote. A literal containing & $ ! etc. must
            // still be quoted, or Excel parses it as an expression (OISR-22864).
            if (ExcelRangeHelper.IsRealRange(value))
            {
                return value.Trim();
            }

            // Otherwise, quote everything
            return $"\"{value.Replace("\"", "")}\"";
        }

        private static string CombinePeriod(string periodVal, string endPeriodVal)
        {
            var periodStr = FormatFormulaArg(periodVal);
            var endPeriodStr = FormatFormulaArg(endPeriodVal);
            // combine respecting reference/value
            return periodStr + "&\"~\"&" + endPeriodStr;
        }

        // Format token for summary display: prefer Excel references (unquoted) otherwise quote literal values
        private static string FormatSummaryToken(string token)
        {
            if (string.IsNullOrWhiteSpace(token)) return string.Empty;
            var t = token.Trim();

            try
            {
                if (ExcelRangeHelper.IsRealRange(t))
                    return t;
            }
            catch (Exception ex)
            {
                // If helper fails, fall back to quoting logic below
                ServiceLocator.Logger?.LogWarn($"FormatSummaryToken: ExcelRangeHelper.IsRealRange failed for token '{t}' (non-fatal, falling back to literal quoting): {ex.Message}");
            }

            // Strip outer quotes if present
            if (t.Length >= 2 && t.StartsWith("\"") && t.EndsWith("\""))
            {
                t = t.Substring(1, t.Length - 2).Trim();
            }

            return $"\"{t}\"";
        }

        // Utility helper: safely read field
        private string GetFieldValue(FieldBinding field)
        {
            if (field == null) return string.Empty;

            // Step 1: Highest priority — RefValue
            var refVal = field.RefValue;
            if (!string.IsNullOrWhiteSpace(refVal))
            {
                var trimmedRefVal = refVal.Trim();

                // Resolve the cell reference through Excel (mirrors
                // GetResolvedAccountAssignmentValue's pattern below) instead of
                // returning the raw, unresolved cell-address string. Returning the
                // raw address (e.g. "'Sheet1'!$B$2") here meant every RefValue-driven
                // field could never match the hardcoded validation tokens in
                // ValidateJournalFields()/IsJournalValidationSatisfied(), so setting
                // Activity/BalanceType/CurrencyType via Reference (instead of the
                // ComboBox) always failed validation and left Journal Source/Category
                // disabled.
                if (ExcelRangeHelper.IsRealRange(trimmedRefVal))
                {
                    var resolvedVal = GetRangeValueSafe(trimmedRefVal, IsDateField(field)) ?? string.Empty;
                    if (!string.IsNullOrWhiteSpace(resolvedVal))
                    {
                        return resolvedVal.Trim();
                    }
                }

                return trimmedRefVal;
            }

            if (field.Type == FieldBinding.FieldType.Ledger)
            {
                // Special handling for multi-select Ledgers
                var selectedTypes = SelectedLedgers
                    .Select(l => l.LedgerName)
                    .ToList();
                return string.Join(";", selectedTypes);
            }

            if (field.Type == FieldBinding.FieldType.Encumbrances)
            {
                // Special handling for multi-select Ledgers
                var selectedTypes = SelectedEncumbrances
                    .Select(e => e.EncumbranceType)
                    .ToList();
                return string.Join(";", selectedTypes);
            }

            if (field.Type == FieldBinding.FieldType.AccountAssignments)
            {
                var input = field.ComboValue?.ToString() ?? string.Empty;

                if (string.IsNullOrWhiteSpace(input))
                    return string.Empty;

                // escapeInnerQuotes=true if you need to double embedded quotes for Excel CSV-like contexts
                var output = NormalizeSemicolonSegments(input, escapeInnerQuotes: false);

                return output;
            }

            // Step 2: Handle ComboValue (can be String or model)
            var comboVal = field.ComboValue;
            if (comboVal == null) return string.Empty;

            // If it's a simple string
            if (comboVal is string str)
            {
                return str.Trim();
            }

            // Step 3: If it's a model — find a suitable display name
            var props = comboVal.GetType().GetProperties();
            var preferredOrder = new[] { "ShortName", "Name", "Description", "Desc", "PeriodName", "Code", "CurrencyCode", "SourceName", "CategoryName", "BudgetName" };

            foreach (var key in preferredOrder)
            {
                var prop = props.FirstOrDefault(p => string.Equals(p.Name, key, StringComparison.OrdinalIgnoreCase));
                if (prop != null)
                {
                    var val = prop.GetValue(comboVal);
                    if (val != null)
                    {
                        return val.ToString().Trim();
                    }
                }
            }

            // Step 4: Fallback
            return comboVal.ToString();
        }

        // Formula-building counterpart to GetFieldValue(). GetFieldValue() deliberately
        // resolves a field's RefValue through Excel to its CURRENT literal value (see that
        // method's own comment) - that resolve-first behavior is required for business-
        // logic/validation call sites (e.g. IsJournalValidationSatisfied matching
        // "PTD"/"Actual"/etc. against a Reference-bound Activity/BalanceType/CurrencyType
        // field), but it must NOT be used when constructing the actual Excel formula
        // string: baking in today's resolved value there would silently turn a live cell
        // reference into a hardcoded snapshot, so the GLSense formula would stop
        // recalculating if the referenced cell's value ever changed - defeating the entire
        // point of letting a field be bound via Reference instead of the ComboBox/manual
        // entry. Regression reported directly against this behavior: "when building any
        // formula, the top priority is for the references" - a Reference must always win
        // and be written into the formula AS a reference (FormatFormulaArg leaves it
        // unquoted because it contains "!"/"$"), never resolved to its value first.
        //
        // Used ONLY by the formula-argument builders below (BuildFormulaArguments,
        // GetFinalPeriodValue, GetBudgetEncumbranceValue, GetAccountSegments) - every other
        // GetFieldValue call site (validation, enable-state checks, IsBtJournalsType, etc.)
        // is untouched and keeps resolving RefValue, which is still correct there.
        private string GetFormulaFieldValue(FieldBinding field)
        {
            if (field == null) return string.Empty;

            var refVal = field.RefValue;
            if (!string.IsNullOrWhiteSpace(refVal))
            {
                // Reference wins outright for formula-building - return the raw,
                // unresolved cell address so FormatFormulaArg recognizes it and leaves it
                // unquoted as a live reference.
                return refVal.Trim();
            }

            // No reference set - RefValue is already blank, so GetFieldValue's own "Step 1"
            // RefValue branch is a no-op here; this reaches straight into its ComboValue/
            // multi-select/model-property handling, unchanged.
            return GetFieldValue(field);
        }

        private string GetResolvedAccountAssignmentValue()
        {
            var refValue = AccountAssignmentField?.RefValue;

            if (!string.IsNullOrWhiteSpace(refValue))
            {
                var trimmedRefValue = refValue?.Trim();

                if (ExcelRangeHelper.IsRealRange(trimmedRefValue))
                {
                    var resolvedValue = GetRangeValueSafe(trimmedRefValue ?? string.Empty);
                    if (!string.IsNullOrWhiteSpace(resolvedValue))
                    {
                        var trimmedResolvedValue = resolvedValue?.Trim();
                        if (!string.IsNullOrWhiteSpace(trimmedResolvedValue))
                            return trimmedResolvedValue ?? string.Empty;
                    }
                }

                return trimmedRefValue ?? string.Empty;
            }

            var comboValue = AccountAssignmentField?.ComboValue;
            return comboValue?.ToString()?.Trim() ?? string.Empty;
        }

        private static List<string> SplitAccountAssignmentSegments(string accountVal)
        {
            if (string.IsNullOrWhiteSpace(accountVal))
                return new List<string>();

            return accountVal
                .Split(new[] { ';' }, StringSplitOptions.None)
                .Select(segment => segment.Trim())
                .ToList();
        }

        private static string NormalizeSemicolonSegments(string input, bool escapeInnerQuotes = false)
        {
            input ??= string.Empty;

            return string.Join(";",
                input.Split(';')
                     .Select(s => NormalizeSegment(s, escapeInnerQuotes))
            );
        }

        private static string NormalizeSegment(string s, bool escapeInnerQuotes)
        {
            if (string.IsNullOrWhiteSpace(s))
                return "\"\"";

            s = s.Trim();

            // Strip one pair of OUTER quotes if present
            if (s.Length >= 2 && s[0] == '"' && s[s.Length - 1] == '"')
                s = s.Substring(1, s.Length - 2).Trim();

            if (string.IsNullOrWhiteSpace(s))
                return "\"\"";

            // If it's an Excel reference (cell/range/sheet/book), DO NOT QUOTE
            if (ExcelRangeHelper.IsRealRange(s))
                return s;

            // Optionally escape embedded quotes if you need CSV/Excel-safe tokens
            if (escapeInnerQuotes)
                s = s.Replace("\"", "\"\"");

            // Quote literal value exactly once
            return $"\"{s}\"";
        }

        // ---------------- Excel interop for refedit controls ----------------
        private Microsoft.Office.Interop.Excel.Application? _excelApp;
        public Microsoft.Office.Interop.Excel.Application? ExcelApp
        {
            get => _excelApp;
            set
            {
                _excelApp = value;
                OnPropertyChanged(nameof(ExcelApp));
            }
        }

        // === INotifyPropertyChanged ===
        public event PropertyChangedEventHandler? PropertyChanged;

        protected void OnPropertyChanged([CallerMemberName] string name = "")
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
        }
    }
#nullable disable
}
