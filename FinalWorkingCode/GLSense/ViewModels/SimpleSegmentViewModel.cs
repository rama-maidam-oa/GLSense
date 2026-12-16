using GLSense.Models;
using GLSense.Repositories;
using GLSense.Service;
using GLSense.Utilities;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Threading.Tasks;
using System.Windows.Threading;

namespace GLSense.ViewModels
{
#nullable enable
    public class SimpleSegmentViewModel : INotifyPropertyChanged
    {
        public event Action<ScrollToTopMessage>? ScrollToTopRequested;

        private void ScrollDataGridsToTop()
        {
            ScrollToTopRequested?.Invoke(new ScrollToTopMessage
            {
                ScrollLeft = true,
                ScrollRight = true,
                Trigger = "PagingUpdated"
            });
        }
        public Action<string>? ShowWarningAction { get; set; }
        public Func<string, Func<Task>?, Task>? ShowBusyAction { get; set; }
        public Func<Task>? HideBusyAsyncAction { get; set; }
        private readonly Dispatcher? _dispatcher;

        private ObservableCollection<SegmentModel>? _segments;
        public ObservableCollection<SegmentModel>? Segments
        {
            get => _segments;
            set
            {
                _segments = value;
                OnPropertyChanged();
            }
        }

        private SegmentModel? _selectedSegment;
        public SegmentModel? SelectedSegment
        {
            get => _selectedSegment;
            set
            {
                _selectedSegment = value;
                OnPropertyChanged();
                LoadSegmentValues();
            }
        }

        private List<ISegmentRow>? _allRows;
        private ObservableCollection<ISegmentRow>? _rows;
        public ObservableCollection<ISegmentRow>? Rows
        {
            get => _rows;
            set
            {
                _rows = value;
                OnPropertyChanged();
            }
        }

        // Selection models
        private ObservableCollection<SegmentSelectionModel>? _selectedRight;
        public ObservableCollection<SegmentSelectionModel>? SelectedItemsRight
        {
            get => _selectedRight;
            set
            {
                _selectedRight = value;
                OnPropertyChanged();
            }
        }

        // Multi-row checkbox state
        private bool _isMultipleRowsEnabled;
        public bool IsMultipleRowsEnabled
        {
            get => _isMultipleRowsEnabled;
            set
            {
                _isMultipleRowsEnabled = value;
                OnPropertyChanged();
            }
        }

        private bool _isMultipleRowsChecked;
        public bool IsMultipleRowsChecked
        {
            get => _isMultipleRowsChecked;
            set
            {
                _isMultipleRowsChecked = value;
                OnPropertyChanged();
            }
        }

        public static ObservableCollection<SearchTypeModel> SearchTypes => SearchTypeService.GetSearchTypes();

        private SearchTypeModel? _selectedSearchType;
        public SearchTypeModel? SelectedSearchType
        {
            get => _selectedSearchType;
            set
            {
                LogUtility.LogDebug($"SimpleSegmentViewModel.SelectedSearchType (set): {_selectedSearchType?.Value} -> {value?.Value}");
                SetProperty(ref _selectedSearchType, value);
            }
        }

        // Search/filter
        private string? _searchText;
        public string? SearchText
        {
            get => _searchText;
            set
            {
                _searchText = value;
                OnPropertyChanged();
                ApplySearchFilter();
            }
        }

        public int SegmentPickedIndex { get; set; } = -1;

        public SimpleSegmentViewModel(Dispatcher dispatcher)
        {
            _dispatcher = dispatcher;
            _selectedRight = new ObservableCollection<SegmentSelectionModel>();
            Segments = new ObservableCollection<SegmentModel>();
            Rows = new ObservableCollection<ISegmentRow>();
            _selectedSearchType = SearchTypeService.GetDefaultSearchType();
        }

        private void ApplySearchFilter()
        {
            LogUtility.LogDebug($"SimpleSegmentViewModel.ApplySearchFilter: SearchText='{_searchText}', SearchType={_selectedSearchType?.Value}");
            try
            {
                var searchText = (_searchText ?? string.Empty).Trim();
                if (string.IsNullOrEmpty(searchText))
                {
                    Rows = new ObservableCollection<ISegmentRow>(_allRows);
                    return;
                }

                if (_allRows == null) return;

                FilterState filterState = new(searchText);
                ProcessRows(_allRows, filterState);
                Rows = new ObservableCollection<ISegmentRow>(filterState.FilteredRows);
            }
            catch (Exception ex)
            {
                LogError(ex);
            }
        }

        private void ProcessRows(IEnumerable<ISegmentRow> rows, FilterState state)
        {
            LogUtility.LogDebug($"SimpleSegmentViewModel.ProcessRows: rows.Count={rows?.Count() ?? 0}, SearchText='{state?.SearchText}'");

            if (rows == null || state == null)
            {
                LogUtility.LogWarn("SimpleSegmentViewModel.ProcessRows: rows or state was null; skipping row processing.");
                return;
            }

            foreach (var row in rows)
            {
                if (row is TitleRow titleRow)
                    HandleTitleRow(titleRow, state);
                else if (row is SegmentDataRow dataRow)
                    HandleDataRow(dataRow, state);
            }
        }

        private static void HandleTitleRow(TitleRow titleRow, FilterState state)
        {
            state.ResetForNewTitle(titleRow);
        }

        private void HandleDataRow(SegmentDataRow dataRow, FilterState state)
        {
            if (!ShouldIncludeDataRow(dataRow, state))
                return;

            EnsureTitleIncluded(state);
            state.FilteredRows.Add(dataRow);
        }

        private bool ShouldIncludeDataRow(SegmentDataRow dataRow, FilterState state)
        {
            var searchType = _selectedSearchType?.Value;
            if (searchType == null)
                return false;

            return MatchesSearchFilter(dataRow, state.SearchText, searchType);
        }

        private static void EnsureTitleIncluded(FilterState state)
        {
            if (!state.IncludeCurrentTitle && state.CurrentTitle != null)
            {
                state.FilteredRows.Add(state.CurrentTitle);
                state.IncludeCurrentTitle = true;
            }
        }

        private sealed class FilterState(string searchText)
        {
            public string SearchText { get; } = searchText;
            public TitleRow? CurrentTitle { get; set; }
            public bool IncludeCurrentTitle { get; set; }
            public List<ISegmentRow> FilteredRows { get; } = new List<ISegmentRow>();

            public void ResetForNewTitle(TitleRow titleRow)
            {
                CurrentTitle = titleRow;
                IncludeCurrentTitle = false;
            }
        }


        private static bool MatchesSearchFilter(SegmentDataRow dataRow, string searchText, string searchType)
        {
            try
            {
                return searchType switch
                {
                    "StartsWith" => MatchesAnyField(dataRow, searchText, (s, t) => s?.StartsWith(t, StringComparison.CurrentCultureIgnoreCase) == true),
                    "DoesNotStartWith" => MatchesNone(dataRow, searchText, (s, t) => s?.StartsWith(t, StringComparison.CurrentCultureIgnoreCase) == true),
                    "EndsWith" => MatchesAnyField(dataRow, searchText, (s, t) => s?.EndsWith(t, StringComparison.CurrentCultureIgnoreCase) == true),
                    "DoesNotEndWith" => MatchesNone(dataRow, searchText, (s, t) => s?.EndsWith(t, StringComparison.CurrentCultureIgnoreCase) == true),
                    "Contains" => MatchesAnyField(dataRow, searchText, (s, t) => s?.IndexOf(t, StringComparison.CurrentCultureIgnoreCase) >= 0),
                    "NotContains" => MatchesNone(dataRow, searchText, (s, t) => s?.IndexOf(t, StringComparison.CurrentCultureIgnoreCase) >= 0),
                    "Equals" => MatchesAnyField(dataRow, searchText, (s, t) => string.Equals(s, t, StringComparison.CurrentCultureIgnoreCase)),
                    "NotEquals" => !MatchesAnyField(dataRow, searchText, (s, t) => string.Equals(s, t, StringComparison.CurrentCultureIgnoreCase)),
                    _ => true
                };
            }
            catch (Exception ex)
            {
                LogError(ex);
                return false;
            }
        }

        private static bool MatchesAnyField(SegmentDataRow dataRow, string searchText, Func<string?, string?, bool> matchPredicate)
        {
            return matchPredicate(dataRow.SegmentValue, searchText) || matchPredicate(dataRow.Description, searchText);
        }

        private static bool MatchesNone(SegmentDataRow dataRow, string searchText, Func<string?, string?, bool> matchPredicate)
        {
            return !matchPredicate(dataRow.SegmentValue, searchText) && !matchPredicate(dataRow.Description, searchText);
        }


        // ----------- Segment, hierarchy loaders ----------------
        public async Task LoadSegmentsAsync(long cubeId, long ledgerId)
        {
            LogUtility.LogDebug($"SimpleSegmentViewModel.LoadSegmentsAsync: CubeId={cubeId}, LedgerId={ledgerId}");

            // This initial segment fetch used to run with no busy overlay mechanism at
            // all (ShowBusyAction/HideBusyAsyncAction didn't even exist on this
            // ViewModel) - the window sat blank with no loading indicator for however
            // long GetSegments took.
            bool busyShown = false;
            if (ShowBusyAction != null)
            {
                busyShown = true;
                await ShowBusyAction.Invoke("Loading segments...", null);
            }

            try
            {
                await Task.Run(() =>
                {
                    var repository = new DataRepository();
                    ObservableCollection<SegmentModel> segs = repository.GetSegments(cubeId, ledgerId) ?? new ObservableCollection<SegmentModel>();
                    LogUtility.LogDebug($"SimpleSegmentViewModel.LoadSegmentsAsync: loaded {segs.Count} segment(s).");
                    _dispatcher?.Invoke(() =>
                    {
                        Segments?.Clear();
                        foreach (var s in segs)
                        {
                            Segments?.Add(s);
                        }
                        if (Segments?.Count > 0)
                        {
                            if (SegmentPickedIndex >= 0 && SegmentPickedIndex < Segments.Count)
                            {
                                SelectedSegment = Segments[SegmentPickedIndex];
                            }
                            else
                            {
                                SelectedSegment = Segments[0];
                            }
                        }
                    });
                });
            }
            catch (Exception ex)
            {
                LogError(ex);
            }
            finally
            {
                if (busyShown && HideBusyAsyncAction != null)
                    await HideBusyAsyncAction.Invoke();
            }
        }

        private void LoadSegmentValues()
        {
            LogUtility.LogDebug($"SimpleSegmentViewModel.LoadSegmentValues: SelectedSegment={SelectedSegment?.SegmentName}");
            try
            {
                if (SelectedSegment == null)
                {
                    Rows?.Clear();
                    return;
                }

                var items = DataRepository.GetSegmentValues_RG(SelectedSegment);

                if (items == null)
                {
                    LogUtility.LogDebug("SimpleSegmentViewModel.LoadSegmentValues: no segment values returned, clearing rows.");
                    Rows?.Clear();
                    return;
                }

                var tempRows = new List<ISegmentRow>();
                TitleRow? currentTitle = null;
                foreach (var item in items)
                {
                    if (string.Equals(item.SummaryFlag, "RG", StringComparison.OrdinalIgnoreCase))
                    {
                        // This is a title row
                        currentTitle = new TitleRow { Title = item.Description };
                        tempRows.Add(currentTitle);
                    }
                    else
                    {
                        // Normal data row under current title
                        if (currentTitle != null)
                        {
                            tempRows.Add(new SegmentDataRow
                            {
                                SegmentValue = item.SegmentValue,
                                Description = item.Description,
                                SegmentName = item.SegmentName,
                                SegmentValueSetId = item.SegmentValueSetId,
                                SummaryFlag = item.SummaryFlag
                            });
                        }
                        else
                        {
                            // No title yet - add as normal row or handle as needed
                            tempRows.Add(new SegmentDataRow
                            {
                                SegmentValue = item.SegmentValue,
                                Description = item.Description,
                                SegmentName = item.SegmentName,
                                SegmentValueSetId = item.SegmentValueSetId,
                                SummaryFlag = item.SummaryFlag
                            });
                        }
                    }
                }

                _allRows = tempRows;
                Rows = new ObservableCollection<ISegmentRow>(_allRows);
                LogUtility.LogDebug($"SimpleSegmentViewModel.LoadSegmentValues: built {tempRows.Count} row(s) for SelectedSegment={SelectedSegment?.SegmentName}.");
                ApplySearchFilter();
                ScrollDataGridsToTop();
            }
            catch (Exception ex)
            {
                LogError(ex);
            }
        }

        public event PropertyChangedEventHandler? PropertyChanged;

        protected virtual void OnPropertyChanged([CallerMemberName] string? propertyName = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
        protected bool SetProperty<T>(ref T field, T value, [System.Runtime.CompilerServices.CallerMemberName] string? propertyName = null)
        {
            if (EqualityComparer<T>.Default.Equals(field, value)) return false;
            field = value;
            OnPropertyChanged(propertyName);
            return true;
        }
        // ---------------- Multi-row logic ----------------
        private void UpdateMultiRowState()
        {
            LogUtility.LogDebug($"SimpleSegmentViewModel.UpdateMultiRowState: SelectedItemsRight.Count={SelectedItemsRight?.Count ?? 0}");
            try
            {
                if (SelectedItemsRight == null || SelectedItemsRight.Count == 0)
                {
                    IsMultipleRowsEnabled = false;
                    IsMultipleRowsChecked = false;
                    return;
                }

                var distinctSegments = SelectedItemsRight.Select(r => r.Segment).Distinct().Count();
                if (distinctSegments == 1)
                {
                    IsMultipleRowsEnabled = true;
                    if (SelectedItemsRight.Count > 0) IsMultipleRowsChecked = true;
                }
                else
                {
                    IsMultipleRowsEnabled = false;
                    IsMultipleRowsChecked = false;
                }
            }
            catch (Exception ex)
            {
                LogError(ex);
            }
        }

        public void AddSelection(IList<SegmentDataRow> selectedItems)
        {
            LogUtility.LogDebug($"SimpleSegmentViewModel.AddSelection: selectedItemCount={selectedItems?.Count ?? 0}");
            try
            {
                if (selectedItems == null)
                {
                    LogUtility.LogWarn("SimpleSegmentViewModel.AddSelection: selectedItems was null.");
                    ShowWarning("Please select at least one item to add.");
                    return;
                }

                if (!IsValidSelection(selectedItems))
                    return;

                var newItems = selectedItems
                    .Where(IsValidToAdd)
                    .Where(NotAlreadyExists)
                    .Select(seg => new SegmentSelectionModel
                    {
                        Value1 = seg.SegmentValue,
                        Value2 = null,
                        Segment = seg.SegmentName
                    })
                    .ToList();

                if (newItems.Count > 0)
                {
                    foreach (var item in newItems)
                        _selectedRight?.Add(item);
                    UpdateMultiRowState();
                    LogUtility.LogDebug($"SimpleSegmentViewModel.AddSelection: added {newItems.Count} item(s).");
                }
            }
            catch (Exception ex)
            {
                LogError(ex);
            }
        }

        private bool IsValidSelection(IList<SegmentDataRow> selectedItems)
        {
            if (selectedItems == null || selectedItems.Count == 0)
            {
                ShowWarning("Please select at least one item to add.");
                return false;
            }
            return true;
        }

        private bool IsValidToAdd(SegmentDataRow seg)
        {
            if (seg.SummaryFlag == "RG")
            {
                ShowWarning("Title cannot be added as a selected segment value.");
                return false;
            }
            return true;
        }

        private bool NotAlreadyExists(SegmentDataRow seg)
        {
            var exists = _selectedRight.Any(r => r.Value1 == seg.SegmentValue && r.Segment == seg.SegmentName);
            if (exists)
            {
                ShowSingleItemWarning(seg.SegmentValue);
            }
            return !exists;
        }

        private void ShowWarning(string message)
        {
            _dispatcher?.Invoke(() => ShowWarningAction?.Invoke(message));
        }

        private void ShowSingleItemWarning(string value)
        {
            if (ShowWarningAction != null)
            {
                _dispatcher?.Invoke(() => ShowWarningAction.Invoke($"'{value}' already exists in the right grid."));
            }
        }


        public void RemoveSelection(IList<SegmentSelectionModel> selectedItems)
        {
            LogUtility.LogDebug($"SimpleSegmentViewModel.RemoveSelection: selectedItemCount={selectedItems?.Count ?? 0}");
            try
            {
                if (selectedItems == null || selectedItems.Count == 0)
                {
                    if (ShowWarningAction != null)
                    {
                        _dispatcher?.Invoke(() =>
                        {
                            ShowWarningAction.Invoke("Please select one or more items to remove.");
                        });
                    }
                    return;
                }

                foreach (var sel in selectedItems.ToList())
                {
                    _selectedRight?.Remove(sel);
                }

                UpdateMultiRowState();
                LogUtility.LogDebug($"SimpleSegmentViewModel.RemoveSelection: removed {selectedItems.Count} item(s).");
            }
            catch (Exception ex)
            {
                LogError(ex);
            }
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

        // Error logging method - captures the calling member name automatically for context.
        private static void LogError(Exception ex, [CallerMemberName] string context = "")
        {
            LogUtility.LogException(ex, $"SimpleSegmentViewModel.{context}");
        }
    }
#nullable disable
}
