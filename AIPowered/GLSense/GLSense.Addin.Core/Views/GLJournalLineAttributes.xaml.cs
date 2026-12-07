using GLSense.Addin.Core.Helpers;
using GLSense.Addin.Core.Infrastructure;
using GLSense.Addin.Core.Interfaces;
using GLSense.Addin.Core.Models;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Windows;
using System.Windows.Input;

namespace GLSense.Addin.Core.Views
{
    /// <summary>
    /// OISR-23074: picks a value or a cell reference per journal line attribute (ATTRIBUTE1..20) for the Balance
    /// Configurator's Journal Line Attributes filter. Ok returns the filter text in <see cref="FilterText"/>,
    /// ordered by attribute number, e.g. ATTRIBUTE1=AGENCY|ATTRIBUTE2='Sheet1'!$B$2.
    /// IWarningHost: ExcelRefEditControl only wires its cell selection up inside one.
    /// </summary>
    public partial class GLJournalLineAttributes : BaseWindow, IWarningHost
    {
        private readonly List<JournalLineAttributeRow> _rows;
        private readonly string _balanceCell;

        public string FilterText { get; private set; } = string.Empty;

        public GLJournalLineAttributes(List<JournalLineAttributeModel> attributes, string currentFilterText, string balanceCell)
        {
            InitializeComponent();
            _balanceCell = balanceCell ?? string.Empty;

            _rows = (attributes ?? new List<JournalLineAttributeModel>())
                .Select(a => new JournalLineAttributeRow(a.Number, a.Label, a.Values))
                .ToList();

            // A condition already in the filter keeps its row even if the cube does not list that attribute,
            // so Ok does not drop it.
            var conditions = JournalLineAttributeFilter.Parse(currentFilterText, out _) ?? new List<KeyValuePair<int, string>>();
            foreach (var c in conditions)
            {
                var row = _rows.FirstOrDefault(r => r.Number == c.Key);
                if (row == null)
                {
                    row = new JournalLineAttributeRow(c.Key, $"ATTRIBUTE{c.Key}", null);
                    _rows.Add(row);
                }
                if (JournalLineAttributeFilter.IsCellReference(c.Value))
                    row.Reference = c.Value;
                else
                    row.Value = c.Value;
            }

            _rows.Sort((a, b) => a.Number.CompareTo(b.Number));
            lstAttributes.ItemsSource = _rows;
            ServiceLocator.Logger?.LogDebug($"GLJournalLineAttributes.ctor: rows={_rows.Count}, filter={currentFilterText}");
        }

        public void CellSelectionWarning(string message)
        {
            AppOverlayControl.ShowWarning(message);
        }

        private void TitleBar_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            try
            {
                if (e.LeftButton == MouseButtonState.Pressed)
                    DragMove();
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "GLJournalLineAttributes.TitleBar_MouseLeftButtonDown");
            }
        }

        private void BtnClearRow_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is JournalLineAttributeRow row)
            {
                row.Value = string.Empty;
                row.Reference = string.Empty;
            }
        }

        private void BtnClear_Click(object sender, RoutedEventArgs e)
        {
            foreach (var row in _rows)
            {
                row.Value = string.Empty;
                row.Reference = string.Empty;
            }
        }

        private async void BtnOk_Click(object sender, RoutedEventArgs e)
        {
            foreach (var row in _rows)
            {
                string value = row.Value?.Trim() ?? string.Empty;
                if (value.IndexOf('|') >= 0 || value.IndexOf('"') >= 0)
                {
                    await AppOverlayControl.ShowWarningAsync($"The value of {row.Label} cannot contain | or a double quote.");
                    return;
                }
                if (!string.IsNullOrWhiteSpace(row.Reference) && SameCell(row.Reference, _balanceCell))
                {
                    await AppOverlayControl.ShowWarningAsync("Reference already selected for balance formula. Choose another reference!!!");
                    return;
                }
            }

            FilterText = JournalLineAttributeFilter.Join(_rows.Select(r =>
                new KeyValuePair<int, string>(r.Number, string.IsNullOrWhiteSpace(r.Reference) ? r.Value : r.Reference)));
            ServiceLocator.Logger?.LogDebug($"GLJournalLineAttributes.BtnOk_Click: filter={FilterText}");
            DialogResult = true;
        }

        private void BtnCancel_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
        }

        // 'Sheet1'!$B$3 vs Sheet1!B3: compare without quotes and $; an unqualified side matches on the address only.
        private static bool SameCell(string a, string b)
        {
            static (string Sheet, string Address) Split(string s)
            {
                s = (s ?? string.Empty).Replace("$", "").Trim().ToUpperInvariant();
                int bang = s.LastIndexOf('!');
                return bang < 0 ? (null, s) : (s.Substring(0, bang).Trim('\'').Replace("''", "'"), s.Substring(bang + 1));
            }

            var (sheetA, addrA) = Split(a);
            var (sheetB, addrB) = Split(b);
            return addrA.Length > 0 && addrA == addrB && (sheetA == null || sheetB == null || sheetA == sheetB);
        }
    }

    public sealed class JournalLineAttributeRow : INotifyPropertyChanged
    {
        public JournalLineAttributeRow(int number, string label, List<JournalLineAttributeValueModel> values)
        {
            Number = number;
            Label = label;
            Values = values ?? new List<JournalLineAttributeValueModel>();
        }

        public int Number { get; }
        public string Label { get; }
        public List<JournalLineAttributeValueModel> Values { get; }

        // Ledger setup data lists values for this attribute: dropdown; otherwise free text.
        public bool HasValues => Values.Count > 0;
        public bool IsFreeText => !HasValues;

        private string _value = string.Empty;
        public string Value
        {
            get => _value;
            set
            {
                if (_value == (value ?? string.Empty)) return;
                _value = value ?? string.Empty;
                OnPropertyChanged(nameof(Value));
                OnPropertyChanged(nameof(SelectedValue));
                OnPropertyChanged(nameof(IsReferenceEnabled));
            }
        }

        // Bound to the dropdown's SelectedItem: SuggestAppendComboBox does not update its Text property when an item
        // is picked from the list (only typed text does), so the pick has to come through SelectedItem.
        public JournalLineAttributeValueModel SelectedValue
        {
            get => Values.FirstOrDefault(v => string.Equals(v.Value, Value, StringComparison.OrdinalIgnoreCase));
            set
            {
                if (value != null)
                    Value = value.Value;
            }
        }

        private string _reference = string.Empty;
        public string Reference
        {
            get => _reference;
            set
            {
                _reference = value ?? string.Empty;
                OnPropertyChanged(nameof(Reference));
                OnPropertyChanged(nameof(IsValueEnabled));
            }
        }

        // A row takes a value or a reference, not both.
        public bool IsValueEnabled => string.IsNullOrWhiteSpace(Reference);
        public bool IsReferenceEnabled => string.IsNullOrWhiteSpace(Value);

        public event PropertyChangedEventHandler PropertyChanged;
        private void OnPropertyChanged(string name) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
    }
}
