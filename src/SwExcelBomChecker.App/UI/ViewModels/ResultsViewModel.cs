using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;
using System.Windows;
using System.Windows.Data;
using System.Windows.Input;
using Microsoft.Win32;
using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services.Export;
using SwExcelBomChecker.Services.SolidWorks;

namespace SwExcelBomChecker.UI.ViewModels
{
    public sealed class ResultsViewModel : ViewModelBase
    {
        private readonly ISwAssemblyReader _swReader;
        private readonly CsvReportExporter _csvExporter;
        private readonly ComparisonOptions _options;
        private readonly Window _ownerWindow;

        private string _swAssemblyText = string.Empty;
        private string _swConfigText = string.Empty;
        private string _excelWorkbookText = string.Empty;
        private string _excelSheetText = string.Empty;
        private string _statusBarText = string.Empty;
        private string _warningBannerText = string.Empty;
        private string _searchText = string.Empty;
        private ComparisonStatus? _activeStatusFilter;
        private ComparisonResultItem _selectedResult;

        private int _totalCount;
        private int _matchCount;
        private int _mismatchCount;
        private int _nameWarningCount;
        private int _missingInExcelCount;
        private int _missingInSwCount;

        public ResultsViewModel(
            ISwAssemblyReader swReader,
            CsvReportExporter csvExporter,
            ComparisonOptions options,
            Window ownerWindow)
        {
            _swReader = swReader ?? throw new ArgumentNullException(nameof(swReader));
            _csvExporter = csvExporter ?? throw new ArgumentNullException(nameof(csvExporter));
            _options = options ?? throw new ArgumentNullException(nameof(options));
            _ownerWindow = ownerWindow;

            AllResults = new ObservableCollection<ComparisonResultItem>();
            FilteredResults = CollectionViewSource.GetDefaultView(AllResults);
            FilteredResults.Filter = FilterResultPredicate;

            SelectInSwCommand = new RelayCommand(SelectSelectedInSolidWorks, () => SelectedResult != null && SelectedResult.SwComponentIds.Count > 0);
            ExportCsvCommand = new RelayCommand(ExportToCsv, () => AllResults.Count > 0);
            FilterByStatusCommand = new RelayCommand(ApplyStatusFilter);
        }

        public ObservableCollection<ComparisonResultItem> AllResults { get; }
        public ICollectionView FilteredResults { get; }

        public ICommand SelectInSwCommand { get; }
        public ICommand ExportCsvCommand { get; }
        public ICommand FilterByStatusCommand { get; }

        public string SwAssemblyText { get => _swAssemblyText; private set => SetProperty(ref _swAssemblyText, value); }
        public string SwConfigText { get => _swConfigText; private set => SetProperty(ref _swConfigText, value); }
        public string ExcelWorkbookText { get => _excelWorkbookText; private set => SetProperty(ref _excelWorkbookText, value); }
        public string ExcelSheetText { get => _excelSheetText; private set => SetProperty(ref _excelSheetText, value); }
        public string StatusBarText { get => _statusBarText; private set => SetProperty(ref _statusBarText, value); }

        public string WarningBannerText
        {
            get => _warningBannerText;
            private set
            {
                if (SetProperty(ref _warningBannerText, value))
                {
                    OnPropertyChanged(nameof(HasWarnings));
                }
            }
        }

        public bool HasWarnings => !string.IsNullOrWhiteSpace(WarningBannerText);
        public bool ShowReferenceColumn => _options.ShowReferenceColumn;

        public bool Topmost
        {
            get => _options.Topmost;
            set { if (_options.Topmost != value) { _options.Topmost = value; OnPropertyChanged(); } }
        }

        public string SearchText
        {
            get => _searchText;
            set
            {
                if (SetProperty(ref _searchText, value))
                {
                    FilteredResults.Refresh();
                }
            }
        }

        public ComparisonStatus? ActiveStatusFilter
        {
            get => _activeStatusFilter;
            set
            {
                if (SetProperty(ref _activeStatusFilter, value))
                {
                    OnPropertyChanged(nameof(IsAllFilterActive));
                    OnPropertyChanged(nameof(IsMatchFilterActive));
                    OnPropertyChanged(nameof(IsMismatchFilterActive));
                    OnPropertyChanged(nameof(IsNameWarningFilterActive));
                    OnPropertyChanged(nameof(IsMissingInExcelFilterActive));
                    OnPropertyChanged(nameof(IsMissingInSwFilterActive));
                    FilteredResults.Refresh();
                }
            }
        }

        public bool IsAllFilterActive => !ActiveStatusFilter.HasValue;
        public bool IsMatchFilterActive => ActiveStatusFilter == ComparisonStatus.Match;
        public bool IsMismatchFilterActive => ActiveStatusFilter == ComparisonStatus.QuantityMismatch;
        public bool IsNameWarningFilterActive => ActiveStatusFilter == ComparisonStatus.NameMatchQuantityWarning;
        public bool IsMissingInExcelFilterActive => ActiveStatusFilter == ComparisonStatus.MissingInExcel;
        public bool IsMissingInSwFilterActive => ActiveStatusFilter == ComparisonStatus.MissingInSolidWorks;

        public ComparisonResultItem SelectedResult
        {
            get => _selectedResult;
            set
            {
                if (SetProperty(ref _selectedResult, value))
                {
                    RelayCommand.RaiseCanExecuteChanged();
                }
            }
        }

        public int TotalCount { get => _totalCount; private set => SetProperty(ref _totalCount, value); }
        public int MatchCount { get => _matchCount; private set => SetProperty(ref _matchCount, value); }
        public int MismatchCount { get => _mismatchCount; private set => SetProperty(ref _mismatchCount, value); }
        public int NameWarningCount { get => _nameWarningCount; private set => SetProperty(ref _nameWarningCount, value); }
        public int MissingInExcelCount { get => _missingInExcelCount; private set => SetProperty(ref _missingInExcelCount, value); }
        public int MissingInSwCount { get => _missingInSwCount; private set => SetProperty(ref _missingInSwCount, value); }

        public void LoadReport(
            SwAssemblyReadResult swResult,
            ExcelSheetReadResult excelResult,
            List<ComparisonResultItem> results)
        {
            SwAssemblyText = swResult.AssemblyName;
            SwConfigText = string.IsNullOrWhiteSpace(swResult.ConfigurationName)
                ? "По умолчанию"
                : $"Конфигурация: {swResult.ConfigurationName}";

            ExcelWorkbookText = excelResult.Workbook.FileName;
            ExcelSheetText = $"Лист: {excelResult.SheetName}";

            AllResults.Clear();
            foreach (ComparisonResultItem item in results)
            {
                AllResults.Add(item);
            }

            ActiveStatusFilter = null;
            SearchText = string.Empty;
            UpdateCounters();
            FilteredResults.Refresh();

            var warnings = new List<string>();
            warnings.AddRange(swResult.Warnings);
            warnings.AddRange(excelResult.Warnings);
            WarningBannerText = warnings.Count > 0 ? string.Join(" | ", warnings) : string.Empty;

            StatusBarText = $"Готово ({DateTime.Now:HH:mm:ss}). Найдено позиций: {AllResults.Count} • {excelResult.Workbook.FileName} [{excelResult.SheetName}]";
            OnPropertyChanged(nameof(ShowReferenceColumn));
            RelayCommand.RaiseCanExecuteChanged();
        }

        private void SelectSelectedInSolidWorks()
        {
            if (SelectedResult == null || SelectedResult.SwComponentIds.Count == 0)
            {
                return;
            }

            try
            {
                Mouse.OverrideCursor = Cursors.Wait;
                int selectedCount = _swReader.SelectComponents(SelectedResult.SwComponentIds, out string err);
                if (selectedCount > 0)
                {
                    StatusBarText = $"В SolidWorks выделено компонентов: {selectedCount} ({SelectedResult.Key}).";
                }
                else if (!string.IsNullOrEmpty(err))
                {
                    MessageBox.Show(_ownerWindow, err, "SwExcelBomChecker", MessageBoxButton.OK, MessageBoxImage.Warning);
                    StatusBarText = err;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(_ownerWindow, $"Ошибка выделения в SolidWorks: {ex.Message}", "SwExcelBomChecker", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }
        }

        private void ExportToCsv()
        {
            var dlg = new SaveFileDialog
            {
                Title = "Сохранить отчёт сверки в CSV",
                Filter = "CSV (разделитель — точка с запятой) (*.csv)|*.csv|Все файлы (*.*)|*.*",
                FileName = $"SwBomCheck_{DateTime.Now:yyyyMMdd_HHmm}.csv",
                DefaultExt = ".csv"
            };

            if (dlg.ShowDialog(_ownerWindow) != true)
            {
                return;
            }

            try
            {
                IEnumerable<ComparisonResultItem> toExport = FilteredResults.Cast<ComparisonResultItem>();
                _csvExporter.ExportToFile(dlg.FileName, toExport, ShowReferenceColumn);
                StatusBarText = $"Отчёт сохранён: {dlg.FileName}";
            }
            catch (Exception ex)
            {
                MessageBox.Show(_ownerWindow, $"Не удалось сохранить CSV-отчёт: {ex.Message}", "SwExcelBomChecker", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void ApplyStatusFilter(object parameter)
        {
            if (parameter == null || string.Equals(parameter.ToString(), "All", StringComparison.OrdinalIgnoreCase))
            {
                ActiveStatusFilter = null;
                return;
            }

            if (parameter is ComparisonStatus status)
            {
                ActiveStatusFilter = status;
                return;
            }

            if (Enum.TryParse(parameter.ToString(), out ComparisonStatus parsed))
            {
                ActiveStatusFilter = parsed;
            }
        }

        private bool FilterResultPredicate(object obj)
        {
            if (!(obj is ComparisonResultItem item))
            {
                return false;
            }

            if (ActiveStatusFilter.HasValue && item.Status != ActiveStatusFilter.Value)
            {
                return false;
            }

            if (string.IsNullOrWhiteSpace(SearchText))
            {
                return true;
            }

            string q = SearchText.Trim();
            return ContainsIgnoreCase(item.Key, q) ||
                   ContainsIgnoreCase(item.ReferenceText, q) ||
                   ContainsIgnoreCase(item.CategoryDisplay, q) ||
                   ContainsIgnoreCase(item.Comment, q) ||
                   ContainsIgnoreCase(item.StatusDisplay, q);
        }

        private void UpdateCounters()
        {
            TotalCount = AllResults.Count;
            MatchCount = AllResults.Count(x => x.Status == ComparisonStatus.Match);
            MismatchCount = AllResults.Count(x => x.Status == ComparisonStatus.QuantityMismatch);
            NameWarningCount = AllResults.Count(x => x.Status == ComparisonStatus.NameMatchQuantityWarning);
            MissingInExcelCount = AllResults.Count(x => x.Status == ComparisonStatus.MissingInExcel);
            MissingInSwCount = AllResults.Count(x => x.Status == ComparisonStatus.MissingInSolidWorks);
        }

        private static bool ContainsIgnoreCase(string source, string term)
        {
            return !string.IsNullOrEmpty(source) &&
                   source.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}
