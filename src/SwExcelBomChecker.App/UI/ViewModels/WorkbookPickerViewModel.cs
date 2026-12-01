using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Windows.Input;
using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services.Excel;

namespace SwExcelBomChecker.UI.ViewModels
{
    public sealed class WorkbookPickerViewModel : ViewModelBase
    {
        private readonly IExcelReader _excelReader;
        private readonly Action<bool> _closeAction;
        private ExcelWorkbookInfo _selectedWorkbook;
        private string _selectedSheetName;
        private string _statusMessage;

        public WorkbookPickerViewModel(
            IExcelReader excelReader,
            IEnumerable<ExcelWorkbookInfo> initialWorkbooks,
            string lastSelectedWorkbookId,
            Action<bool> closeAction)
        {
            _excelReader = excelReader ?? throw new ArgumentNullException(nameof(excelReader));
            _closeAction = closeAction ?? throw new ArgumentNullException(nameof(closeAction));

            Workbooks = new ObservableCollection<ExcelWorkbookInfo>();

            RefreshCommand = new RelayCommand(RefreshList);
            ConfirmCommand = new RelayCommand(ConfirmSelection, () => SelectedWorkbook != null);
            CancelCommand = new RelayCommand(() => _closeAction(false));

            PopulateWorkbooks(initialWorkbooks, lastSelectedWorkbookId);
        }

        public ObservableCollection<ExcelWorkbookInfo> Workbooks { get; }

        public ExcelWorkbookInfo SelectedWorkbook
        {
            get => _selectedWorkbook;
            set
            {
                if (SetProperty(ref _selectedWorkbook, value))
                {
                    if (value != null)
                    {
                        SelectedSheetName = !string.IsNullOrWhiteSpace(value.SelectedSheetName)
                            ? value.SelectedSheetName
                            : value.ActiveSheetName;
                    }
                    else
                    {
                        SelectedSheetName = string.Empty;
                    }

                    RelayCommand.RaiseCanExecuteChanged();
                }
            }
        }

        public string SelectedSheetName
        {
            get => _selectedSheetName;
            set
            {
                if (SetProperty(ref _selectedSheetName, value) && SelectedWorkbook != null)
                {
                    SelectedWorkbook.SelectedSheetName = value;
                }
            }
        }

        public string StatusMessage
        {
            get => _statusMessage;
            set => SetProperty(ref _statusMessage, value);
        }

        public ICommand RefreshCommand { get; }
        public ICommand ConfirmCommand { get; }
        public ICommand CancelCommand { get; }

        public void ConfirmSelection()
        {
            if (SelectedWorkbook == null)
            {
                return;
            }

            if (string.IsNullOrWhiteSpace(SelectedSheetName))
            {
                SelectedSheetName = SelectedWorkbook.ActiveSheetName;
            }

            SelectedWorkbook.SelectedSheetName = SelectedSheetName;
            _closeAction(true);
        }

        private void RefreshList()
        {
            string previousId = SelectedWorkbook?.Id;
            try
            {
                List<ExcelWorkbookInfo> books = _excelReader.GetOpenWorkbooks();
                PopulateWorkbooks(books, previousId);
                StatusMessage = books.Count == 0
                    ? "Не найдено открытых книг Excel."
                    : $"Найдено открытых книг: {books.Count}";
            }
            catch (Exception ex)
            {
                StatusMessage = ex.Message;
            }
        }

        private void PopulateWorkbooks(IEnumerable<ExcelWorkbookInfo> books, string preferredId)
        {
            Workbooks.Clear();
            if (books != null)
            {
                foreach (ExcelWorkbookInfo wb in books)
                {
                    Workbooks.Add(wb);
                }
            }

            if (Workbooks.Count == 0)
            {
                SelectedWorkbook = null;
                return;
            }

            ExcelWorkbookInfo preferred = !string.IsNullOrEmpty(preferredId)
                ? Workbooks.FirstOrDefault(w => string.Equals(w.Id, preferredId, StringComparison.OrdinalIgnoreCase))
                : null;

            SelectedWorkbook = preferred ?? Workbooks[0];
        }
    }
}
