using System.ComponentModel;
using System.Windows;
using System.Windows.Input;
using SwExcelBomChecker.UI.ViewModels;

namespace SwExcelBomChecker.UI
{
    public partial class ResultsWindow : Window
    {
        public ResultsWindow()
        {
            InitializeComponent();
            DataContextChanged += OnDataContextChanged;
        }

        private void OnDataContextChanged(object sender, DependencyPropertyChangedEventArgs e)
        {
            if (e.OldValue is ResultsViewModel oldVm)
            {
                oldVm.PropertyChanged -= ViewModel_PropertyChanged;
            }

            if (e.NewValue is ResultsViewModel newVm)
            {
                newVm.PropertyChanged += ViewModel_PropertyChanged;
                UpdateReferenceColumnVisibility(newVm.ShowReferenceColumn);
            }
        }

        private void ViewModel_PropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName == nameof(ResultsViewModel.ShowReferenceColumn) && DataContext is ResultsViewModel vm)
            {
                UpdateReferenceColumnVisibility(vm.ShowReferenceColumn);
            }
        }

        private void UpdateReferenceColumnVisibility(bool show)
        {
            ReferenceColumn.Visibility = show ? Visibility.Visible : Visibility.Collapsed;
        }

        private void ResultsGrid_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (DataContext is ResultsViewModel vm && vm.SelectInSwCommand.CanExecute(null))
            {
                vm.SelectInSwCommand.Execute(null);
            }
        }
    }
}
