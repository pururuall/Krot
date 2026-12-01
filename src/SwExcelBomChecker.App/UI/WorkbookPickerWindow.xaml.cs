using System.Windows;
using System.Windows.Input;
using SwExcelBomChecker.UI.ViewModels;

namespace SwExcelBomChecker.UI
{
    public partial class WorkbookPickerWindow : Window
    {
        public WorkbookPickerWindow()
        {
            InitializeComponent();
        }

        private void WorkbooksGrid_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (DataContext is WorkbookPickerViewModel vm && vm.SelectedWorkbook != null)
            {
                vm.ConfirmSelection();
            }
        }
    }
}
