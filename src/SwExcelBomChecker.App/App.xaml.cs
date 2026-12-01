using System;
using System.Collections.Generic;
using System.Threading;
using System.Windows;
using System.Windows.Input;
using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services;
using SwExcelBomChecker.Services.Comparison;
using SwExcelBomChecker.Services.Excel;
using SwExcelBomChecker.Services.Export;
using SwExcelBomChecker.Services.SolidWorks;
using SwExcelBomChecker.UI;
using SwExcelBomChecker.UI.ViewModels;

namespace SwExcelBomChecker
{
    public partial class App : Application
    {
        private const string SingleInstanceMutexName = @"Local\SwExcelBomChecker_SingleInstance_Mutex_v1";
        private const string RevealEventName = @"Local\SwExcelBomChecker_RevealEvent_v1";

        private Mutex _singleInstanceMutex;
        private EventWaitHandle _revealEvent;
        private RegisteredWaitHandle _revealWaitHandle;

        private ComparisonOptions _options;
        private SettingsService _settingsService;
        private ActiveSolidWorksConnector _swConnector;
        private SwAssemblyReader _swReader;
        private ActiveExcelReader _excelReader;
        private BomComparisonEngine _comparisonEngine;
        private CsvReportExporter _csvExporter;
        private GitHubUpdateService _updateService;
        private TrayService _trayService;
        private UpdateCheckResult _startupUpdateResult;

        private EdgeDockViewModel _dockViewModel;
        private EdgeDockWindow _dockWindow;
        private SettingsWindow _settingsWindow;
        private ResultsWindow _resultsWindow;
        private ResultsViewModel _resultsViewModel;
        private string _lastSelectedWorkbookId;

        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);

            DispatcherUnhandledException += (_, args) =>
            {
                MessageBox.Show(
                    $"Произошла непредвиденная ошибка:\n{args.Exception.Message}",
                    "SwExcelBomChecker",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
                args.Handled = true;
            };

            _singleInstanceMutex = new Mutex(initiallyOwned: true, SingleInstanceMutexName, out bool createdNew);
            if (!createdNew)
            {
                SignalExistingInstanceToReveal();
                Shutdown(0);
                return;
            }

            _revealEvent = new EventWaitHandle(false, EventResetMode.AutoReset, RevealEventName);
            _revealWaitHandle = ThreadPool.RegisterWaitForSingleObject(
                _revealEvent,
                (_, __) => Dispatcher.BeginInvoke(new Action(() => _dockWindow?.RevealAndExpand())),
                null,
                Timeout.Infinite,
                executeOnlyOnce: false);

            _settingsService = new SettingsService();
            _options = _settingsService.Load();

            _swConnector = new ActiveSolidWorksConnector();
            _swReader = new SwAssemblyReader(_swConnector);
            _excelReader = new ActiveExcelReader();
            _comparisonEngine = new BomComparisonEngine();
            _csvExporter = new CsvReportExporter();
            _updateService = new GitHubUpdateService();

            _dockViewModel = new EdgeDockViewModel(_options, _settingsService);
            _dockViewModel.RunComparisonRequested += RunComparisonFlow;
            _dockViewModel.OpenSettingsRequested += OpenSettingsWindow;
            _dockViewModel.OpenLastReportRequested += OpenLastReportWindow;
            _dockViewModel.AutoHideChanged += autoHide =>
            {
                _trayService?.SetAutoHideChecked(autoHide);
                _dockWindow?.RefreshPositionAndState();
            };

            _dockWindow = new EdgeDockWindow(_options, _dockViewModel);
            _dockWindow.StatusPolled += snapshot => _trayService?.UpdateTooltip(snapshot.IsSolidWorksRunning, snapshot.OpenExcelWindowCount);

            _trayService = new TrayService(_options.AutoHideDock);
            _trayService.OpenSettingsRequested += () => Dispatcher.BeginInvoke(new Action(OpenSettingsWindow));
            _trayService.ShowDockRequested += () => Dispatcher.BeginInvoke(new Action(() => _dockWindow?.RevealAndExpand()));
            _trayService.OpenLastReportRequested += () => Dispatcher.BeginInvoke(new Action(OpenLastReportWindow));
            _trayService.AutoHideToggled += autoHide => Dispatcher.BeginInvoke(new Action(() =>
            {
                _dockViewModel.AutoHideDock = autoHide;
                _dockWindow?.RefreshPositionAndState();
            }));
            _trayService.ExitRequested += () => Dispatcher.BeginInvoke(new Action(() => Shutdown(0)));

            _dockWindow.Show();

            if (_options.CheckUpdatesOnStartup)
            {
                _ = CheckUpdatesInBackgroundAsync();
            }
        }

        private async System.Threading.Tasks.Task CheckUpdatesInBackgroundAsync()
        {
            UpdateCheckResult res = await _updateService.CheckForUpdatesAsync(SettingsViewModel.OfficialGitHubRepository);
            if (res != null && res.IsUpdateAvailable)
            {
                _startupUpdateResult = res;
                _trayService?.UpdateTooltip(_dockViewModel.IsSolidWorksRunning, _dockViewModel.OpenExcelCount);
            }
        }

        protected override void OnExit(ExitEventArgs e)
        {
            try
            {
                _revealWaitHandle?.Unregister(null);
                _revealEvent?.Dispose();
                _trayService?.Dispose();
                _swReader?.ReleaseConnection();
                _swConnector?.Dispose();
            }
            catch
            {
            }

            if (_singleInstanceMutex != null)
            {
                try
                {
                    _singleInstanceMutex.ReleaseMutex();
                }
                catch
                {
                }

                _singleInstanceMutex.Dispose();
                _singleInstanceMutex = null;
            }

            base.OnExit(e);
        }

        private void RunComparisonFlow()
        {
            if (_dockViewModel.IsBusy)
            {
                return;
            }

            if (!_options.IncludeDetails && !_options.IncludeAssemblies && !_options.IncludePurchased)
            {
                MessageBox.Show(
                    "Выберите хотя бы одну категорию для сверки (Детали, Сборочные единицы или Комплектующие).",
                    "SwExcelBomChecker",
                    MessageBoxButton.OK,
                    MessageBoxImage.Information);
                return;
            }

            _dockViewModel.IsBusy = true;
            _dockWindow.SetOperationLock(true);

            try
            {
                List<ExcelWorkbookInfo> openWorkbooks;
                try
                {
                    Mouse.OverrideCursor = Cursors.Wait;
                    openWorkbooks = _excelReader.GetOpenWorkbooks();
                }
                finally
                {
                    Mouse.OverrideCursor = null;
                }

                if (openWorkbooks.Count == 0)
                {
                    MessageBox.Show(
                        "Не найдено ни одной открытой таблицы Excel. Откройте файл спецификации в Excel и повторите попытку.",
                        "SwExcelBomChecker",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return;
                }

                ExcelWorkbookInfo chosenWorkbook;
                string chosenSheetName;

                if (openWorkbooks.Count == 1)
                {
                    chosenWorkbook = openWorkbooks[0];
                    chosenSheetName = chosenWorkbook.ActiveSheetName;
                }
                else
                {
                    var picker = new WorkbookPickerWindow
                    {
                        WindowStartupLocation = WindowStartupLocation.CenterScreen,
                        Topmost = true
                    };

                    var pickerVm = new WorkbookPickerViewModel(
                        _excelReader,
                        openWorkbooks,
                        _lastSelectedWorkbookId,
                        dialogResult => picker.DialogResult = dialogResult);

                    picker.DataContext = pickerVm;

                    if (picker.ShowDialog() != true || pickerVm.SelectedWorkbook == null)
                    {
                        return;
                    }

                    chosenWorkbook = pickerVm.SelectedWorkbook;
                    chosenSheetName = pickerVm.SelectedSheetName;
                }

                _lastSelectedWorkbookId = chosenWorkbook.Id;

                Mouse.OverrideCursor = Cursors.Wait;
                SwAssemblyReadResult swResult = _swReader.ReadActiveAssembly(_options);
                ExcelSheetReadResult excelResult = _excelReader.ReadWorkbookSheet(chosenWorkbook, chosenSheetName, _options);
                List<ComparisonResultItem> results = _comparisonEngine.Compare(swResult.Items, excelResult.Items, _options);
                Mouse.OverrideCursor = null;

                ShowResultsWindow(swResult, excelResult, results);
            }
            catch (ExcelBusyException ex)
            {
                Mouse.OverrideCursor = null;
                MessageBox.Show(ex.Message, "SwExcelBomChecker", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            catch (Exception ex)
            {
                Mouse.OverrideCursor = null;
                MessageBox.Show(ex.Message, "SwExcelBomChecker", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
            finally
            {
                Mouse.OverrideCursor = null;
                _dockViewModel.IsBusy = false;
                _dockWindow.SetOperationLock(false);
            }
        }

        private void ShowResultsWindow(
            SwAssemblyReadResult swResult,
            ExcelSheetReadResult excelResult,
            List<ComparisonResultItem> results)
        {
            if (_resultsWindow == null)
            {
                _resultsWindow = new ResultsWindow();
                _resultsViewModel = new ResultsViewModel(_swReader, _csvExporter, _options, _resultsWindow);
                _resultsWindow.DataContext = _resultsViewModel;
                _resultsWindow.Closed += (_, __) =>
                {
                    _resultsWindow = null;
                    _resultsViewModel = null;
                };
            }

            _resultsViewModel.LoadReport(swResult, excelResult, results);
            _dockViewModel.HasLastReport = true;
            _trayService.SetHasLastReport(true);

            if (!_resultsWindow.IsVisible)
            {
                _resultsWindow.Show();
            }

            if (_resultsWindow.WindowState == WindowState.Minimized)
            {
                _resultsWindow.WindowState = WindowState.Normal;
            }

            _resultsWindow.Activate();
        }

        private void OpenLastReportWindow()
        {
            if (_resultsWindow != null)
            {
                if (_resultsWindow.WindowState == WindowState.Minimized)
                {
                    _resultsWindow.WindowState = WindowState.Normal;
                }

                _resultsWindow.Show();
                _resultsWindow.Activate();
            }
        }

        private void OpenSettingsWindow()
        {
            if (_settingsWindow != null)
            {
                if (_settingsWindow.WindowState == WindowState.Minimized)
                {
                    _settingsWindow.WindowState = WindowState.Normal;
                }

                _settingsWindow.Activate();
                return;
            }

            _settingsWindow = new SettingsWindow();
            var vm = new SettingsViewModel(
                _options,
                _settingsService,
                _updateService,
                onSettingsChanged: () =>
                {
                    _dockViewModel.SyncOptionsFromExternalUpdate();
                    _trayService.SetAutoHideChecked(_options.AutoHideDock);
                    _dockWindow.RefreshPositionAndState();
                },
                exitAppAction: () => Shutdown(0));

            if (_startupUpdateResult != null)
            {
                vm.ApplyStartupUpdateCheckResult(_startupUpdateResult);
            }

            _settingsWindow.DataContext = vm;
            _settingsWindow.Closed += (_, __) => _settingsWindow = null;
            _settingsWindow.Show();
            _settingsWindow.Activate();
        }

        private static void SignalExistingInstanceToReveal()
        {
            try
            {
                if (EventWaitHandle.TryOpenExisting(RevealEventName, out EventWaitHandle ev))
                {
                    using (ev)
                    {
                        ev.Set();
                    }
                }
            }
            catch
            {
            }
        }
    }
}
