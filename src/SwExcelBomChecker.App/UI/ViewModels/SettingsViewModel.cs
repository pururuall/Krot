using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using Microsoft.Win32;
using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services;

namespace SwExcelBomChecker.UI.ViewModels
{
    public enum SettingsSection
    {
        General,
        Excel,
        SolidWorks,
        Comparison,
        Updates
    }

    public sealed class ColorSwatchOption : ViewModelBase
    {
        private bool _isSelected;
        public string Hex { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public Brush FillBrush { get; set; }
        public bool IsSelected { get => _isSelected; set => SetProperty(ref _isSelected, value); }
    }

    public sealed class SettingsViewModel : ViewModelBase
    {
        private const string RunRegistryPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
        private const string RunValueName = "SwExcelBomChecker";
        public const string OfficialGitHubRepository = "pururuall/Krot";

        private readonly ComparisonOptions _options;
        private readonly SettingsService _settingsService;
        private readonly GitHubUpdateService _updateService;
        private readonly Action _onSettingsChanged;
        private readonly Action _exitAppAction;

        private SettingsSection _activeSection = SettingsSection.General;
        private List<MonitorOption> _availableMonitors;
        private bool _isCheckingUpdates;
        private bool _isInstallingUpdate;
        private string _updateStatusMessage = "Нажмите «Проверить обновления» для поиска новых релизов.";
        private UpdateCheckResult _latestRelease;
        private Brush _previewDockBrush;

        public SettingsViewModel(
            ComparisonOptions options,
            SettingsService settingsService,
            GitHubUpdateService updateService,
            Action onSettingsChanged,
            Action exitAppAction)
        {
            _options = options ?? throw new ArgumentNullException(nameof(options));
            _settingsService = settingsService ?? throw new ArgumentNullException(nameof(settingsService));
            _updateService = updateService ?? new GitHubUpdateService();
            _onSettingsChanged = onSettingsChanged;
            _exitAppAction = exitAppAction;

            _availableMonitors = ScreenHelper.GetAvailableMonitors();
            ColorSwatches = BuildColorSwatches();

            SelectSectionCommand = new RelayCommand(p =>
            {
                if (p is SettingsSection s) ActiveSection = s;
                else if (p != null && Enum.TryParse(p.ToString(), out SettingsSection parsed)) ActiveSection = parsed;
            });

            SetSideCommand = new RelayCommand(p =>
            {
                if (p != null && Enum.TryParse(p.ToString(), out DockEdgeSide side)) DockSide = side;
            });

            SelectSwatchCommand = new RelayCommand(p =>
            {
                if (p is ColorSwatchOption sw) DockColorHex = sw.Hex;
            });

            OpenCustomColorPickerCommand = new RelayCommand(OpenCustomColorPicker);

            RefreshMonitorsCommand = new RelayCommand(() =>
            {
                AvailableMonitors = ScreenHelper.GetAvailableMonitors();
                OnPropertyChanged(nameof(SelectedMonitorDeviceName));
            });

            ResetDefaultsCommand = new RelayCommand(ResetToDefaults);
            CheckUpdatesCommand = new RelayCommand(CheckUpdatesAsync, () => !IsCheckingUpdates && !IsInstallingUpdate);
            InstallUpdateCommand = new RelayCommand(InstallUpdateAsync, () => CanInstallUpdate);
            OpenReleasePageCommand = new RelayCommand(OpenReleasePage, () => HasReleaseUrl);
            ExitApplicationCommand = new RelayCommand(() => _exitAppAction?.Invoke());

            SyncPreviewAndSwatches();
        }

        public List<ColorSwatchOption> ColorSwatches { get; }

        public ICommand SelectSectionCommand { get; }
        public ICommand SetSideCommand { get; }
        public ICommand SelectSwatchCommand { get; }
        public ICommand OpenCustomColorPickerCommand { get; }
        public ICommand RefreshMonitorsCommand { get; }
        public ICommand ResetDefaultsCommand { get; }
        public ICommand CheckUpdatesCommand { get; }
        public ICommand InstallUpdateCommand { get; }
        public ICommand OpenReleasePageCommand { get; }
        public ICommand ExitApplicationCommand { get; }

        public SettingsSection ActiveSection
        {
            get => _activeSection;
            set
            {
                if (SetProperty(ref _activeSection, value))
                {
                    OnPropertyChanged(nameof(IsGeneralActive));
                    OnPropertyChanged(nameof(IsExcelActive));
                    OnPropertyChanged(nameof(IsSolidWorksActive));
                    OnPropertyChanged(nameof(IsComparisonActive));
                    OnPropertyChanged(nameof(IsUpdatesActive));
                }
            }
        }

        public bool IsGeneralActive => ActiveSection == SettingsSection.General;
        public bool IsExcelActive => ActiveSection == SettingsSection.Excel;
        public bool IsSolidWorksActive => ActiveSection == SettingsSection.SolidWorks;
        public bool IsComparisonActive => ActiveSection == SettingsSection.Comparison;
        public bool IsUpdatesActive => ActiveSection == SettingsSection.Updates;

        public string CurrentVersionText => $"v{GitHubUpdateService.GetCurrentVersion().ToString(3)}";

        public Brush PreviewDockBrush { get => _previewDockBrush; private set => SetProperty(ref _previewDockBrush, value); }

        public string DockColorHex
        {
            get => string.IsNullOrWhiteSpace(_options.DockColorHex) ? "#16181D" : _options.DockColorHex;
            set
            {
                string normalized = string.IsNullOrWhiteSpace(value) ? "#16181D" : value.Trim().ToUpperInvariant();
                if (!string.Equals(_options.DockColorHex, normalized, StringComparison.OrdinalIgnoreCase))
                {
                    _options.DockColorHex = normalized;
                    OnPropertyChanged();
                    SyncPreviewAndSwatches();
                    SaveAndNotify();
                }
            }
        }

        public List<MonitorOption> AvailableMonitors
        {
            get => _availableMonitors;
            private set => SetProperty(ref _availableMonitors, value);
        }

        public string SelectedMonitorDeviceName
        {
            get => _options.DockMonitorDeviceName ?? string.Empty;
            set
            {
                string next = value ?? string.Empty;
                if (!string.Equals(_options.DockMonitorDeviceName, next, StringComparison.OrdinalIgnoreCase))
                {
                    _options.DockMonitorDeviceName = next;
                    OnPropertyChanged();
                    SaveAndNotify();
                }
            }
        }

        public DockEdgeSide DockSide
        {
            get => _options.DockSide;
            set
            {
                if (_options.DockSide != value)
                {
                    _options.DockSide = value;
                    OnPropertyChanged();
                    OnPropertyChanged(nameof(IsLeftSide));
                    OnPropertyChanged(nameof(IsRightSide));
                    SaveAndNotify();
                }
            }
        }

        public bool IsLeftSide => DockSide == DockEdgeSide.Left;
        public bool IsRightSide => DockSide == DockEdgeSide.Right;

        public bool AutoHideDock
        {
            get => _options.AutoHideDock;
            set { if (_options.AutoHideDock != value) { _options.AutoHideDock = value; OnPropertyChanged(); SaveAndNotify(); } }
        }

        public bool Topmost
        {
            get => _options.Topmost;
            set { if (_options.Topmost != value) { _options.Topmost = value; OnPropertyChanged(); SaveAndNotify(); } }
        }

        public int DockVerticalPercent
        {
            get => (int)Math.Round(_options.DockVerticalRatio * 100.0);
            set
            {
                int clamped = Math.Max(10, Math.Min(90, value));
                double ratio = clamped / 100.0;
                if (Math.Abs(_options.DockVerticalRatio - ratio) > 0.001)
                {
                    _options.DockVerticalRatio = ratio;
                    OnPropertyChanged();
                    SaveAndNotify();
                }
            }
        }

        public bool StartWithWindows
        {
            get => IsAutoStartEnabled();
            set
            {
                SetAutoStart(value);
                OnPropertyChanged();
            }
        }

        // Excel
        public string ExcelKeyColumn
        {
            get => _options.ExcelKeyColumn;
            set { _options.ExcelKeyColumn = NormalizeCol(value, "A"); OnPropertyChanged(); SaveAndNotify(); }
        }

        public string ExcelReferenceColumn
        {
            get => _options.ExcelReferenceColumn;
            set { _options.ExcelReferenceColumn = NormalizeCol(value, "B"); OnPropertyChanged(); SaveAndNotify(); }
        }

        public bool ShowReferenceColumn
        {
            get => _options.ShowReferenceColumn;
            set { if (_options.ShowReferenceColumn != value) { _options.ShowReferenceColumn = value; OnPropertyChanged(); SaveAndNotify(); } }
        }

        public string ExcelCategoryColumn
        {
            get => _options.ExcelCategoryColumn;
            set { _options.ExcelCategoryColumn = NormalizeCol(value, "H"); OnPropertyChanged(); SaveAndNotify(); }
        }

        public string ExcelQuantityColumn
        {
            get => _options.ExcelQuantityColumn;
            set { _options.ExcelQuantityColumn = NormalizeCol(value, "I"); OnPropertyChanged(); SaveAndNotify(); }
        }

        public string ExcelUnitColumn
        {
            get => _options.ExcelUnitColumn;
            set { _options.ExcelUnitColumn = NormalizeCol(value, "J"); OnPropertyChanged(); SaveAndNotify(); }
        }

        public string ExcelStartRowText
        {
            get => _options.ExcelStartRow <= 0 ? "Авто" : _options.ExcelStartRow.ToString();
            set
            {
                int parsed = 0;
                if (!string.IsNullOrWhiteSpace(value) &&
                    !value.Trim().Equals("Авто", StringComparison.OrdinalIgnoreCase) &&
                    int.TryParse(value.Trim(), out int num) && num > 0)
                {
                    parsed = num;
                }

                _options.ExcelStartRow = parsed;
                OnPropertyChanged();
                SaveAndNotify();
            }
        }

        // SolidWorks
        public string SwKeyPropertiesText
        {
            get => string.Join(", ", _options.SwKeyPropertyNames ?? new List<string>());
            set { _options.SwKeyPropertyNames = SplitCommaList(value); OnPropertyChanged(); SaveAndNotify(); }
        }

        public string SwCategoryPropertiesText
        {
            get => string.Join(", ", _options.SwCategoryPropertyNames ?? new List<string>());
            set { _options.SwCategoryPropertyNames = SplitCommaList(value); OnPropertyChanged(); SaveAndNotify(); }
        }

        public string SwPurchasedKeywordsText
        {
            get => string.Join(", ", _options.SwPurchasedPathKeywords ?? new List<string>());
            set { _options.SwPurchasedPathKeywords = SplitCommaList(value); OnPropertyChanged(); SaveAndNotify(); }
        }

        public bool UseFileNameOnly
        {
            get => _options.UseFileNameOnly;
            set { if (_options.UseFileNameOnly != value) { _options.UseFileNameOnly = value; OnPropertyChanged(); SaveAndNotify(); } }
        }

        public bool UseConfigurationNameAsFallback
        {
            get => _options.UseConfigurationNameAsFallback;
            set { if (_options.UseConfigurationNameAsFallback != value) { _options.UseConfigurationNameAsFallback = value; OnPropertyChanged(); SaveAndNotify(); } }
        }

        public bool RespectExcludeFromBom
        {
            get => _options.RespectExcludeFromBom;
            set { if (_options.RespectExcludeFromBom != value) { _options.RespectExcludeFromBom = value; OnPropertyChanged(); SaveAndNotify(); } }
        }

        public bool RecursiveTraversal
        {
            get => _options.RecursiveTraversal;
            set { if (_options.RecursiveTraversal != value) { _options.RecursiveTraversal = value; OnPropertyChanged(); SaveAndNotify(); } }
        }

        // Сверка
        public bool UnifyCyrillicLatin
        {
            get => _options.UnifyCyrillicLatin;
            set { if (_options.UnifyCyrillicLatin != value) { _options.UnifyCyrillicLatin = value; OnPropertyChanged(); SaveAndNotify(); } }
        }

        public bool IgnoreCase
        {
            get => _options.IgnoreCase;
            set { if (_options.IgnoreCase != value) { _options.IgnoreCase = value; OnPropertyChanged(); SaveAndNotify(); } }
        }

        public bool IgnoreCategoryMismatchOnKeyMatch
        {
            get => _options.IgnoreCategoryMismatchOnKeyMatch;
            set { if (_options.IgnoreCategoryMismatchOnKeyMatch != value) { _options.IgnoreCategoryMismatchOnKeyMatch = value; OnPropertyChanged(); SaveAndNotify(); } }
        }

        // Автоматические обновления GitHub (pururuall/Krot)
        public bool CheckUpdatesOnStartup
        {
            get => _options.CheckUpdatesOnStartup;
            set { if (_options.CheckUpdatesOnStartup != value) { _options.CheckUpdatesOnStartup = value; OnPropertyChanged(); SaveAndNotify(); } }
        }

        public bool IsCheckingUpdates
        {
            get => _isCheckingUpdates;
            private set { if (SetProperty(ref _isCheckingUpdates, value)) RelayCommand.RaiseCanExecuteChanged(); }
        }

        public bool IsInstallingUpdate
        {
            get => _isInstallingUpdate;
            private set { if (SetProperty(ref _isInstallingUpdate, value)) RelayCommand.RaiseCanExecuteChanged(); }
        }

        public string UpdateStatusMessage
        {
            get => _updateStatusMessage;
            private set => SetProperty(ref _updateStatusMessage, value);
        }

        public bool IsUpdateAvailable => _latestRelease != null && _latestRelease.IsUpdateAvailable;
        public bool CanInstallUpdate => IsUpdateAvailable && !string.IsNullOrWhiteSpace(_latestRelease.ZipAssetUrl) && !IsInstallingUpdate;
        public bool HasReleaseUrl => _latestRelease != null && !string.IsNullOrWhiteSpace(_latestRelease.HtmlUrl);
        public string ReleaseNotesText => _latestRelease?.ReleaseNotes ?? string.Empty;

        public void ApplyStartupUpdateCheckResult(UpdateCheckResult result)
        {
            if (result == null)
            {
                return;
            }

            _latestRelease = result;
            UpdateStatusMessage = result.Message;
            OnPropertyChanged(nameof(IsUpdateAvailable));
            OnPropertyChanged(nameof(CanInstallUpdate));
            OnPropertyChanged(nameof(HasReleaseUrl));
            OnPropertyChanged(nameof(ReleaseNotesText));
            RelayCommand.RaiseCanExecuteChanged();
        }

        private void OpenCustomColorPicker()
        {
            Window owner = Application.Current.Windows.OfType<SettingsWindow>().FirstOrDefault();
            var picker = new ColorPickerWindow(DockColorHex)
            {
                Owner = owner
            };

            if (picker.ShowDialog() == true)
            {
                DockColorHex = picker.SelectedHex;
            }
        }

        private void SyncPreviewAndSwatches()
        {
            Color c = EdgeDockViewModel.ParseHexOrDefault(DockColorHex, Color.FromRgb(0x16, 0x18, 0x1D));
            var brush = new SolidColorBrush(c);
            brush.Freeze();
            PreviewDockBrush = brush;

            foreach (ColorSwatchOption sw in ColorSwatches)
            {
                sw.IsSelected = string.Equals(sw.Hex, DockColorHex, StringComparison.OrdinalIgnoreCase);
            }
        }

        private static List<ColorSwatchOption> BuildColorSwatches()
        {
            var presets = new[]
            {
                ("#16181D", "По умолчанию"),
                ("#232730", "Графит"),
                ("#162642", "Глубокий синий"),
                ("#2B1D52", "Тёмно-фиолетовый"),
                ("#143628", "Изумрудный"),
                ("#441925", "Бордовый"),
                ("#3A2A1E", "Тёплый тёмный"),
                ("#ECE6DA", "Кремовый"),
                ("#DCECE4", "Мятный"),
                ("#E4E2F5", "Лавандовый")
            };

            var list = new List<ColorSwatchOption>(presets.Length);
            foreach (var (hex, name) in presets)
            {
                Color color = EdgeDockViewModel.ParseHexOrDefault(hex, Color.FromRgb(0x16, 0x18, 0x1D));
                var brush = new SolidColorBrush(color);
                brush.Freeze();
                list.Add(new ColorSwatchOption
                {
                    Hex = hex,
                    Name = name,
                    FillBrush = brush
                });
            }

            return list;
        }

        private async void CheckUpdatesAsync()
        {
            IsCheckingUpdates = true;
            UpdateStatusMessage = "Проверка релизов на GitHub...";

            try
            {
                UpdateCheckResult res = await _updateService.CheckForUpdatesAsync(OfficialGitHubRepository);
                _latestRelease = res;
                UpdateStatusMessage = res.Message;
                OnPropertyChanged(nameof(IsUpdateAvailable));
                OnPropertyChanged(nameof(CanInstallUpdate));
                OnPropertyChanged(nameof(HasReleaseUrl));
                OnPropertyChanged(nameof(ReleaseNotesText));
                RelayCommand.RaiseCanExecuteChanged();
            }
            finally
            {
                IsCheckingUpdates = false;
            }
        }

        private async void InstallUpdateAsync()
        {
            if (!CanInstallUpdate)
            {
                return;
            }

            IsInstallingUpdate = true;
            UpdateStatusMessage = $"Загрузка {_latestRelease.ZipAssetName}...";

            try
            {
                await _updateService.DownloadAndLaunchUpdaterAsync(_latestRelease);
                UpdateStatusMessage = "Обновление загружено. Перезапуск программы...";
                Application.Current.Shutdown(0);
            }
            catch (Exception ex)
            {
                UpdateStatusMessage = $"Ошибка установки обновления: {ex.Message}";
            }
            finally
            {
                IsInstallingUpdate = false;
            }
        }

        private void OpenReleasePage()
        {
            if (!HasReleaseUrl)
            {
                return;
            }

            try
            {
                Process.Start(new ProcessStartInfo(_latestRelease.HtmlUrl) { UseShellExecute = true });
            }
            catch
            {
            }
        }

        private void ResetToDefaults()
        {
            var defaults = new ComparisonOptions();
            _options.AutoHideDock = defaults.AutoHideDock;
            _options.Topmost = defaults.Topmost;
            _options.DockVerticalRatio = defaults.DockVerticalRatio;
            _options.DockSide = defaults.DockSide;
            _options.DockMonitorDeviceName = defaults.DockMonitorDeviceName;
            _options.DockColorHex = defaults.DockColorHex;
            _options.ExcelKeyColumn = defaults.ExcelKeyColumn;
            _options.ExcelReferenceColumn = defaults.ExcelReferenceColumn;
            _options.ShowReferenceColumn = defaults.ShowReferenceColumn;
            _options.ExcelCategoryColumn = defaults.ExcelCategoryColumn;
            _options.ExcelQuantityColumn = defaults.ExcelQuantityColumn;
            _options.ExcelUnitColumn = defaults.ExcelUnitColumn;
            _options.ExcelStartRow = defaults.ExcelStartRow;
            _options.SwKeyPropertyNames = defaults.SwKeyPropertyNames;
            _options.SwCategoryPropertyNames = defaults.SwCategoryPropertyNames;
            _options.SwPurchasedPathKeywords = defaults.SwPurchasedPathKeywords;
            _options.UseFileNameOnly = defaults.UseFileNameOnly;
            _options.UseConfigurationNameAsFallback = defaults.UseConfigurationNameAsFallback;
            _options.RespectExcludeFromBom = defaults.RespectExcludeFromBom;
            _options.RecursiveTraversal = defaults.RecursiveTraversal;
            _options.UnifyCyrillicLatin = defaults.UnifyCyrillicLatin;
            _options.IgnoreCase = defaults.IgnoreCase;
            _options.IgnoreCategoryMismatchOnKeyMatch = defaults.IgnoreCategoryMismatchOnKeyMatch;

            SyncPreviewAndSwatches();
            OnPropertyChanged(string.Empty);
            SaveAndNotify();
        }

        private void SaveAndNotify()
        {
            _settingsService.Save(_options);
            _onSettingsChanged?.Invoke();
        }

        private static string NormalizeCol(string value, string fallback)
        {
            return string.IsNullOrWhiteSpace(value) ? fallback : value.Trim().ToUpperInvariant();
        }

        private static List<string> SplitCommaList(string csv)
        {
            if (string.IsNullOrWhiteSpace(csv))
            {
                return new List<string>();
            }

            return csv
                .Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(s => s.Trim())
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();
        }

        private static bool IsAutoStartEnabled()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(RunRegistryPath, writable: false))
                {
                    return key?.GetValue(RunValueName) != null;
                }
            }
            catch
            {
                return false;
            }
        }

        private static void SetAutoStart(bool enable)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(RunRegistryPath, writable: true)
                    ?? Registry.CurrentUser.CreateSubKey(RunRegistryPath))
                {
                    if (key == null)
                    {
                        return;
                    }

                    if (enable)
                    {
                        string exePath = Process.GetCurrentProcess().MainModule?.FileName;
                        if (!string.IsNullOrWhiteSpace(exePath))
                        {
                            key.SetValue(RunValueName, $"\"{exePath}\"");
                        }
                    }
                    else
                    {
                        key.DeleteValue(RunValueName, throwOnMissingValue: false);
                    }
                }
            }
            catch
            {
            }
        }
    }
}
