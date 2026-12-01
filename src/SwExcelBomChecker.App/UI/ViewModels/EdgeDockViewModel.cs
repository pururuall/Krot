using System;
using System.Windows.Input;
using System.Windows.Media;
using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services;

namespace SwExcelBomChecker.UI.ViewModels
{
    public enum DockVisualState
    {
        Hidden,
        Collapsed,
        Expanded
    }

    public sealed class EdgeDockViewModel : ViewModelBase
    {
        private readonly ComparisonOptions _options;
        private readonly SettingsService _settingsService;

        private DockVisualState _visualState = DockVisualState.Collapsed;
        private bool _isSolidWorksRunning;
        private int _openExcelCount;
        private string _solidWorksStatusText = "SolidWorks: не запущен";
        private string _excelStatusText = "Excel: 0 книг";
        private bool _hasLastReport;
        private bool _isBusy;

        private Brush _dockBackgroundBrush;
        private Brush _dockBorderBrush;
        private Brush _dockCardBrush;
        private Brush _dockPrimaryTextBrush;
        private Brush _dockSecondaryTextBrush;

        public event Action RunComparisonRequested;
        public event Action OpenSettingsRequested;
        public event Action OpenLastReportRequested;
        public event Action<bool> AutoHideChanged;

        public EdgeDockViewModel(ComparisonOptions options, SettingsService settingsService)
        {
            _options = options ?? throw new ArgumentNullException(nameof(options));
            _settingsService = settingsService ?? throw new ArgumentNullException(nameof(settingsService));

            _visualState = _options.AutoHideDock && !_options.DockPinnedVisible
                ? DockVisualState.Hidden
                : DockVisualState.Collapsed;

            RunComparisonCommand = new RelayCommand(() => RunComparisonRequested?.Invoke(), () => !IsBusy);
            OpenSettingsCommand = new RelayCommand(() => OpenSettingsRequested?.Invoke());
            OpenLastReportCommand = new RelayCommand(() => OpenLastReportRequested?.Invoke(), () => HasLastReport);
            TogglePinCommand = new RelayCommand(() => IsPinned = !IsPinned);

            RefreshColorTheme();
        }

        public ICommand RunComparisonCommand { get; }
        public ICommand OpenSettingsCommand { get; }
        public ICommand OpenLastReportCommand { get; }
        public ICommand TogglePinCommand { get; }

        public Brush DockBackgroundBrush { get => _dockBackgroundBrush; private set => SetProperty(ref _dockBackgroundBrush, value); }
        public Brush DockBorderBrush { get => _dockBorderBrush; private set => SetProperty(ref _dockBorderBrush, value); }
        public Brush DockCardBrush { get => _dockCardBrush; private set => SetProperty(ref _dockCardBrush, value); }
        public Brush DockPrimaryTextBrush { get => _dockPrimaryTextBrush; private set => SetProperty(ref _dockPrimaryTextBrush, value); }
        public Brush DockSecondaryTextBrush { get => _dockSecondaryTextBrush; private set => SetProperty(ref _dockSecondaryTextBrush, value); }

        public DockVisualState VisualState
        {
            get => _visualState;
            set
            {
                if (SetProperty(ref _visualState, value))
                {
                    OnPropertyChanged(nameof(IsHidden));
                    OnPropertyChanged(nameof(IsCollapsed));
                    OnPropertyChanged(nameof(IsExpanded));
                }
            }
        }

        public bool IsHidden => VisualState == DockVisualState.Hidden;
        public bool IsCollapsed => VisualState == DockVisualState.Collapsed;
        public bool IsExpanded => VisualState == DockVisualState.Expanded;

        public bool AutoHideDock
        {
            get => _options.AutoHideDock;
            set
            {
                if (_options.AutoHideDock != value)
                {
                    _options.AutoHideDock = value;
                    OnPropertyChanged();
                    _settingsService.Save(_options);
                    AutoHideChanged?.Invoke(value);
                }
            }
        }

        public bool IsPinned
        {
            get => _options.DockPinnedVisible;
            set
            {
                if (_options.DockPinnedVisible != value)
                {
                    _options.DockPinnedVisible = value;
                    OnPropertyChanged();
                    OnPropertyChanged(nameof(PinTooltip));
                    _settingsService.Save(_options);
                }
            }
        }

        public string PinTooltip => IsPinned
            ? "Открепить панель (разрешить скрытие)"
            : "Закрепить панель на экране";

        public bool IsSolidWorksRunning
        {
            get => _isSolidWorksRunning;
            private set => SetProperty(ref _isSolidWorksRunning, value);
        }

        public int OpenExcelCount
        {
            get => _openExcelCount;
            private set
            {
                if (SetProperty(ref _openExcelCount, value))
                {
                    OnPropertyChanged(nameof(ExcelOrb1Active));
                    OnPropertyChanged(nameof(ExcelOrb2Active));
                    OnPropertyChanged(nameof(ExcelOrb3Active));
                    OnPropertyChanged(nameof(ExcelOrb4Active));
                }
            }
        }

        public bool ExcelOrb1Active => OpenExcelCount >= 1;
        public bool ExcelOrb2Active => OpenExcelCount >= 2;
        public bool ExcelOrb3Active => OpenExcelCount >= 3;
        public bool ExcelOrb4Active => OpenExcelCount >= 4;

        public string SolidWorksStatusText { get => _solidWorksStatusText; private set => SetProperty(ref _solidWorksStatusText, value); }
        public string ExcelStatusText { get => _excelStatusText; private set => SetProperty(ref _excelStatusText, value); }

        public bool HasLastReport
        {
            get => _hasLastReport;
            set { if (SetProperty(ref _hasLastReport, value)) RelayCommand.RaiseCanExecuteChanged(); }
        }

        public bool IsBusy
        {
            get => _isBusy;
            set { if (SetProperty(ref _isBusy, value)) RelayCommand.RaiseCanExecuteChanged(); }
        }

        public bool IncludeDetails
        {
            get => _options.IncludeDetails;
            set { if (_options.IncludeDetails != value) { _options.IncludeDetails = value; OnPropertyChanged(); _settingsService.Save(_options); } }
        }

        public bool IncludeAssemblies
        {
            get => _options.IncludeAssemblies;
            set { if (_options.IncludeAssemblies != value) { _options.IncludeAssemblies = value; OnPropertyChanged(); _settingsService.Save(_options); } }
        }

        public bool IncludePurchased
        {
            get => _options.IncludePurchased;
            set { if (_options.IncludePurchased != value) { _options.IncludePurchased = value; OnPropertyChanged(); _settingsService.Save(_options); } }
        }

        public bool UnifyCyrillicLatin
        {
            get => _options.UnifyCyrillicLatin;
            set { if (_options.UnifyCyrillicLatin != value) { _options.UnifyCyrillicLatin = value; OnPropertyChanged(); _settingsService.Save(_options); } }
        }

        public bool CompareNamesOnly
        {
            get => _options.CompareNamesOnly;
            set { if (_options.CompareNamesOnly != value) { _options.CompareNamesOnly = value; OnPropertyChanged(); _settingsService.Save(_options); } }
        }

        public void ApplyLiveStatus(LiveStatusSnapshot snapshot)
        {
            if (snapshot == null)
            {
                return;
            }

            IsSolidWorksRunning = snapshot.IsSolidWorksRunning;
            OpenExcelCount = snapshot.OpenExcelWindowCount;

            SolidWorksStatusText = snapshot.IsSolidWorksRunning
                ? "SolidWorks 2024: запущен"
                : "SolidWorks 2024: не запущен";

            ExcelStatusText = snapshot.OpenExcelWindowCount == 0
                ? "Excel: открытых окон нет"
                : $"Excel: открыто окон — {snapshot.OpenExcelWindowCount}";
        }

        public void SyncOptionsFromExternalUpdate()
        {
            RefreshColorTheme();
            OnPropertyChanged(nameof(AutoHideDock));
            OnPropertyChanged(nameof(IsPinned));
            OnPropertyChanged(nameof(IncludeDetails));
            OnPropertyChanged(nameof(IncludeAssemblies));
            OnPropertyChanged(nameof(IncludePurchased));
            OnPropertyChanged(nameof(UnifyCyrillicLatin));
            OnPropertyChanged(nameof(CompareNamesOnly));
        }

        public static Color ParseHexOrDefault(string hex, Color fallback)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(hex))
                {
                    object c = ColorConverter.ConvertFromString(hex.Trim());
                    if (c is Color parsed)
                    {
                        return parsed;
                    }
                }
            }
            catch
            {
            }

            return fallback;
        }

        public static bool IsLightColor(Color c)
        {
            double luminance = (0.299 * c.R + 0.587 * c.G + 0.114 * c.B) / 255.0;
            return luminance > 0.58;
        }

        private void RefreshColorTheme()
        {
            Color baseColor = ParseHexOrDefault(_options.DockColorHex, Color.FromRgb(0x16, 0x18, 0x1D));
            bool light = IsLightColor(baseColor);

            var bg = new SolidColorBrush(Color.FromArgb(242, baseColor.R, baseColor.G, baseColor.B));
            bg.Freeze();
            DockBackgroundBrush = bg;

            if (light)
            {
                DockBorderBrush = CreateFrozenBrush(Color.FromArgb(90, 15, 23, 42));
                DockCardBrush = CreateFrozenBrush(Color.FromArgb(22, 15, 23, 42));
                DockPrimaryTextBrush = CreateFrozenBrush(Color.FromRgb(0x0F, 0x17, 0x2A));
                DockSecondaryTextBrush = CreateFrozenBrush(Color.FromRgb(0x47, 0x55, 0x69));
            }
            else
            {
                DockBorderBrush = CreateFrozenBrush(Color.FromArgb(140, 100, 116, 139));
                DockCardBrush = CreateFrozenBrush(Color.FromArgb(95, 11, 13, 18));
                DockPrimaryTextBrush = CreateFrozenBrush(Color.FromRgb(0xF8, 0xFA, 0xFC));
                DockSecondaryTextBrush = CreateFrozenBrush(Color.FromRgb(0x94, 0xA3, 0xB8));
            }
        }

        private static Brush CreateFrozenBrush(Color c)
        {
            var b = new SolidColorBrush(c);
            b.Freeze();
            return b;
        }
    }
}
