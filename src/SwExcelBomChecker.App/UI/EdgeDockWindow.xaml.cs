using System;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Threading;
using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services;
using SwExcelBomChecker.UI.ViewModels;

namespace SwExcelBomChecker.UI
{
    public partial class EdgeDockWindow : Window
    {
        private const int GwlExStyle = -20;
        private const int WsExToolWindow = 0x00000080;
        private const int WsExNoActivate = 0x08000000;

        // Константы плавности и антидребезга (адаптированы из Ejik)
        private const int HotEdgeDwellMs = 150;
        private const int HoverExpandDelayMs = 110;
        private const int LeaveHysteresisMs = 380;
        private const int HotEdgeWidthDip = 5;
        private const int LeaveBufferDip = 18;

        private readonly ComparisonOptions _options;
        private readonly EdgeDockViewModel _viewModel;
        private readonly DispatcherTimer _cursorWatchTimer;

        private DateTime? _hotEdgeEnteredAt;
        private DateTime? _pillHoverSince;
        private DateTime? _leftPanelSince;
        private DateTime _lastStatusPollUtc = DateTime.MinValue;
        private bool _isLockedOpen;
        private DockEdgeSide _appliedSide;

        public event Action<LiveStatusSnapshot> StatusPolled;

        [DllImport("user32.dll", EntryPoint = "GetWindowLongPtrW")]
        private static extern IntPtr GetWindowLongPtr64(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtrW")]
        private static extern IntPtr SetWindowLongPtr64(IntPtr hWnd, int nIndex, IntPtr dwNewLong);

        public EdgeDockWindow(ComparisonOptions options, EdgeDockViewModel viewModel)
        {
            _options = options ?? throw new ArgumentNullException(nameof(options));
            _viewModel = viewModel ?? throw new ArgumentNullException(nameof(viewModel));

            InitializeComponent();
            DataContext = _viewModel;

            _cursorWatchTimer = new DispatcherTimer
            {
                Interval = TimeSpan.FromMilliseconds(45)
            };
            _cursorWatchTimer.Tick += CursorWatchTimer_Tick;

            SourceInitialized += (_, __) =>
            {
                ApplyNoActivateToolWindowStyle();
                ApplySideGeometry();
                PositionAtTargetEdge();
                ApplyVisualStateImmediate(_viewModel.VisualState);
                _cursorWatchTimer.Start();
            };

            Loaded += (_, __) =>
            {
                ApplySideGeometry();
                PositionAtTargetEdge();
            };

            DpiChanged += (_, __) => PositionAtTargetEdge();
        }

        public void SetOperationLock(bool locked)
        {
            _isLockedOpen = locked;
            if (locked && _viewModel.VisualState == DockVisualState.Hidden)
            {
                TransitionToState(DockVisualState.Expanded);
            }
        }

        public void RevealAndExpand()
        {
            _leftPanelSince = null;
            TransitionToState(DockVisualState.Expanded);
        }

        public void RefreshPositionAndState()
        {
            bool sideChanged = _appliedSide != _options.DockSide;
            ApplySideGeometry();
            PositionAtTargetEdge();

            if (sideChanged)
            {
                ApplyVisualStateImmediate(_viewModel.VisualState);
            }

            if (!_options.AutoHideDock && _viewModel.VisualState == DockVisualState.Hidden)
            {
                TransitionToState(DockVisualState.Collapsed);
            }
            else if (_options.AutoHideDock && !_options.DockPinnedVisible && _viewModel.VisualState == DockVisualState.Collapsed && !_isLockedOpen)
            {
                TransitionToState(DockVisualState.Hidden);
            }
        }

        private void ApplyNoActivateToolWindowStyle()
        {
            IntPtr hwnd = new WindowInteropHelper(this).Handle;
            if (hwnd == IntPtr.Zero)
            {
                return;
            }

            long exStyle = GetWindowLongPtr64(hwnd, GwlExStyle).ToInt64();
            exStyle |= WsExToolWindow | WsExNoActivate;
            SetWindowLongPtr64(hwnd, GwlExStyle, new IntPtr(exStyle));
        }

        private void ApplySideGeometry()
        {
            _appliedSide = _options.DockSide;
            bool isLeft = _appliedSide == DockEdgeSide.Left;

            HorizontalAlignment align = isLeft ? HorizontalAlignment.Left : HorizontalAlignment.Right;
            CornerRadius radius = isLeft ? new CornerRadius(0, 12, 12, 0) : new CornerRadius(12, 0, 0, 12);
            Thickness border = isLeft ? new Thickness(0, 1, 1, 1) : new Thickness(1, 1, 0, 1);
            Point origin = isLeft ? new Point(0, 0.5) : new Point(1, 0.5);

            PillContainer.HorizontalAlignment = align;
            PillContainer.CornerRadius = radius;
            PillContainer.BorderThickness = border;
            PillContainer.RenderTransformOrigin = origin;

            ExpandedPanel.HorizontalAlignment = align;
            ExpandedPanel.CornerRadius = radius;
            ExpandedPanel.BorderThickness = border;
        }

        public void PositionAtTargetEdge()
        {
            var screen = ScreenHelper.ResolveTargetScreen(_options.DockMonitorDeviceName);
            Rect workArea = ScreenHelper.GetWorkAreaDip(screen, this);
            double ratio = Math.Max(0.10, Math.Min(0.90, _options.DockVerticalRatio));

            Left = _options.DockSide == DockEdgeSide.Left
                ? workArea.Left
                : workArea.Right - Width;

            double top = workArea.Top + (workArea.Height - Height) * ratio;
            Top = Math.Max(workArea.Top, Math.Min(workArea.Bottom - Height, top));
        }

        private void CursorWatchTimer_Tick(object sender, EventArgs e)
        {
            DateTime now = DateTime.UtcNow;

            if ((now - _lastStatusPollUtc).TotalMilliseconds >= 1200)
            {
                _lastStatusPollUtc = now;
                LiveStatusSnapshot snapshot = WindowStatusMonitor.CaptureSnapshot();
                _viewModel.ApplyLiveStatus(snapshot);
                StatusPolled?.Invoke(snapshot);
            }

            if (!WindowStatusMonitor.GetCursorPos(out WindowStatusMonitor.NativePoint rawCursor))
            {
                return;
            }

            Point cursorDip = ConvertScreenPixelsToDip(rawCursor.X, rawCursor.Y);
            Rect winRect = new Rect(Left, Top, Width, Height);
            bool isLeft = _options.DockSide == DockEdgeSide.Left;

            double pillBandTop = winRect.Top + (winRect.Height - 130) / 2.0;
            double pillBandBottom = pillBandTop + 130;

            bool inHotEdge = isLeft
                ? (cursorDip.X >= winRect.Left - 2 && cursorDip.X <= winRect.Left + HotEdgeWidthDip &&
                   cursorDip.Y >= pillBandTop && cursorDip.Y <= pillBandBottom)
                : (cursorDip.X >= winRect.Right - HotEdgeWidthDip && cursorDip.X <= winRect.Right + 2 &&
                   cursorDip.Y >= pillBandTop && cursorDip.Y <= pillBandBottom);

            Rect pillHitbox = isLeft
                ? new Rect(winRect.Left - 4, pillBandTop - 10, 34, 150)
                : new Rect(winRect.Right - 30, pillBandTop - 10, 34, 150);

            Rect panelHitbox = isLeft
                ? new Rect(winRect.Left - 4, winRect.Top - LeaveBufferDip, 325 + LeaveBufferDip, winRect.Height + LeaveBufferDip * 2)
                : new Rect(winRect.Right - 325 - LeaveBufferDip, winRect.Top - LeaveBufferDip, 330 + LeaveBufferDip, winRect.Height + LeaveBufferDip * 2);

            bool inPill = pillHitbox.Contains(cursorDip);
            bool inActiveZone = _viewModel.VisualState == DockVisualState.Expanded
                ? panelHitbox.Contains(cursorDip)
                : inPill || inHotEdge;

            _cursorWatchTimer.Interval = TimeSpan.FromMilliseconds(
                inActiveZone || _viewModel.VisualState != DockVisualState.Hidden ? 30 : 90);

            if (_isLockedOpen)
            {
                _leftPanelSince = null;
                if (_viewModel.VisualState == DockVisualState.Hidden)
                {
                    TransitionToState(DockVisualState.Expanded);
                }
                return;
            }

            if (_viewModel.IsPinned)
            {
                if (_viewModel.VisualState == DockVisualState.Hidden)
                {
                    TransitionToState(DockVisualState.Collapsed);
                }
                else if (_viewModel.VisualState == DockVisualState.Collapsed)
                {
                    if (inPill)
                    {
                        _leftPanelSince = null;
                        if (_pillHoverSince == null) _pillHoverSince = now;
                        else if ((now - _pillHoverSince.Value).TotalMilliseconds >= HoverExpandDelayMs)
                        {
                            _pillHoverSince = null;
                            TransitionToState(DockVisualState.Expanded);
                        }
                    }
                    else
                    {
                        _pillHoverSince = null;
                    }
                }
                else if (_viewModel.VisualState == DockVisualState.Expanded)
                {
                    if (panelHitbox.Contains(cursorDip))
                    {
                        _leftPanelSince = null;
                    }
                    else
                    {
                        if (_leftPanelSince == null) _leftPanelSince = now;
                        else if ((now - _leftPanelSince.Value).TotalMilliseconds >= LeaveHysteresisMs)
                        {
                            _leftPanelSince = null;
                            TransitionToState(DockVisualState.Collapsed);
                        }
                    }
                }
                return;
            }

            switch (_viewModel.VisualState)
            {
                case DockVisualState.Hidden:
                    if (!_options.AutoHideDock)
                    {
                        TransitionToState(DockVisualState.Collapsed);
                        return;
                    }

                    if (inHotEdge)
                    {
                        if (_hotEdgeEnteredAt == null)
                        {
                            _hotEdgeEnteredAt = now;
                        }
                        else if ((now - _hotEdgeEnteredAt.Value).TotalMilliseconds >= HotEdgeDwellMs)
                        {
                            _hotEdgeEnteredAt = null;
                            _leftPanelSince = null;
                            TransitionToState(DockVisualState.Expanded);
                        }
                    }
                    else
                    {
                        _hotEdgeEnteredAt = null;
                    }
                    break;

                case DockVisualState.Collapsed:
                    if (inPill)
                    {
                        _leftPanelSince = null;
                        if (_pillHoverSince == null)
                        {
                            _pillHoverSince = now;
                        }
                        else if ((now - _pillHoverSince.Value).TotalMilliseconds >= HoverExpandDelayMs)
                        {
                            _pillHoverSince = null;
                            TransitionToState(DockVisualState.Expanded);
                        }
                    }
                    else
                    {
                        _pillHoverSince = null;
                        if (_options.AutoHideDock)
                        {
                            if (_leftPanelSince == null)
                            {
                                _leftPanelSince = now;
                            }
                            else if ((now - _leftPanelSince.Value).TotalMilliseconds >= LeaveHysteresisMs)
                            {
                                _leftPanelSince = null;
                                TransitionToState(DockVisualState.Hidden);
                            }
                        }
                    }
                    break;

                case DockVisualState.Expanded:
                    if (panelHitbox.Contains(cursorDip))
                    {
                        _leftPanelSince = null;
                    }
                    else
                    {
                        if (_leftPanelSince == null)
                        {
                            _leftPanelSince = now;
                        }
                        else if ((now - _leftPanelSince.Value).TotalMilliseconds >= LeaveHysteresisMs)
                        {
                            _leftPanelSince = null;
                            TransitionToState(_options.AutoHideDock ? DockVisualState.Hidden : DockVisualState.Collapsed);
                        }
                    }
                    break;
            }
        }

        private Point ConvertScreenPixelsToDip(int px, int py)
        {
            PresentationSource source = PresentationSource.FromVisual(this);
            if (source?.CompositionTarget != null)
            {
                return source.CompositionTarget.TransformFromDevice.Transform(new Point(px, py));
            }

            return new Point(px, py);
        }

        private void TransitionToState(DockVisualState targetState)
        {
            if (_viewModel.VisualState == targetState)
            {
                return;
            }

            _viewModel.VisualState = targetState;
            AnimateToState(targetState);
        }

        private void ApplyVisualStateImmediate(DockVisualState state)
        {
            double sign = _options.DockSide == DockEdgeSide.Left ? -1.0 : 1.0;

            switch (state)
            {
                case DockVisualState.Hidden:
                    PillTransform.X = 36 * sign;
                    PillContainer.Opacity = 0;
                    PillContainer.IsHitTestVisible = false;
                    PanelTransform.X = 330 * sign;
                    ExpandedPanel.Opacity = 0;
                    ExpandedPanel.IsHitTestVisible = false;
                    break;

                case DockVisualState.Collapsed:
                    PillTransform.X = 0;
                    PillContainer.Opacity = 1;
                    PillContainer.IsHitTestVisible = true;
                    PanelTransform.X = 330 * sign;
                    ExpandedPanel.Opacity = 0;
                    ExpandedPanel.IsHitTestVisible = false;
                    break;

                case DockVisualState.Expanded:
                    PillTransform.X = 36 * sign;
                    PillContainer.Opacity = 0;
                    PillContainer.IsHitTestVisible = false;
                    PanelTransform.X = 0;
                    ExpandedPanel.Opacity = 1;
                    ExpandedPanel.IsHitTestVisible = true;
                    break;
            }
        }

        private void AnimateToState(DockVisualState state)
        {
            double sign = _options.DockSide == DockEdgeSide.Left ? -1.0 : 1.0;
            var expandEase = new BackEase { EasingMode = EasingMode.EaseOut, Amplitude = 0.20 };
            var collapseEase = new CubicEase { EasingMode = EasingMode.EaseInOut };
            var expandDur = TimeSpan.FromMilliseconds(280);
            var collapseDur = TimeSpan.FromMilliseconds(220);

            switch (state)
            {
                case DockVisualState.Hidden:
                    PillContainer.IsHitTestVisible = false;
                    ExpandedPanel.IsHitTestVisible = false;
                    AnimateDouble(PillTransform, TranslateTransform.XProperty, 36 * sign, collapseDur, collapseEase);
                    AnimateDouble(PillContainer, OpacityProperty, 0, collapseDur, collapseEase);
                    AnimateDouble(PanelTransform, TranslateTransform.XProperty, 330 * sign, collapseDur, collapseEase);
                    AnimateDouble(ExpandedPanel, OpacityProperty, 0, TimeSpan.FromMilliseconds(160), collapseEase);
                    break;

                case DockVisualState.Collapsed:
                    PillContainer.IsHitTestVisible = true;
                    ExpandedPanel.IsHitTestVisible = false;
                    AnimateDouble(PillTransform, TranslateTransform.XProperty, 0, expandDur, expandEase);
                    AnimateDouble(PillContainer, OpacityProperty, 1, TimeSpan.FromMilliseconds(180), collapseEase);
                    AnimateDouble(PanelTransform, TranslateTransform.XProperty, 330 * sign, collapseDur, collapseEase);
                    AnimateDouble(ExpandedPanel, OpacityProperty, 0, TimeSpan.FromMilliseconds(160), collapseEase);
                    break;

                case DockVisualState.Expanded:
                    PillContainer.IsHitTestVisible = false;
                    ExpandedPanel.IsHitTestVisible = true;
                    AnimateDouble(PillTransform, TranslateTransform.XProperty, 36 * sign, TimeSpan.FromMilliseconds(140), collapseEase);
                    AnimateDouble(PillContainer, OpacityProperty, 0, TimeSpan.FromMilliseconds(120), collapseEase);
                    AnimateDouble(PanelTransform, TranslateTransform.XProperty, 0, expandDur, expandEase);
                    AnimateDouble(ExpandedPanel, OpacityProperty, 1, TimeSpan.FromMilliseconds(200), collapseEase);
                    break;
            }
        }

        private static void AnimateDouble(
            DependencyObject target,
            DependencyProperty property,
            double toValue,
            TimeSpan duration,
            IEasingFunction easing)
        {
            var anim = new DoubleAnimation
            {
                To = toValue,
                Duration = duration,
                EasingFunction = easing
            };

            if (target is UIElement ui)
            {
                ui.BeginAnimation(property, anim);
            }
            else if (target is Animatable animatable)
            {
                animatable.BeginAnimation(property, anim);
            }
        }
    }
}
