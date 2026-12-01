using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace SwExcelBomChecker.UI
{
    public partial class ColorPickerWindow : Window
    {
        private double _hue;
        private double _sat = 0.6;
        private double _val = 0.3;
        private bool _draggingSv;
        private bool _suppressEvents;

        public Color SelectedColor { get; private set; }
        public string SelectedHex => $"#{SelectedColor.R:X2}{SelectedColor.G:X2}{SelectedColor.B:X2}";

        public ColorPickerWindow(string initialHex)
        {
            InitializeComponent();
            Color initial = ParseColorOrDefault(initialHex, Color.FromRgb(0x16, 0x18, 0x1D));
            RgbToHsv(initial, out _hue, out _sat, out _val);

            Loaded += (_, __) => SyncUiFromHsv();
        }

        private void SvCanvas_MouseDown(object sender, MouseButtonEventArgs e)
        {
            _draggingSv = true;
            SvCanvas.CaptureMouse();
            UpdateSvFromPoint(e.GetPosition(SvCanvas));
        }

        private void SvCanvas_MouseMove(object sender, MouseEventArgs e)
        {
            if (_draggingSv)
            {
                UpdateSvFromPoint(e.GetPosition(SvCanvas));
            }
        }

        private void SvCanvas_MouseUp(object sender, MouseButtonEventArgs e)
        {
            if (_draggingSv)
            {
                _draggingSv = false;
                SvCanvas.ReleaseMouseCapture();
            }
        }

        private void UpdateSvFromPoint(Point pt)
        {
            double w = Math.Max(1, SvCanvas.ActualWidth);
            double h = Math.Max(1, SvCanvas.ActualHeight);

            _sat = Math.Max(0, Math.Min(1, pt.X / w));
            _val = 1.0 - Math.Max(0, Math.Min(1, pt.Y / h));
            SyncUiFromHsv();
        }

        private void HueSlider_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
        {
            if (_suppressEvents)
            {
                return;
            }

            _hue = e.NewValue;
            SyncUiFromHsv();
        }

        private void RgbBox_LostFocus(object sender, RoutedEventArgs e)
        {
            if (_suppressEvents)
            {
                return;
            }

            if (byte.TryParse(RBox.Text, out byte r) &&
                byte.TryParse(GBox.Text, out byte g) &&
                byte.TryParse(BBox.Text, out byte b))
            {
                RgbToHsv(Color.FromRgb(r, g, b), out _hue, out _sat, out _val);
                SyncUiFromHsv();
            }
        }

        private void Apply_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = true;
        }

        private void SyncUiFromHsv()
        {
            _suppressEvents = true;

            Color pureHue = HsvToRgb(_hue, 1.0, 1.0);
            HueBaseBorder.Background = new SolidColorBrush(pureHue);

            SelectedColor = HsvToRgb(_hue, _sat, _val);
            PreviewOrb.Fill = new SolidColorBrush(SelectedColor);

            HueSlider.Value = _hue;
            RBox.Text = SelectedColor.R.ToString();
            GBox.Text = SelectedColor.G.ToString();
            BBox.Text = SelectedColor.B.ToString();

            double w = SvCanvas.ActualWidth > 0 ? SvCanvas.ActualWidth : 260;
            double h = SvCanvas.ActualHeight > 0 ? SvCanvas.ActualHeight : 170;
            Canvas.SetLeft(SvThumb, (_sat * w) - 7);
            Canvas.SetTop(SvThumb, ((1.0 - _val) * h) - 7);

            _suppressEvents = false;
        }

        private static Color ParseColorOrDefault(string hex, Color fallback)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(hex))
                {
                    object obj = ColorConverter.ConvertFromString(hex);
                    if (obj is Color c)
                    {
                        return c;
                    }
                }
            }
            catch
            {
            }

            return fallback;
        }

        private static Color HsvToRgb(double h, double s, double v)
        {
            double c = v * s;
            double x = c * (1 - Math.Abs((h / 60.0) % 2 - 1));
            double m = v - c;

            double r = 0, g = 0, b = 0;
            if (h < 60) { r = c; g = x; }
            else if (h < 120) { r = x; g = c; }
            else if (h < 180) { g = c; b = x; }
            else if (h < 240) { g = x; b = c; }
            else if (h < 300) { r = x; b = c; }
            else { r = c; b = x; }

            return Color.FromRgb(
                (byte)Math.Round((r + m) * 255),
                (byte)Math.Round((g + m) * 255),
                (byte)Math.Round((b + m) * 255));
        }

        private static void RgbToHsv(Color c, out double h, out double s, out double v)
        {
            double r = c.R / 255.0;
            double g = c.G / 255.0;
            double b = c.B / 255.0;
            double max = Math.Max(r, Math.Max(g, b));
            double min = Math.Min(r, Math.Min(g, b));
            double delta = max - min;

            h = 0;
            if (delta > 0.0001)
            {
                if (max == r) h = 60 * (((g - b) / delta) % 6);
                else if (max == g) h = 60 * (((b - r) / delta) + 2);
                else h = 60 * (((r - g) / delta) + 4);
                if (h < 0) h += 360;
            }

            s = max == 0 ? 0 : delta / max;
            v = max;
        }
    }
}
