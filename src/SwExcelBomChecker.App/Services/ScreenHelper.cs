using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows;
using System.Windows.Forms;
using System.Windows.Media;

namespace SwExcelBomChecker.Services
{
    public sealed class MonitorOption
    {
        public string DeviceName { get; set; } = string.Empty;
        public string DisplayName { get; set; } = string.Empty;
        public bool IsPrimary { get; set; }
    }

    public static class ScreenHelper
    {
        public static List<MonitorOption> GetAvailableMonitors()
        {
            var list = new List<MonitorOption>
            {
                new MonitorOption
                {
                    DeviceName = string.Empty,
                    DisplayName = "Основной монитор (авто)",
                    IsPrimary = true
                }
            };

            Screen[] screens = Screen.AllScreens;
            for (int i = 0; i < screens.Length; i++)
            {
                Screen s = screens[i];
                string primaryTag = s.Primary ? ", основной" : string.Empty;
                list.Add(new MonitorOption
                {
                    DeviceName = s.DeviceName,
                    DisplayName = $"Монитор {i + 1} ({s.Bounds.Width}×{s.Bounds.Height}{primaryTag})",
                    IsPrimary = s.Primary
                });
            }

            return list;
        }

        public static Screen ResolveTargetScreen(string deviceName)
        {
            Screen[] screens = Screen.AllScreens;
            if (!string.IsNullOrWhiteSpace(deviceName))
            {
                Screen matched = screens.FirstOrDefault(s =>
                    string.Equals(s.DeviceName, deviceName, StringComparison.OrdinalIgnoreCase));
                if (matched != null)
                {
                    return matched;
                }
            }

            return Screen.PrimaryScreen ?? screens.FirstOrDefault();
        }

        public static Rect GetWorkAreaDip(Screen screen, Visual visualForDpi)
        {
            if (screen == null)
            {
                return SystemParameters.WorkArea;
            }

            Rectangle px = screen.WorkingArea;
            PresentationSource source = visualForDpi != null ? PresentationSource.FromVisual(visualForDpi) : null;
            if (source?.CompositionTarget != null)
            {
                Matrix toDip = source.CompositionTarget.TransformFromDevice;
                System.Windows.Point topLeft = toDip.Transform(new System.Windows.Point(px.Left, px.Top));
                System.Windows.Point bottomRight = toDip.Transform(new System.Windows.Point(px.Right, px.Bottom));
                return new Rect(topLeft, bottomRight);
            }

            return new Rect(px.Left, px.Top, px.Width, px.Height);
        }
    }
}
