using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

namespace SwExcelBomChecker.Services
{
    public sealed class LiveStatusSnapshot
    {
        public bool IsSolidWorksRunning { get; set; }
        public string SolidWorksWindowTitle { get; set; } = string.Empty;
        public int OpenExcelWindowCount { get; set; }
    }

    /// <summary>
    /// Сверхлёгкий Win32-монитор статуса SolidWorks и Excel без COM-вызовов.
    /// Не блокирует ввод формул в Excel и не создаёт скрытых RCW-ссылок.
    /// </summary>
    public static class WindowStatusMonitor
    {
        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        public struct NativePoint
        {
            public int X;
            public int Y;
        }

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern bool GetCursorPos(out NativePoint lpPoint);

        public static LiveStatusSnapshot CaptureSnapshot()
        {
            var snapshot = new LiveStatusSnapshot();

            try
            {
                Process[] swProcs = Process.GetProcessesByName("SLDWORKS");
                foreach (Process p in swProcs)
                {
                    if (!p.HasExited)
                    {
                        snapshot.IsSolidWorksRunning = true;
                        if (string.IsNullOrWhiteSpace(snapshot.SolidWorksWindowTitle) &&
                            !string.IsNullOrWhiteSpace(p.MainWindowTitle))
                        {
                            snapshot.SolidWorksWindowTitle = p.MainWindowTitle;
                        }
                    }

                    p.Dispose();
                }
            }
            catch
            {
            }

            try
            {
                var xlMains = new List<IntPtr>();
                EnumWindows((hWnd, _) =>
                {
                    if (!IsWindowVisible(hWnd))
                    {
                        return true;
                    }

                    if (string.Equals(ReadClassName(hWnd), "XLMAIN", StringComparison.OrdinalIgnoreCase))
                    {
                        xlMains.Add(hWnd);
                    }

                    return true;
                }, IntPtr.Zero);

                int excelDocWindows = 0;
                foreach (IntPtr xlMain in xlMains)
                {
                    bool hasExcel7 = false;
                    EnumChildWindows(xlMain, (childHwnd, _) =>
                    {
                        if (string.Equals(ReadClassName(childHwnd), "EXCEL7", StringComparison.OrdinalIgnoreCase) &&
                            IsWindowVisible(childHwnd))
                        {
                            hasExcel7 = true;
                            return false;
                        }

                        return true;
                    }, IntPtr.Zero);

                    if (hasExcel7)
                    {
                        excelDocWindows++;
                    }
                }

                snapshot.OpenExcelWindowCount = excelDocWindows;
            }
            catch
            {
            }

            return snapshot;
        }

        private static string ReadClassName(IntPtr hWnd)
        {
            var sb = new StringBuilder(128);
            int len = GetClassName(hWnd, sb, sb.Capacity);
            return len > 0 ? sb.ToString() : string.Empty;
        }
    }
}
