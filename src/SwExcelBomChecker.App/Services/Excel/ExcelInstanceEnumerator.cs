using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using SwExcelBomChecker.Models;

namespace SwExcelBomChecker.Services.Excel
{
    public sealed class ExcelBusyException : InvalidOperationException
    {
        public ExcelBusyException(string message, Exception inner = null)
            : base(message, inner)
        {
        }
    }

    /// <summary>
    /// Перечисляет все открытые видимые книги во всех запущенных процессах EXCEL.EXE
    /// через окна класса EXCEL7 + AccessibleObjectFromWindow(OBJID_NATIVEOM), строго соблюдая Two-Dot Rule.
    /// </summary>
    public static class ExcelInstanceEnumerator
    {
        private const uint ObjIdNativeOm = 0xFFFFFFF0;
        private const int RpcECallRejected = unchecked((int)0x80010001);
        private static readonly Guid IidIDispatch = new Guid("00020400-0000-0000-C000-000000000046");

        private delegate bool EnumWindowsProc(IntPtr hwnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromWindow(
            IntPtr hwnd,
            uint dwId,
            ref Guid riid,
            [MarshalAs(UnmanagedType.IDispatch)] out object ppvObject);

        public static List<ExcelWorkbookInfo> GetOpenVisibleWorkbooks()
        {
            List<ExcelWorkbookInfo> result = EnumerateInternal();
            GC.Collect();
            GC.WaitForPendingFinalizers();
            return result;
        }

        internal static List<IntPtr> FindExcel7WindowHandles()
        {
            var handles = new List<IntPtr>();
            var mainWindows = new List<IntPtr>();

            EnumWindows((hwnd, _) =>
            {
                if (!IsWindowVisible(hwnd))
                {
                    return true;
                }

                string className = GetWindowClassName(hwnd);
                if (string.Equals(className, "XLMAIN", StringComparison.OrdinalIgnoreCase))
                {
                    mainWindows.Add(hwnd);
                }

                return true;
            }, IntPtr.Zero);

            foreach (IntPtr xlMain in mainWindows)
            {
                EnumChildWindows(xlMain, (childHwnd, _) =>
                {
                    string childClass = GetWindowClassName(childHwnd);
                    if (string.Equals(childClass, "EXCEL7", StringComparison.OrdinalIgnoreCase))
                    {
                        handles.Add(childHwnd);
                    }

                    return true;
                }, IntPtr.Zero);
            }

            return handles;
        }

        internal static bool TryGetApplicationFromExcel7(IntPtr excel7Hwnd, out object excelApp)
        {
            excelApp = null;
            object windowObj = null;
            Guid iid = IidIDispatch;

            try
            {
                int hr = AccessibleObjectFromWindow(excel7Hwnd, ObjIdNativeOm, ref iid, out windowObj);
                if (hr != 0 || windowObj == null)
                {
                    return false;
                }

                dynamic winDyn = windowObj;
                excelApp = winDyn.Application;
                return excelApp != null;
            }
            catch (COMException ex) when (ex.HResult == RpcECallRejected)
            {
                throw CreateBusyException(ex);
            }
            finally
            {
                ReleaseCom(windowObj);
            }
        }

        internal static void ReleaseCom(object comObj)
        {
            if (comObj != null && Marshal.IsComObject(comObj))
            {
                try
                {
                    Marshal.ReleaseComObject(comObj);
                }
                catch
                {
                }
            }
        }

        internal static ExcelBusyException CreateBusyException(Exception inner)
        {
            return new ExcelBusyException(
                "Excel занят: сейчас редактируется ячейка или открыто диалоговое окно. Завершите редактирование (нажмите Enter или Esc в Excel) и повторите попытку.",
                inner);
        }

        private static List<ExcelWorkbookInfo> EnumerateInternal()
        {
            var result = new List<ExcelWorkbookInfo>();
            var seenWorkbookKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var seenApps = new HashSet<int>();

            List<IntPtr> excel7Handles = FindExcel7WindowHandles();
            foreach (IntPtr hwnd in excel7Handles)
            {
                GetWindowThreadProcessId(hwnd, out uint pid);
                object appObj = null;
                object workbooksObj = null;

                try
                {
                    if (!TryGetApplicationFromExcel7(hwnd, out appObj))
                    {
                        continue;
                    }

                    dynamic app = appObj;
                    int appHwnd = 0;
                    try
                    {
                        appHwnd = (int)app.Hwnd;
                    }
                    catch
                    {
                    }

                    if (appHwnd != 0 && !seenApps.Add(appHwnd))
                    {
                        continue;
                    }

                    workbooksObj = app.Workbooks;
                    if (workbooksObj == null)
                    {
                        continue;
                    }

                    dynamic workbooks = workbooksObj;
                    int wbCount = (int)workbooks.Count;

                    for (int i = 1; i <= wbCount; i++)
                    {
                        object wbObj = null;
                        try
                        {
                            wbObj = workbooks[i];
                            if (wbObj == null)
                            {
                                continue;
                            }

                            ExcelWorkbookInfo info = ExtractWorkbookInfo(wbObj, (int)pid, hwnd);
                            if (info == null)
                            {
                                continue;
                            }

                            if (seenWorkbookKeys.Add(info.Id))
                            {
                                result.Add(info);
                            }
                        }
                        finally
                        {
                            ReleaseCom(wbObj);
                        }
                    }
                }
                catch (COMException ex) when (ex.HResult == RpcECallRejected)
                {
                    throw CreateBusyException(ex);
                }
                finally
                {
                    ReleaseCom(workbooksObj);
                    ReleaseCom(appObj);
                }
            }

            return result;
        }

        private static ExcelWorkbookInfo ExtractWorkbookInfo(object wbObj, int processId, IntPtr windowHandle)
        {
            dynamic wb = wbObj;
            string name = Convert.ToString(wb.Name) ?? string.Empty;
            if (IsServiceOrAddinWorkbook(wb, name))
            {
                return null;
            }

            string caption = string.Empty;
            if (!HasAnyVisibleWindow(wbObj, out caption))
            {
                return null;
            }

            string fullName = string.Empty;
            try
            {
                fullName = Convert.ToString(wb.FullName) ?? string.Empty;
            }
            catch
            {
            }

            string fullPath = LooksLikeSavedPath(fullName) ? fullName : string.Empty;
            string id = !string.IsNullOrWhiteSpace(fullPath)
                ? $"PATH:{fullPath}"
                : $"PID:{processId}|NAME:{name}";

            var sheetNames = new List<string>();
            string activeSheetName = ReadSheetNames(wbObj, sheetNames);

            return new ExcelWorkbookInfo
            {
                Id = id,
                FileName = name,
                FullPath = fullPath,
                ActiveSheetName = activeSheetName,
                SelectedSheetName = activeSheetName,
                SheetNames = sheetNames,
                ProcessId = processId,
                WindowHandle = windowHandle,
                WindowCaption = caption
            };
        }

        private static bool IsServiceOrAddinWorkbook(dynamic wb, string name)
        {
            if (string.IsNullOrWhiteSpace(name))
            {
                return true;
            }

            if (string.Equals(name, "PERSONAL.XLSB", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "PERSONAL.XLS", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            string ext = Path.GetExtension(name);
            if (string.Equals(ext, ".xlam", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(ext, ".xla", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(ext, ".xll", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            try
            {
                bool isAddin = (bool)wb.IsAddin;
                if (isAddin)
                {
                    return true;
                }
            }
            catch
            {
            }

            return false;
        }

        private static bool HasAnyVisibleWindow(object wbObj, out string firstCaption)
        {
            firstCaption = string.Empty;
            object windowsObj = null;

            try
            {
                dynamic wb = wbObj;
                windowsObj = wb.Windows;
                if (windowsObj == null)
                {
                    return false;
                }

                dynamic windows = windowsObj;
                int count = (int)windows.Count;
                if (count <= 0)
                {
                    return false;
                }

                for (int i = 1; i <= count; i++)
                {
                    object winObj = null;
                    try
                    {
                        winObj = windows[i];
                        if (winObj == null)
                        {
                            continue;
                        }

                        dynamic win = winObj;
                        bool isVisible = (bool)win.Visible;
                        if (isVisible)
                        {
                            try
                            {
                                firstCaption = Convert.ToString(win.Caption) ?? string.Empty;
                            }
                            catch
                            {
                            }

                            return true;
                        }
                    }
                    finally
                    {
                        ReleaseCom(winObj);
                    }
                }

                return false;
            }
            finally
            {
                ReleaseCom(windowsObj);
            }
        }

        private static string ReadSheetNames(object wbObj, List<string> sheetNames)
        {
            string activeName = string.Empty;
            object activeSheetObj = null;
            object worksheetsObj = null;

            try
            {
                dynamic wb = wbObj;
                activeSheetObj = wb.ActiveSheet;
                if (activeSheetObj != null)
                {
                    dynamic active = activeSheetObj;
                    activeName = Convert.ToString(active.Name) ?? string.Empty;
                }

                worksheetsObj = wb.Worksheets;
                if (worksheetsObj != null)
                {
                    dynamic sheets = worksheetsObj;
                    int count = (int)sheets.Count;
                    for (int i = 1; i <= count; i++)
                    {
                        object sheetObj = null;
                        try
                        {
                            sheetObj = sheets[i];
                            if (sheetObj == null)
                            {
                                continue;
                            }

                            dynamic sheet = sheetObj;
                            string sheetName = Convert.ToString(sheet.Name) ?? string.Empty;
                            if (!string.IsNullOrEmpty(sheetName))
                            {
                                sheetNames.Add(sheetName);
                            }
                        }
                        finally
                        {
                            ReleaseCom(sheetObj);
                        }
                    }
                }
            }
            finally
            {
                ReleaseCom(worksheetsObj);
                ReleaseCom(activeSheetObj);
            }

            if (string.IsNullOrEmpty(activeName) && sheetNames.Count > 0)
            {
                activeName = sheetNames[0];
            }

            return activeName;
        }

        private static bool LooksLikeSavedPath(string fullName)
        {
            if (string.IsNullOrWhiteSpace(fullName))
            {
                return false;
            }

            return fullName.IndexOf('\\') >= 0 || fullName.IndexOf('/') >= 0 || fullName.IndexOf(':') >= 0;
        }

        private static string GetWindowClassName(IntPtr hwnd)
        {
            var sb = new StringBuilder(128);
            int len = GetClassName(hwnd, sb, sb.Capacity);
            return len > 0 ? sb.ToString() : string.Empty;
        }
    }
}
