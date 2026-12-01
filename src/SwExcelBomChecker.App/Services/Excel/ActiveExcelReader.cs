using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using SwExcelBomChecker.Models;

namespace SwExcelBomChecker.Services.Excel
{
    /// <summary>
    /// Читает открытую книгу и лист Excel одним bulk-вызовом UsedRange.Value2
    /// с жёстким соблюдением Two-Dot Rule и полным освобождением COM-объектов.
    /// </summary>
    public sealed class ActiveExcelReader : IExcelReader
    {
        private const int RpcECallRejected = unchecked((int)0x80010001);
        private const int XlCalculationManual = -4135;

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        public List<ExcelWorkbookInfo> GetOpenWorkbooks()
        {
            return ExcelInstanceEnumerator.GetOpenVisibleWorkbooks();
        }

        public ExcelSheetReadResult ReadWorkbookSheet(ExcelWorkbookInfo workbook, string sheetName, ComparisonOptions options)
        {
            if (workbook == null)
            {
                throw new ArgumentNullException(nameof(workbook));
            }

            ExcelSheetReadResult result = ReadInternal(workbook, sheetName, options ?? new ComparisonOptions());
            GC.Collect();
            GC.WaitForPendingFinalizers();
            return result;
        }

        private static ExcelSheetReadResult ReadInternal(
            ExcelWorkbookInfo targetWorkbook,
            string requestedSheetName,
            ComparisonOptions options)
        {
            string effectiveSheetName = string.IsNullOrWhiteSpace(requestedSheetName)
                ? targetWorkbook.ActiveSheetName
                : requestedSheetName;

            List<IntPtr> handles = ExcelInstanceEnumerator.FindExcel7WindowHandles();
            foreach (IntPtr hwnd in handles)
            {
                GetWindowThreadProcessId(hwnd, out uint pid);
                object appObj = null;
                object workbooksObj = null;

                try
                {
                    if (!ExcelInstanceEnumerator.TryGetApplicationFromExcel7(hwnd, out appObj))
                    {
                        continue;
                    }

                    dynamic app = appObj;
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
                            if (wbObj == null || !IsMatchingWorkbook(wbObj, (int)pid, targetWorkbook))
                            {
                                continue;
                            }

                            return ReadMatchedWorkbookSheet(appObj, wbObj, targetWorkbook, effectiveSheetName, options);
                        }
                        finally
                        {
                            ExcelInstanceEnumerator.ReleaseCom(wbObj);
                        }
                    }
                }
                catch (COMException ex) when (ex.HResult == RpcECallRejected)
                {
                    throw ExcelInstanceEnumerator.CreateBusyException(ex);
                }
                finally
                {
                    ExcelInstanceEnumerator.ReleaseCom(workbooksObj);
                    ExcelInstanceEnumerator.ReleaseCom(appObj);
                }
            }

            throw new InvalidOperationException(
                $"Выбранная книга Excel «{targetWorkbook.FileName}» не найдена или была закрыта. Обновите список книг и повторите попытку.");
        }

        private static ExcelSheetReadResult ReadMatchedWorkbookSheet(
            object appObj,
            object wbObj,
            ExcelWorkbookInfo targetWorkbook,
            string sheetName,
            ComparisonOptions options)
        {
            var result = new ExcelSheetReadResult
            {
                Workbook = targetWorkbook,
                SheetName = sheetName
            };

            object worksheetsObj = null;
            object sheetObj = null;
            object usedRangeObj = null;

            try
            {
                dynamic app = appObj;
                try
                {
                    int calcMode = (int)app.Calculation;
                    if (calcMode == XlCalculationManual)
                    {
                        result.IsManualCalculationMode = true;
                        result.Warnings.Add("В Excel включён ручной расчёт формул — часть вычисленных значений может быть не обновлена.");
                    }
                }
                catch
                {
                }

                dynamic wb = wbObj;
                worksheetsObj = wb.Worksheets;
                if (worksheetsObj == null)
                {
                    throw new InvalidOperationException($"Не удалось получить список листов книги «{targetWorkbook.FileName}».");
                }

                if (string.IsNullOrWhiteSpace(sheetName))
                {
                    sheetObj = wb.ActiveSheet;
                }
                else
                {
                    dynamic sheets = worksheetsObj;
                    sheetObj = sheets[sheetName];
                }

                if (sheetObj == null)
                {
                    throw new InvalidOperationException($"Лист «{sheetName}» не найден в книге «{targetWorkbook.FileName}».");
                }

                dynamic targetSheet = sheetObj;
                result.SheetName = Convert.ToString(targetSheet.Name) ?? sheetName;

                usedRangeObj = targetSheet.UsedRange;
                if (usedRangeObj == null)
                {
                    return result;
                }

                dynamic usedRange = usedRangeObj;
                int firstRow = (int)usedRange.Row;
                int firstCol = (int)usedRange.Column;
                object rawValues = usedRange.Value2;

                object[,] matrix = NormalizeToMatrix(rawValues);
                if (matrix == null)
                {
                    return result;
                }

                result.Items = ExcelValueParser.ParseAndAggregateSheet(
                    matrix,
                    firstRow,
                    firstCol,
                    options,
                    out int keyErrorCount,
                    result.Warnings);
                result.KeyFormulaErrorCount = keyErrorCount;

                return result;
            }
            catch (COMException ex) when (ex.HResult == RpcECallRejected)
            {
                throw ExcelInstanceEnumerator.CreateBusyException(ex);
            }
            catch (COMException ex)
            {
                throw new InvalidOperationException(
                    $"Ошибка чтения листа «{sheetName}» книги «{targetWorkbook.FileName}»: {ex.Message}",
                    ex);
            }
            finally
            {
                ExcelInstanceEnumerator.ReleaseCom(usedRangeObj);
                ExcelInstanceEnumerator.ReleaseCom(sheetObj);
                ExcelInstanceEnumerator.ReleaseCom(worksheetsObj);
            }
        }

        private static bool IsMatchingWorkbook(object wbObj, int processId, ExcelWorkbookInfo target)
        {
            dynamic wb = wbObj;
            string name = Convert.ToString(wb.Name) ?? string.Empty;
            string fullName = string.Empty;

            try
            {
                fullName = Convert.ToString(wb.FullName) ?? string.Empty;
            }
            catch
            {
            }

            if (!string.IsNullOrWhiteSpace(target.FullPath))
            {
                return string.Equals(fullName, target.FullPath, StringComparison.OrdinalIgnoreCase);
            }

            return processId == target.ProcessId &&
                   string.Equals(name, target.FileName, StringComparison.OrdinalIgnoreCase);
        }

        private static object[,] NormalizeToMatrix(object rawValues)
        {
            if (rawValues == null)
            {
                return null;
            }

            if (rawValues is object[,] matrix)
            {
                return matrix;
            }

            // Если UsedRange состоит из одной ячейки, Excel COM возвращает скаляр вместо 2D-массива
            return new object[,] { { rawValues } };
        }
    }
}
