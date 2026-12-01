using System.Collections.Generic;
using SwExcelBomChecker.Models;

namespace SwExcelBomChecker.Services.Excel
{
    public interface IExcelReader
    {
        List<ExcelWorkbookInfo> GetOpenWorkbooks();
        ExcelSheetReadResult ReadWorkbookSheet(ExcelWorkbookInfo workbook, string sheetName, ComparisonOptions options);
    }
}
