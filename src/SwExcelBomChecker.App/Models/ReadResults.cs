using System.Collections.Generic;

namespace SwExcelBomChecker.Models
{
    public sealed class SwAssemblyReadResult
    {
        public string AssemblyName { get; set; } = string.Empty;
        public string AssemblyPath { get; set; } = string.Empty;
        public string ConfigurationName { get; set; } = string.Empty;
        public List<BomItem> Items { get; set; } = new List<BomItem>();
        public List<string> Warnings { get; set; } = new List<string>();
        public int LightweightCount { get; set; }
    }

    public sealed class ExcelSheetReadResult
    {
        public ExcelWorkbookInfo Workbook { get; set; } = new ExcelWorkbookInfo();
        public string SheetName { get; set; } = string.Empty;
        public bool IsManualCalculationMode { get; set; }
        public List<BomItem> Items { get; set; } = new List<BomItem>();
        public List<string> Warnings { get; set; } = new List<string>();
        public int KeyFormulaErrorCount { get; set; }
    }
}
