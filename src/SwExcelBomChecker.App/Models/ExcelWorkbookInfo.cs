using System;
using System.Collections.Generic;
using System.IO;

namespace SwExcelBomChecker.Models
{
    /// <summary>
    /// Метаданные открытой видимой книги Excel.
    /// Не хранит живую COM-ссылку между вызовами во избежание зависания EXCEL.EXE.
    /// </summary>
    public sealed class ExcelWorkbookInfo
    {
        public string Id { get; set; } = string.Empty;
        public string FileName { get; set; } = string.Empty;
        public string FullPath { get; set; } = string.Empty;
        public string FolderPath => string.IsNullOrWhiteSpace(FullPath) ? "(не сохранена)" : (Path.GetDirectoryName(FullPath) ?? FullPath);
        public string ActiveSheetName { get; set; } = string.Empty;
        public string SelectedSheetName { get; set; } = string.Empty;
        public List<string> SheetNames { get; set; } = new List<string>();
        public int ProcessId { get; set; }
        public IntPtr WindowHandle { get; set; }
        public string WindowCaption { get; set; } = string.Empty;
    }
}
