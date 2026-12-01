using System.Collections.Generic;

namespace SwExcelBomChecker.Models
{
    public enum DockEdgeSide
    {
        Left,
        Right
    }

    public sealed class ComparisonOptions
    {
        // Фильтры категорий
        public bool IncludeDetails { get; set; } = true;
        public bool IncludeAssemblies { get; set; } = true;
        public bool IncludePurchased { get; set; } = true;
        public bool IncludeUnknown { get; set; } = true;

        // Режим сравнения
        public bool CompareNamesOnly { get; set; } = false;

        // Настройки столбцов Excel
        public string ExcelKeyColumn { get; set; } = "A";
        public string ExcelReferenceColumn { get; set; } = "B";
        public bool ShowReferenceColumn { get; set; } = true;
        public string ExcelCategoryColumn { get; set; } = "H";
        public string ExcelQuantityColumn { get; set; } = "I";
        public string ExcelUnitColumn { get; set; } = "J";
        /// <summary>
        /// 0 = автоматический поиск строки заголовка; &gt;= 1 = первая строка данных вручную.
        /// </summary>
        public int ExcelStartRow { get; set; } = 0;

        // Словари категорий для столбца H
        public List<string> DetailKeywords { get; set; } = new List<string>
        {
            "деталь", "детали"
        };

        public List<string> PurchasedKeywords { get; set; } = new List<string>
        {
            "комплектующие", "комплектующее", "прочие изделия", "стандартные изделия", "покупные", "покупное"
        };

        public List<string> AssemblyKeywords { get; set; } = new List<string>
        {
            "сборочная единица", "сборка", "сб. единица", "узел", "сборочные единицы"
        };

        // Настройки чтения SolidWorks
        public List<string> SwKeyPropertyNames { get; set; } = new List<string>
        {
            "Наименование", "Обозначение", "Description", "PartNo"
        };

        public bool UseFileNameOnly { get; set; } = false;
        public bool UseConfigurationNameAsFallback { get; set; } = false;

        public List<string> SwCategoryPropertyNames { get; set; } = new List<string>
        {
            "Раздел", "Тип связи", "Категория", "VGB_Plan_Group"
        };

        public List<string> SwPurchasedPathKeywords { get; set; } = new List<string>
        {
            "Toolbox", "Комплектующие", "Крепеж", "Крепёж", "DIN", "ISO"
        };

        public bool RespectExcludeFromBom { get; set; } = true;
        public bool RecursiveTraversal { get; set; } = true;

        // Нормализация и правила сопоставления
        public bool UnifyCyrillicLatin { get; set; } = true;
        public bool IgnoreCase { get; set; } = true;
        public bool IgnoreCategoryMismatchOnKeyMatch { get; set; } = true;

        // Интерфейс и боковая панель
        public bool Topmost { get; set; } = true;
        public bool AutoHideDock { get; set; } = true;
        public bool DockPinnedVisible { get; set; } = false;
        public double DockVerticalRatio { get; set; } = 0.72;
        public DockEdgeSide DockSide { get; set; } = DockEdgeSide.Right;
        /// <summary>
        /// Пустая строка = основной монитор; иначе Screen.DeviceName (например \\.\DISPLAY2).
        /// </summary>
        public string DockMonitorDeviceName { get; set; } = string.Empty;
        public string DockColorHex { get; set; } = "#16181D";

        // Обновления через GitHub Releases
        public string GitHubRepository { get; set; } = "pururuall/Krot";
        public bool CheckUpdatesOnStartup { get; set; } = true;

        public bool IsCategoryEnabled(ItemCategory category)
        {
            switch (category)
            {
                case ItemCategory.Detail:
                    return IncludeDetails;
                case ItemCategory.Assembly:
                    return IncludeAssemblies;
                case ItemCategory.Purchased:
                    return IncludePurchased;
                default:
                    return IncludeUnknown;
            }
        }
    }
}
