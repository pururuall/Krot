using System.Collections.Generic;

namespace SwExcelBomChecker.Models
{
    /// <summary>
    /// Сгруппированная позиция состава из SolidWorks или Excel.
    /// </summary>
    public sealed class BomItem
    {
        public string NormalizedKey { get; set; } = string.Empty;
        public string DisplayName { get; set; } = string.Empty;
        public string ReferenceText { get; set; } = string.Empty;
        public ItemCategory Category { get; set; } = ItemCategory.Unknown;
        public string RawCategoryText { get; set; } = string.Empty;
        public decimal Quantity { get; set; }
        public bool HasQuantityError { get; set; }
        public string QuantityErrorDetail { get; set; } = string.Empty;
        public string Unit { get; set; } = string.Empty;
        public int ValidQuantityRowCount { get; set; }
        public int ErrorQuantityRowCount { get; set; }
        public List<int> SourceRows { get; set; } = new List<int>();
        public List<string> SwComponentIds { get; set; } = new List<string>();
        public List<string> Notes { get; set; } = new List<string>();
    }
}
