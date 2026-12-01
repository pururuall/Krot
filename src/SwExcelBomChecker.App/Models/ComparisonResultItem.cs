using System.Collections.Generic;
using System.Globalization;

namespace SwExcelBomChecker.Models
{
    public sealed class ComparisonResultItem
    {
        public ComparisonStatus Status { get; set; }
        public string StatusDisplay => Status.ToDisplayName();
        public string Key { get; set; } = string.Empty;
        public string NormalizedKey { get; set; } = string.Empty;
        public string ReferenceText { get; set; } = string.Empty;
        public ItemCategory Category { get; set; }
        public string CategoryDisplay => Category.ToDisplayName();
        public decimal? SwQuantity { get; set; }
        public string SwQuantityDisplay { get; set; } = "0";
        public decimal? ExcelQuantity { get; set; }
        public string ExcelQuantityDisplay { get; set; } = "0";
        public string Unit { get; set; } = string.Empty;
        public decimal? Difference { get; set; }
        public string DifferenceDisplay { get; set; } = "—";
        public string Comment { get; set; } = string.Empty;
        public List<string> SwComponentIds { get; set; } = new List<string>();
        public List<int> ExcelSourceRows { get; set; } = new List<int>();

        public static string FormatQuantity(decimal? qty)
        {
            if (!qty.HasValue)
            {
                return "—";
            }

            return qty.Value.ToString("0.###############", CultureInfo.CurrentCulture);
        }

        public static string FormatDifference(decimal? diff)
        {
            if (!diff.HasValue)
            {
                return "—";
            }

            if (diff.Value > 0)
            {
                return "+" + diff.Value.ToString("0.###############", CultureInfo.CurrentCulture);
            }

            return diff.Value.ToString("0.###############", CultureInfo.CurrentCulture);
        }
    }
}
