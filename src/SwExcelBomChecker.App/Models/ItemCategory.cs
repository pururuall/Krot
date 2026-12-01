namespace SwExcelBomChecker.Models
{
    public enum ItemCategory
    {
        Detail,
        Assembly,
        Purchased,
        Unknown
    }

    public static class ItemCategoryExtensions
    {
        public static string ToDisplayName(this ItemCategory category)
        {
            switch (category)
            {
                case ItemCategory.Detail:
                    return "деталь";
                case ItemCategory.Assembly:
                    return "сборочная единица";
                case ItemCategory.Purchased:
                    return "комплектующее";
                default:
                    return "не определено";
            }
        }
    }
}
