namespace SwExcelBomChecker.Models
{
    public enum ComparisonStatus
    {
        Match,
        QuantityMismatch,
        NameMatchQuantityWarning,
        MissingInExcel,
        MissingInSolidWorks
    }

    public static class ComparisonStatusExtensions
    {
        public static string ToDisplayName(this ComparisonStatus status)
        {
            switch (status)
            {
                case ComparisonStatus.Match:
                    return "Совпало";
                case ComparisonStatus.QuantityMismatch:
                    return "Расхождение кол-ва";
                case ComparisonStatus.NameMatchQuantityWarning:
                    return "Только по имени";
                case ComparisonStatus.MissingInExcel:
                    return "Только в SW";
                case ComparisonStatus.MissingInSolidWorks:
                    return "Только в Excel";
                default:
                    return status.ToString();
            }
        }
    }
}
