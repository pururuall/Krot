using System;
using System.Collections.Generic;
using System.Linq;
using SwExcelBomChecker.Models;

namespace SwExcelBomChecker.Services.Comparison
{
    public sealed class BomComparisonEngine
    {
        public List<ComparisonResultItem> Compare(
            IEnumerable<BomItem> swItems,
            IEnumerable<BomItem> excelItems,
            ComparisonOptions options)
        {
            options = options ?? new ComparisonOptions();

            var swGrouped = GroupByComparisonKey(swItems, options);
            var excelGrouped = GroupByComparisonKey(excelItems, options);

            var allKeys = new HashSet<string>(swGrouped.Keys, StringComparer.Ordinal);
            foreach (string excelKey in excelGrouped.Keys)
            {
                allKeys.Add(excelKey);
            }

            var results = new List<ComparisonResultItem>(allKeys.Count);

            foreach (string compositeKey in allKeys)
            {
                swGrouped.TryGetValue(compositeKey, out BomItem sw);
                excelGrouped.TryGetValue(compositeKey, out BomItem excel);

                if (sw != null && excel != null)
                {
                    results.Add(BuildMatchedResult(sw, excel, options));
                }
                else if (sw != null)
                {
                    results.Add(BuildSwOnlyResult(sw));
                }
                else if (excel != null)
                {
                    results.Add(BuildExcelOnlyResult(excel));
                }
            }

            return results
                .OrderBy(r => GetStatusSortOrder(r.Status))
                .ThenBy(r => r.Key, StringComparer.CurrentCultureIgnoreCase)
                .ToList();
        }

        private static Dictionary<string, BomItem> GroupByComparisonKey(
            IEnumerable<BomItem> items,
            ComparisonOptions options)
        {
            var dict = new Dictionary<string, BomItem>(StringComparer.Ordinal);
            if (items == null)
            {
                return dict;
            }

            foreach (BomItem raw in items)
            {
                if (raw == null || !options.IsCategoryEnabled(raw.Category))
                {
                    continue;
                }

                string sourceDisplay = !string.IsNullOrWhiteSpace(raw.DisplayName)
                    ? StringNormalizer.CleanDisplayText(raw.DisplayName)
                    : StringNormalizer.CleanDisplayText(raw.NormalizedKey);

                string normKey = StringNormalizer.Normalize(sourceDisplay, options);
                if (string.IsNullOrEmpty(normKey))
                {
                    continue;
                }

                string groupKey = options.IgnoreCategoryMismatchOnKeyMatch
                    ? normKey
                    : $"{normKey}|{raw.Category}";

                if (!dict.TryGetValue(groupKey, out BomItem acc))
                {
                    acc = new BomItem
                    {
                        NormalizedKey = normKey,
                        DisplayName = sourceDisplay,
                        ReferenceText = raw.ReferenceText ?? string.Empty,
                        Category = raw.Category,
                        RawCategoryText = raw.RawCategoryText ?? string.Empty,
                        Unit = raw.Unit ?? string.Empty
                    };
                    dict[groupKey] = acc;
                }
                else
                {
                    if (string.IsNullOrEmpty(acc.ReferenceText) && !string.IsNullOrEmpty(raw.ReferenceText))
                    {
                        acc.ReferenceText = raw.ReferenceText;
                    }

                    if (string.IsNullOrEmpty(acc.Unit) && !string.IsNullOrEmpty(raw.Unit))
                    {
                        acc.Unit = raw.Unit;
                    }

                    if (acc.Category == ItemCategory.Unknown && raw.Category != ItemCategory.Unknown)
                    {
                        acc.Category = raw.Category;
                    }
                }

                acc.Quantity += raw.Quantity;
                acc.ValidQuantityRowCount += raw.ValidQuantityRowCount;
                acc.ErrorQuantityRowCount += raw.ErrorQuantityRowCount;

                if (raw.HasQuantityError)
                {
                    acc.HasQuantityError = true;
                    if (string.IsNullOrEmpty(acc.QuantityErrorDetail))
                    {
                        acc.QuantityErrorDetail = raw.QuantityErrorDetail;
                    }
                }

                if (raw.SourceRows != null && raw.SourceRows.Count > 0)
                {
                    acc.SourceRows.AddRange(raw.SourceRows);
                }

                if (raw.SwComponentIds != null && raw.SwComponentIds.Count > 0)
                {
                    acc.SwComponentIds.AddRange(raw.SwComponentIds);
                }

                if (raw.Notes != null && raw.Notes.Count > 0)
                {
                    foreach (string note in raw.Notes)
                    {
                        if (!string.IsNullOrWhiteSpace(note) && !acc.Notes.Contains(note))
                        {
                            acc.Notes.Add(note);
                        }
                    }
                }
            }

            return dict;
        }

        private static ComparisonResultItem BuildMatchedResult(BomItem sw, BomItem excel, ComparisonOptions options)
        {
            var comments = new List<string>();
            bool isMeterUnit = IsMeterUnit(excel.Unit);

            if (excel.SourceRows.Count > 1)
            {
                comments.Add($"в Excel сумма {excel.SourceRows.Count} строк");
            }

            if (excel.HasQuantityError)
            {
                string detail = string.IsNullOrEmpty(excel.QuantityErrorDetail) ? "ошибка" : excel.QuantityErrorDetail;
                if (excel.ValidQuantityRowCount > 0 && excel.ErrorQuantityRowCount > 0)
                {
                    comments.Add($"ошибка кол-ва ({detail}): валидных строк {excel.ValidQuantityRowCount}, с ошибкой {excel.ErrorQuantityRowCount}");
                }
                else
                {
                    comments.Add($"ошибка формулы в Excel ({detail})");
                }
            }

            if (isMeterUnit)
            {
                comments.Add("погонаж (ЕИ: м) — проверка только по наименованию");
            }

            if (sw.Category != excel.Category &&
                sw.Category != ItemCategory.Unknown &&
                excel.Category != ItemCategory.Unknown)
            {
                comments.Add($"расхождение раздела: SW — {sw.Category.ToDisplayName()}, Excel — {excel.Category.ToDisplayName()}");
            }

            AddSwNotes(sw, comments);

            ComparisonStatus status;
            decimal? excelQtyForDiff = excel.HasQuantityError && excel.ValidQuantityRowCount == 0
                ? (decimal?)null
                : excel.Quantity;

            decimal? diff = null;
            string excelDisplay = FormatExcelQuantityDisplay(excel);

            if (options.CompareNamesOnly)
            {
                status = ComparisonStatus.Match;
                if (comments.Count == 0)
                {
                    comments.Add("Совпадение по наименованию");
                }
            }
            else if (excel.HasQuantityError || isMeterUnit)
            {
                status = ComparisonStatus.NameMatchQuantityWarning;
            }
            else if (sw.Quantity == excel.Quantity)
            {
                status = ComparisonStatus.Match;
                diff = 0m;
                if (comments.Count == 0)
                {
                    comments.Add("Совпадение");
                }
            }
            else
            {
                status = ComparisonStatus.QuantityMismatch;
                diff = sw.Quantity - excel.Quantity;
                comments.Insert(0, "Разница количества");
            }

            return new ComparisonResultItem
            {
                Status = status,
                Key = !string.IsNullOrEmpty(sw.DisplayName) ? sw.DisplayName : excel.DisplayName,
                NormalizedKey = sw.NormalizedKey,
                ReferenceText = excel.ReferenceText,
                Category = excel.Category != ItemCategory.Unknown ? excel.Category : sw.Category,
                SwQuantity = sw.Quantity,
                SwQuantityDisplay = ComparisonResultItem.FormatQuantity(sw.Quantity),
                ExcelQuantity = excelQtyForDiff,
                ExcelQuantityDisplay = excelDisplay,
                Unit = excel.Unit,
                Difference = diff,
                DifferenceDisplay = ComparisonResultItem.FormatDifference(diff),
                Comment = string.Join("; ", comments),
                SwComponentIds = sw.SwComponentIds.Distinct(StringComparer.OrdinalIgnoreCase).ToList(),
                ExcelSourceRows = excel.SourceRows.ToList()
            };
        }

        private static ComparisonResultItem BuildSwOnlyResult(BomItem sw)
        {
            var comments = new List<string> { "Отсутствует в Excel" };
            AddSwNotes(sw, comments);

            return new ComparisonResultItem
            {
                Status = ComparisonStatus.MissingInExcel,
                Key = sw.DisplayName,
                NormalizedKey = sw.NormalizedKey,
                ReferenceText = string.Empty,
                Category = sw.Category,
                SwQuantity = sw.Quantity,
                SwQuantityDisplay = ComparisonResultItem.FormatQuantity(sw.Quantity),
                ExcelQuantity = 0m,
                ExcelQuantityDisplay = "0",
                Unit = string.IsNullOrEmpty(sw.Unit) ? "шт" : sw.Unit,
                Difference = sw.Quantity,
                DifferenceDisplay = ComparisonResultItem.FormatDifference(sw.Quantity),
                Comment = string.Join("; ", comments),
                SwComponentIds = sw.SwComponentIds.Distinct(StringComparer.OrdinalIgnoreCase).ToList()
            };
        }

        private static ComparisonResultItem BuildExcelOnlyResult(BomItem excel)
        {
            var comments = new List<string> { "Отсутствует в SolidWorks" };
            if (excel.SourceRows.Count > 1)
            {
                comments.Add($"в Excel сумма {excel.SourceRows.Count} строк");
            }

            if (excel.HasQuantityError)
            {
                string detail = string.IsNullOrEmpty(excel.QuantityErrorDetail) ? "ошибка" : excel.QuantityErrorDetail;
                comments.Add($"ошибка кол-ва ({detail})");
            }

            if (IsMeterUnit(excel.Unit))
            {
                comments.Add("ЕИ: м");
            }

            bool noValidQty = excel.HasQuantityError && excel.ValidQuantityRowCount == 0;
            decimal? excelQty = noValidQty ? (decimal?)null : excel.Quantity;
            decimal? diff = excel.HasQuantityError ? (decimal?)null : -excel.Quantity;

            return new ComparisonResultItem
            {
                Status = ComparisonStatus.MissingInSolidWorks,
                Key = excel.DisplayName,
                NormalizedKey = excel.NormalizedKey,
                ReferenceText = excel.ReferenceText,
                Category = excel.Category,
                SwQuantity = 0m,
                SwQuantityDisplay = "0",
                ExcelQuantity = excelQty,
                ExcelQuantityDisplay = FormatExcelQuantityDisplay(excel),
                Unit = excel.Unit,
                Difference = diff,
                DifferenceDisplay = ComparisonResultItem.FormatDifference(diff),
                Comment = string.Join("; ", comments),
                ExcelSourceRows = excel.SourceRows.ToList()
            };
        }

        private static string FormatExcelQuantityDisplay(BomItem excel)
        {
            if (excel.HasQuantityError)
            {
                string err = string.IsNullOrEmpty(excel.QuantityErrorDetail) ? "Ошибка" : excel.QuantityErrorDetail;
                if (excel.ValidQuantityRowCount > 0)
                {
                    return $"{ComparisonResultItem.FormatQuantity(excel.Quantity)} ({err})";
                }

                return err;
            }

            return ComparisonResultItem.FormatQuantity(excel.Quantity);
        }

        private static bool IsMeterUnit(string unit)
        {
            if (string.IsNullOrWhiteSpace(unit))
            {
                return false;
            }

            string trimmed = unit.Trim().ToLowerInvariant();
            return trimmed == "м" || trimmed == "м." || trimmed == "m" || trimmed == "пог.м" || trimmed == "п.м";
        }

        private static void AddSwNotes(BomItem sw, List<string> comments)
        {
            if (sw.Notes == null)
            {
                return;
            }

            foreach (string note in sw.Notes)
            {
                if (!string.IsNullOrWhiteSpace(note) && !comments.Contains(note))
                {
                    comments.Add(note);
                }
            }
        }

        private static int GetStatusSortOrder(ComparisonStatus status)
        {
            switch (status)
            {
                case ComparisonStatus.QuantityMismatch:
                    return 0;
                case ComparisonStatus.MissingInExcel:
                    return 1;
                case ComparisonStatus.MissingInSolidWorks:
                    return 2;
                case ComparisonStatus.NameMatchQuantityWarning:
                    return 3;
                case ComparisonStatus.Match:
                    return 4;
                default:
                    return 5;
            }
        }
    }
}
