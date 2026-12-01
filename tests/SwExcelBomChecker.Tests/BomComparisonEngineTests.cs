using System.Collections.Generic;
using System.Linq;
using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services.Comparison;
using Xunit;

namespace SwExcelBomChecker.Tests
{
    public class BomComparisonEngineTests
    {
        private readonly BomComparisonEngine _engine = new BomComparisonEngine();

        [Fact]
        public void Compare_ProducesAllFiveStatusesCorrectly()
        {
            var swItems = new List<BomItem>
            {
                new BomItem { DisplayName = "A1187 0101-2555-512", Category = ItemCategory.Detail, Quantity = 1m },
                new BomItem { DisplayName = "ВС 5,5х32, ISO14585, А2", Category = ItemCategory.Purchased, Quantity = 24m },
                new BomItem { DisplayName = "EF100.1901", Category = ItemCategory.Purchased, Quantity = 2m },
                new BomItem { DisplayName = "Alu Спецвинт 3,9х10, TX, А2", Category = ItemCategory.Purchased, Quantity = 10m }
            };

            var excelItems = new List<BomItem>
            {
                // Кириллическая А и другое описание в столбце B — должно совпасть!
                new BomItem { DisplayName = "А1187 0101-2555-512", ReferenceText = "Совсем другое наименование", Category = ItemCategory.Detail, Quantity = 1m, Unit = "шт" },
                new BomItem { DisplayName = "BC 5,5x32, ISO14585, A2", ReferenceText = "Винт", Category = ItemCategory.Purchased, Quantity = 26m, Unit = "шт", SourceRows = new List<int> { 5, 6, 7 } },
                new BomItem { DisplayName = "EF100.1901", ReferenceText = "Уплотнитель", Category = ItemCategory.Purchased, Quantity = 0m, HasQuantityError = true, QuantityErrorDetail = "#ЗНАЧ!", Unit = "м" },
                new BomItem { DisplayName = "FRK307", ReferenceText = "Резина", Category = ItemCategory.Purchased, Quantity = 3m, Unit = "шт" }
            };

            List<ComparisonResultItem> results = _engine.Compare(swItems, excelItems, new ComparisonOptions());

            Assert.Equal(5, results.Count);

            ComparisonResultItem match = results.Single(r => r.Key == "A1187 0101-2555-512");
            Assert.Equal(ComparisonStatus.Match, match.Status);
            Assert.Equal(0m, match.Difference);

            ComparisonResultItem mismatch = results.Single(r => r.Key == "ВС 5,5х32, ISO14585, А2");
            Assert.Equal(ComparisonStatus.QuantityMismatch, mismatch.Status);
            Assert.Equal(-2m, mismatch.Difference);
            Assert.Contains("3 строк", mismatch.Comment);

            ComparisonResultItem warning = results.Single(r => r.Key == "EF100.1901");
            Assert.Equal(ComparisonStatus.NameMatchQuantityWarning, warning.Status);
            Assert.Contains("#ЗНАЧ!", warning.Comment);

            ComparisonResultItem swOnly = results.Single(r => r.Key == "Alu Спецвинт 3,9х10, TX, А2");
            Assert.Equal(ComparisonStatus.MissingInExcel, swOnly.Status);
            Assert.Equal(10m, swOnly.Difference);

            ComparisonResultItem excelOnly = results.Single(r => r.Key == "FRK307");
            Assert.Equal(ComparisonStatus.MissingInSolidWorks, excelOnly.Status);
            Assert.Equal(-3m, excelOnly.Difference);
        }

        [Fact]
        public void Compare_MeterUnitTriggersNameMatchWarning()
        {
            var sw = new List<BomItem>
            {
                new BomItem { DisplayName = "ПРОФИЛЬ-01", Category = ItemCategory.Detail, Quantity = 2m }
            };
            var excel = new List<BomItem>
            {
                new BomItem { DisplayName = "ПРОФИЛЬ-01", Category = ItemCategory.Detail, Quantity = 3.5m, Unit = "м" }
            };

            List<ComparisonResultItem> results = _engine.Compare(sw, excel, new ComparisonOptions());

            Assert.Single(results);
            Assert.Equal(ComparisonStatus.NameMatchQuantityWarning, results[0].Status);
            Assert.Contains("погонаж", results[0].Comment);
        }

        [Fact]
        public void Compare_ColumnBTextNeverAffectsMatchingOrStatus()
        {
            var sw = new List<BomItem>
            {
                new BomItem { DisplayName = "A1187 0601-у45-2527-у45", Category = ItemCategory.Detail, Quantity = 4m }
            };
            var excelA = new List<BomItem>
            {
                new BomItem { DisplayName = "A1187 0601-у45-2527-у45", ReferenceText = "Рама левая", Category = ItemCategory.Detail, Quantity = 4m, Unit = "шт" }
            };
            var excelB = new List<BomItem>
            {
                new BomItem { DisplayName = "A1187 0601-у45-2527-у45", ReferenceText = "АБСОЛЮТНО ДРУГОЙ ТЕКСТ 123", Category = ItemCategory.Detail, Quantity = 4m, Unit = "шт" }
            };

            List<ComparisonResultItem> r1 = _engine.Compare(sw, excelA, new ComparisonOptions());
            List<ComparisonResultItem> r2 = _engine.Compare(sw, excelB, new ComparisonOptions());

            Assert.Equal(ComparisonStatus.Match, r1[0].Status);
            Assert.Equal(ComparisonStatus.Match, r2[0].Status);
            Assert.Equal("АБСОЛЮТНО ДРУГОЙ ТЕКСТ 123", r2[0].ReferenceText);
        }

        [Fact]
        public void Compare_FiltersCategoriesIndependentlyAndInCombinations()
        {
            var sw = new List<BomItem>
            {
                new BomItem { DisplayName = "D1", Category = ItemCategory.Detail, Quantity = 1m },
                new BomItem { DisplayName = "A1", Category = ItemCategory.Assembly, Quantity = 1m },
                new BomItem { DisplayName = "P1", Category = ItemCategory.Purchased, Quantity = 2m }
            };
            var excel = new List<BomItem>
            {
                new BomItem { DisplayName = "D1", Category = ItemCategory.Detail, Quantity = 1m },
                new BomItem { DisplayName = "A1", Category = ItemCategory.Assembly, Quantity = 1m },
                new BomItem { DisplayName = "P1", Category = ItemCategory.Purchased, Quantity = 2m }
            };

            var onlyDetails = new ComparisonOptions
            {
                IncludeDetails = true,
                IncludeAssemblies = false,
                IncludePurchased = false
            };

            List<ComparisonResultItem> detailResults = _engine.Compare(sw, excel, onlyDetails);
            Assert.Single(detailResults);
            Assert.Equal("D1", detailResults[0].Key);

            var noPurchased = new ComparisonOptions
            {
                IncludeDetails = true,
                IncludeAssemblies = true,
                IncludePurchased = false
            };

            List<ComparisonResultItem> noPurchasedResults = _engine.Compare(sw, excel, noPurchased);
            Assert.Equal(2, noPurchasedResults.Count);
            Assert.DoesNotContain(noPurchasedResults, r => r.Category == ItemCategory.Purchased);
        }

        [Fact]
        public void Compare_HandlesCategoryMismatchToleranceToggle()
        {
            var sw = new List<BomItem>
            {
                new BomItem { DisplayName = "Втулка-01", Category = ItemCategory.Detail, Quantity = 2m }
            };
            var excel = new List<BomItem>
            {
                new BomItem { DisplayName = "Втулка-01", Category = ItemCategory.Purchased, Quantity = 2m }
            };

            List<ComparisonResultItem> tolerant = _engine.Compare(sw, excel, new ComparisonOptions
            {
                IgnoreCategoryMismatchOnKeyMatch = true
            });

            Assert.Single(tolerant);
            Assert.Equal(ComparisonStatus.Match, tolerant[0].Status);
            Assert.Contains("расхождение раздела", tolerant[0].Comment);

            List<ComparisonResultItem> strict = _engine.Compare(sw, excel, new ComparisonOptions
            {
                IgnoreCategoryMismatchOnKeyMatch = false
            });

            Assert.Equal(2, strict.Count);
            Assert.Contains(strict, r => r.Status == ComparisonStatus.MissingInExcel);
            Assert.Contains(strict, r => r.Status == ComparisonStatus.MissingInSolidWorks);
        }

        [Fact]
        public void Compare_NamesOnlyModeMarksAllKeyMatchesAsMatch()
        {
            var sw = new List<BomItem>
            {
                new BomItem { DisplayName = "Болт М8", Category = ItemCategory.Purchased, Quantity = 5m },
                new BomItem { DisplayName = "EF100.1901", Category = ItemCategory.Purchased, Quantity = 2m }
            };
            var excel = new List<BomItem>
            {
                new BomItem { DisplayName = "Болт М8", Category = ItemCategory.Purchased, Quantity = 99m },
                new BomItem { DisplayName = "EF100.1901", Category = ItemCategory.Purchased, HasQuantityError = true, QuantityErrorDetail = "#ЗНАЧ!", Unit = "м" }
            };

            List<ComparisonResultItem> results = _engine.Compare(sw, excel, new ComparisonOptions
            {
                CompareNamesOnly = true
            });

            Assert.Equal(2, results.Count);
            Assert.All(results, r => Assert.Equal(ComparisonStatus.Match, r.Status));
        }
    }
}
