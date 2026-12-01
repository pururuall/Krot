using System.Collections.Generic;
using System.IO;
using System.Text;
using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services.Export;
using Xunit;

namespace SwExcelBomChecker.Tests
{
    public class CsvReportExporterTests
    {
        [Fact]
        public void ExportToFile_WritesUtf8WithBomAndProperRussianHeaders()
        {
            var exporter = new CsvReportExporter();
            var rows = new List<ComparisonResultItem>
            {
                new ComparisonResultItem
                {
                    Status = ComparisonStatus.QuantityMismatch,
                    Key = "ВС 5,5х32, ISO14585, А2",
                    ReferenceText = "Винт; \"особый\"",
                    Category = ItemCategory.Purchased,
                    SwQuantityDisplay = "24",
                    ExcelQuantityDisplay = "26",
                    Unit = "шт",
                    DifferenceDisplay = "-2",
                    Comment = "Разница количества; в Excel сумма 3 строк"
                }
            };

            string tempPath = Path.Combine(Path.GetTempPath(), $"swbom_test_{System.Guid.NewGuid():N}.csv");
            try
            {
                exporter.ExportToFile(tempPath, rows, includeReferenceColumn: true);

                byte[] bytes = File.ReadAllBytes(tempPath);
                Assert.True(bytes.Length >= 3);
                Assert.Equal(0xEF, bytes[0]);
                Assert.Equal(0xBB, bytes[1]);
                Assert.Equal(0xBF, bytes[2]);

                string text = File.ReadAllText(tempPath, Encoding.UTF8);
                Assert.Contains("Статус;Обозначение / Ключ;Справка (Excel B);Тип;Кол-во SW;Кол-во Excel;ЕИ;Разница;Комментарий", text);
                Assert.Contains("\"Винт; \"\"особый\"\"\"", text);
            }
            finally
            {
                if (File.Exists(tempPath))
                {
                    File.Delete(tempPath);
                }
            }
        }
    }
}
