using System.Collections.Generic;
using System.Globalization;
using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services.Excel;
using Xunit;

namespace SwExcelBomChecker.Tests
{
    public class ExcelValueParserTests
    {
        [Fact]
        public void TryParseKey_FormatsLargeDoubleWithoutScientificNotation()
        {
            bool ok = ExcelValueParser.TryParseKey(1234567890123.0, out string key, out string err);

            Assert.True(ok);
            Assert.Equal("1234567890123", key);
            Assert.Equal(string.Empty, err);
        }

        [Fact]
        public void TryParseKey_SkipsEmptyAndWhitespaceStrings()
        {
            Assert.False(ExcelValueParser.TryParseKey("", out _, out string err1));
            Assert.Equal(string.Empty, err1);

            Assert.False(ExcelValueParser.TryParseKey(" \u00A0 \t ", out _, out string err2));
            Assert.Equal(string.Empty, err2);
        }

        [Theory]
        [InlineData(-2146826273, "#ЗНАЧ!")]
        [InlineData(-2146826246, "#Н/Д")]
        [InlineData(-2146826265, "#ССЫЛКА!")]
        [InlineData(-2146826259, "#ИМЯ?")]
        public void TryParseKey_DetectsComFormulaErrorCodes(int comCode, string expectedError)
        {
            bool ok = ExcelValueParser.TryParseKey(comCode, out string key, out string err);

            Assert.False(ok);
            Assert.Equal(string.Empty, key);
            Assert.Equal(expectedError, err);
        }

        [Fact]
        public void ParseQuantity_HandlesValueComErrorGracefully()
        {
            QuantityParseResult res = ExcelValueParser.ParseQuantity(-2146826273);

            Assert.False(res.IsValid);
            Assert.True(res.HasError);
            Assert.Equal("#ЗНАЧ!", res.ErrorText);
        }

        [Fact]
        public void ParseAndAggregateSheet_SumsDuplicatesAndIgnoresColumnB()
        {
            // Имитируем лист с шапкой (A..J = 10 столбцов)
            var grid = new object[6, 10];
            grid[0, 0] = "Обозначение";
            grid[0, 1] = "Наименование";
            grid[0, 7] = "Тип связи";
            grid[0, 8] = "Кол-во в спецификации";
            grid[0, 9] = "ЕИ";

            // 3 строки дублей комплектующего: 12 + 6 + 8 = 26
            grid[1, 0] = "ВС 5,5х32, ISO14585, А2";
            grid[1, 1] = "Винт самонарезающий вар. 1";
            grid[1, 7] = "комплектующие";
            grid[1, 8] = 12.0;
            grid[1, 9] = "шт";

            grid[2, 0] = "ВС\u00A05,5х32,  ISO14585, А2 ";
            grid[2, 1] = "Другое описание в столбце B";
            grid[2, 7] = "Стандартные изделия";
            grid[2, 8] = 6.0;
            grid[2, 9] = "шт";

            grid[3, 0] = "BC 5,5x32, ISO14585, A2"; // Латинские буквы в дубле
            grid[3, 1] = "Третий текст B";
            grid[3, 7] = "комплектующее";
            grid[3, 8] = 8.0;
            grid[3, 9] = "шт";

            // Строка с ошибкой формулы в столбце A
            grid[4, 0] = -2146826273;
            grid[4, 7] = "деталь";
            grid[4, 8] = 1.0;

            // Строка с пустой формулой в A
            grid[5, 0] = "   ";
            grid[5, 7] = "деталь";
            grid[5, 8] = 5.0;

            var warnings = new List<string>();
            var options = new ComparisonOptions();

            List<BomItem> items = ExcelValueParser.ParseAndAggregateSheet(
                grid,
                rangeFirstRow: 1,
                rangeFirstCol: 1,
                options: options,
                keyFormulaErrorCount: out int keyErrors,
                warnings: warnings);

            Assert.Equal(1, keyErrors);
            Assert.Single(warnings);
            Assert.Single(items);

            BomItem screw = items[0];
            Assert.Equal(ItemCategory.Purchased, screw.Category);
            Assert.Equal(26m, screw.Quantity);
            Assert.False(screw.HasQuantityError);
            Assert.Equal(3, screw.SourceRows.Count);
            Assert.Equal(new[] { 2, 3, 4 }, screw.SourceRows);
        }

        [Fact]
        public void ParseAndAggregateSheet_TracksPartialQuantityErrorsOnDuplicates()
        {
            var grid = new object[3, 10];
            grid[0, 0] = "Обозначение";
            grid[0, 7] = "Тип связи";

            grid[1, 0] = "EF100.1901";
            grid[1, 7] = "комплектующие";
            grid[1, 8] = 4.0;
            grid[1, 9] = "шт";

            grid[2, 0] = "EF100.1901";
            grid[2, 7] = "комплектующие";
            grid[2, 8] = -2146826273; // #ЗНАЧ!
            grid[2, 9] = "шт";

            var warnings = new List<string>();
            List<BomItem> items = ExcelValueParser.ParseAndAggregateSheet(
                grid, 1, 1, new ComparisonOptions(), out _, warnings);

            Assert.Single(items);
            Assert.True(items[0].HasQuantityError);
            Assert.Equal(4m, items[0].Quantity);
            Assert.Equal(1, items[0].ValidQuantityRowCount);
            Assert.Equal(1, items[0].ErrorQuantityRowCount);
            Assert.Equal("#ЗНАЧ!", items[0].QuantityErrorDetail);
        }

        [Fact]
        public void ParseQuantity_SupportsDecimalCommaAndDot()
        {
            QuantityParseResult r1 = ExcelValueParser.ParseQuantity("2,5");
            QuantityParseResult r2 = ExcelValueParser.ParseQuantity("2.5");

            Assert.True(r1.IsValid);
            Assert.Equal(2.5m, r1.Quantity);
            Assert.True(r2.IsValid);
            Assert.Equal(2.5m, r2.Quantity);
        }
    }
}
