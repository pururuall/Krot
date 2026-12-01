using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services.Comparison;
using Xunit;

namespace SwExcelBomChecker.Tests
{
    public class StringNormalizerTests
    {
        [Fact]
        public void CleanDisplayText_ReplacesNbspTabsNewlinesAndCollapsesSpaces()
        {
            string input = "  A1187\u00A0\u00A00101-2555-512\t\r\n  Рама  ";
            string cleaned = StringNormalizer.CleanDisplayText(input);

            Assert.Equal("A1187 0101-2555-512 Рама", cleaned);
        }

        [Fact]
        public void Normalize_UnifiesCyrillicAndLatinHomoglyphsByDefault()
        {
            var options = new ComparisonOptions();

            string swKey = StringNormalizer.Normalize("А1187 0101-2555-512", options); // Кириллическая А
            string excelKey = StringNormalizer.Normalize("A1187 0101-2555-512", options); // Латинская A

            Assert.Equal(excelKey, swKey);
            Assert.Equal("A1187 0101-2555-512", swKey);
        }

        [Fact]
        public void Normalize_UnifiesFastenerSizeCrossesAndLetters()
        {
            var options = new ComparisonOptions();

            string cyrillic = StringNormalizer.Normalize("ВС 4,8х16, DIN7981, А2", options);
            string latin = StringNormalizer.Normalize("BC 4,8x16, DIN7981, A2", options);

            Assert.Equal(latin, cyrillic);
        }

        [Fact]
        public void Normalize_ReplacesYoWithYe()
        {
            var options = new ComparisonOptions();

            string withYo = StringNormalizer.Normalize("Крепёж Ёжик", options);
            string withYe = StringNormalizer.Normalize("Крепеж Ежик", options);

            Assert.Equal(withYe, withYo);
        }

        [Fact]
        public void Normalize_RespectsDisabledHomoglyphUnification()
        {
            var options = new ComparisonOptions { UnifyCyrillicLatin = false };

            string cyr = StringNormalizer.Normalize("А1187", options);
            string lat = StringNormalizer.Normalize("A1187", options);

            Assert.NotEqual(lat, cyr);
        }

        [Fact]
        public void Normalize_RespectsCaseSensitivityOption()
        {
            var sensitive = new ComparisonOptions { IgnoreCase = false, UnifyCyrillicLatin = true };

            string upper = StringNormalizer.Normalize("Frk307", sensitive);
            string lower = StringNormalizer.Normalize("frk307", sensitive);

            Assert.NotEqual(upper, lower);
        }
    }
}
