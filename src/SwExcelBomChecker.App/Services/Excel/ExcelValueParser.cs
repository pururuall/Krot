using System;
using System.Collections.Generic;
using System.Globalization;
using SwExcelBomChecker.Models;
using SwExcelBomChecker.Services.Comparison;

namespace SwExcelBomChecker.Services.Excel
{
    public sealed class QuantityParseResult
    {
        public bool IsValid { get; set; }
        public decimal Quantity { get; set; }
        public bool HasError { get; set; }
        public string ErrorText { get; set; } = string.Empty;
    }

    public static class ExcelValueParser
    {
        private static readonly Dictionary<int, string> KnownComErrorCodes = new Dictionary<int, string>
        {
            { -2146826288, "#ПУСТО!" },
            { -2146826281, "#ДЕЛ/0!" },
            { -2146826273, "#ЗНАЧ!" },
            { -2146826265, "#ССЫЛКА!" },
            { -2146826259, "#ИМЯ?" },
            { -2146826252, "#ЧИСЛО!" },
            { -2146826246, "#Н/Д" }
        };

        public static bool IsComErrorCode(object value, out int errorCode, out string errorText)
        {
            errorCode = 0;
            errorText = string.Empty;

            if (value is int code && code <= -2146826200)
            {
                errorCode = code;
                errorText = KnownComErrorCodes.TryGetValue(code, out string known)
                    ? known
                    : $"#ОШИБКА({code})";
                return true;
            }

            return false;
        }

        public static bool TryParseKey(object rawValue, out string cleanedKey, out string errorDescription)
        {
            cleanedKey = string.Empty;
            errorDescription = string.Empty;

            if (rawValue == null || rawValue == DBNull.Value)
            {
                return false;
            }

            if (IsComErrorCode(rawValue, out _, out string comError))
            {
                errorDescription = comError;
                return false;
            }

            if (rawValue is double d)
            {
                if (double.IsNaN(d) || double.IsInfinity(d))
                {
                    errorDescription = "#ЧИСЛО!";
                    return false;
                }

                cleanedKey = d.ToString("0.###############", CultureInfo.CurrentCulture);
                return !string.IsNullOrWhiteSpace(cleanedKey);
            }

            if (rawValue is decimal dec)
            {
                cleanedKey = dec.ToString("0.###############", CultureInfo.CurrentCulture);
                return !string.IsNullOrWhiteSpace(cleanedKey);
            }

            if (rawValue is int i)
            {
                cleanedKey = i.ToString(CultureInfo.InvariantCulture);
                return true;
            }

            if (rawValue is long l)
            {
                cleanedKey = l.ToString(CultureInfo.InvariantCulture);
                return true;
            }

            string text = StringNormalizer.CleanDisplayText(Convert.ToString(rawValue, CultureInfo.CurrentCulture));
            if (string.IsNullOrEmpty(text))
            {
                return false;
            }

            if (IsStringErrorToken(text))
            {
                errorDescription = text;
                return false;
            }

            cleanedKey = text;
            return true;
        }

        public static QuantityParseResult ParseQuantity(object rawValue)
        {
            if (rawValue == null || rawValue == DBNull.Value)
            {
                return new QuantityParseResult
                {
                    HasError = true,
                    ErrorText = "Пустое кол-во"
                };
            }

            if (IsComErrorCode(rawValue, out _, out string comError))
            {
                return new QuantityParseResult
                {
                    HasError = true,
                    ErrorText = comError
                };
            }

            if (rawValue is double d)
            {
                if (double.IsNaN(d) || double.IsInfinity(d) || d <= 0)
                {
                    return new QuantityParseResult
                    {
                        HasError = true,
                        ErrorText = d <= 0 ? d.ToString("0.###############", CultureInfo.CurrentCulture) : "#ЧИСЛО!"
                    };
                }

                return new QuantityParseResult
                {
                    IsValid = true,
                    Quantity = Convert.ToDecimal(d)
                };
            }

            if (rawValue is decimal dec)
            {
                return dec > 0
                    ? new QuantityParseResult { IsValid = true, Quantity = dec }
                    : new QuantityParseResult { HasError = true, ErrorText = dec.ToString("0.###############", CultureInfo.CurrentCulture) };
            }

            if (rawValue is int i)
            {
                return i > 0
                    ? new QuantityParseResult { IsValid = true, Quantity = i }
                    : new QuantityParseResult { HasError = true, ErrorText = i.ToString(CultureInfo.InvariantCulture) };
            }

            if (rawValue is long l)
            {
                return l > 0
                    ? new QuantityParseResult { IsValid = true, Quantity = l }
                    : new QuantityParseResult { HasError = true, ErrorText = l.ToString(CultureInfo.InvariantCulture) };
            }

            string text = StringNormalizer.CleanDisplayText(Convert.ToString(rawValue, CultureInfo.CurrentCulture));
            if (string.IsNullOrEmpty(text))
            {
                return new QuantityParseResult { HasError = true, ErrorText = "Пустое кол-во" };
            }

            if (IsStringErrorToken(text))
            {
                return new QuantityParseResult { HasError = true, ErrorText = text };
            }

            if (TryParsePositiveDecimal(text, out decimal parsed))
            {
                return new QuantityParseResult
                {
                    IsValid = true,
                    Quantity = parsed
                };
            }

            return new QuantityParseResult
            {
                HasError = true,
                ErrorText = text
            };
        }

        public static ItemCategory ParseCategory(string rawText, ComparisonOptions options)
        {
            string normalized = StringNormalizer.CleanDisplayText(rawText).ToLowerInvariant();
            if (string.IsNullOrEmpty(normalized))
            {
                return ItemCategory.Unknown;
            }

            options = options ?? new ComparisonOptions();

            if (MatchesAny(normalized, options.DetailKeywords))
            {
                return ItemCategory.Detail;
            }

            if (MatchesAny(normalized, options.PurchasedKeywords))
            {
                return ItemCategory.Purchased;
            }

            if (MatchesAny(normalized, options.AssemblyKeywords))
            {
                return ItemCategory.Assembly;
            }

            return ItemCategory.Unknown;
        }

        public static int ColumnLetterToIndex(string columnLetter)
        {
            if (string.IsNullOrWhiteSpace(columnLetter))
            {
                throw new ArgumentException("Буква столбца Excel не задана.", nameof(columnLetter));
            }

            string trimmed = columnLetter.Trim().ToUpperInvariant();
            if (int.TryParse(trimmed, NumberStyles.Integer, CultureInfo.InvariantCulture, out int numericCol) && numericCol > 0)
            {
                return numericCol;
            }

            int result = 0;
            foreach (char c in trimmed)
            {
                if (c < 'A' || c > 'Z')
                {
                    throw new ArgumentException($"Некорректное имя столбца Excel: '{columnLetter}'.", nameof(columnLetter));
                }

                result = (result * 26) + (c - 'A' + 1);
            }

            return result;
        }

        /// <summary>
        /// Разбирает двумерный массив значений листа Excel (поддерживает 1-based массивы COM и 0-based массивы тестов)
        /// и агрегирует повторяющиеся позиции по нормализованному ключу столбца A.
        /// </summary>
        public static List<BomItem> ParseAndAggregateSheet(
            object[,] values,
            int rangeFirstRow,
            int rangeFirstCol,
            ComparisonOptions options,
            out int keyFormulaErrorCount,
            List<string> warnings)
        {
            keyFormulaErrorCount = 0;
            var result = new List<BomItem>();
            if (values == null)
            {
                return result;
            }

            options = options ?? new ComparisonOptions();
            warnings = warnings ?? new List<string>();

            int rowLb = values.GetLowerBound(0);
            int rowUb = values.GetUpperBound(0);
            int colLb = values.GetLowerBound(1);
            int colUb = values.GetUpperBound(1);

            int keyCol = ColumnLetterToIndex(options.ExcelKeyColumn);
            int refCol = ColumnLetterToIndex(options.ExcelReferenceColumn);
            int catCol = ColumnLetterToIndex(options.ExcelCategoryColumn);
            int qtyCol = ColumnLetterToIndex(options.ExcelQuantityColumn);
            int unitCol = ColumnLetterToIndex(options.ExcelUnitColumn);

            int dataStartArrayRow = DetermineDataStartArrayRow(values, rowLb, rowUb, colLb, colUb, rangeFirstRow, rangeFirstCol, keyCol, catCol, options);
            var grouped = new Dictionary<string, BomItem>(StringComparer.Ordinal);
            var keyErrorRows = new List<int>();

            for (int r = dataStartArrayRow; r <= rowUb; r++)
            {
                int excelRowNumber = rangeFirstRow + (r - rowLb);

                object rawKey = GetCell(values, r, colLb, colUb, rangeFirstCol, keyCol);
                if (!TryParseKey(rawKey, out string displayKey, out string keyError))
                {
                    if (!string.IsNullOrEmpty(keyError))
                    {
                        keyFormulaErrorCount++;
                        keyErrorRows.Add(excelRowNumber);
                    }
                    continue;
                }

                string rawCategory = ReadCellAsCleanText(values, r, colLb, colUb, rangeFirstCol, catCol);
                ItemCategory category = ParseCategory(rawCategory, options);
                string refText = ReadCellAsCleanText(values, r, colLb, colUb, rangeFirstCol, refCol);
                string unit = ReadCellAsCleanText(values, r, colLb, colUb, rangeFirstCol, unitCol);
                QuantityParseResult qtyResult = ParseQuantity(GetCell(values, r, colLb, colUb, rangeFirstCol, qtyCol));

                string normalizedKey = StringNormalizer.Normalize(displayKey, options);
                if (string.IsNullOrEmpty(normalizedKey))
                {
                    continue;
                }

                // Ключ агрегации учитывает категорию, если включено строгое разграничение категорий,
                // чтобы отфильтрованные строки из разных разделов не склеивались преждевременно.
                string groupKey = options.IgnoreCategoryMismatchOnKeyMatch
                    ? normalizedKey
                    : $"{normalizedKey}|{category}";

                if (!grouped.TryGetValue(groupKey, out BomItem item))
                {
                    item = new BomItem
                    {
                        NormalizedKey = normalizedKey,
                        DisplayName = displayKey,
                        ReferenceText = refText,
                        Category = category,
                        RawCategoryText = rawCategory,
                        Unit = unit
                    };
                    grouped[groupKey] = item;
                    result.Add(item);
                }
                else
                {
                    if (string.IsNullOrEmpty(item.ReferenceText) && !string.IsNullOrEmpty(refText))
                    {
                        item.ReferenceText = refText;
                    }

                    if (string.IsNullOrEmpty(item.Unit) && !string.IsNullOrEmpty(unit))
                    {
                        item.Unit = unit;
                    }

                    if (item.Category == ItemCategory.Unknown && category != ItemCategory.Unknown)
                    {
                        item.Category = category;
                        item.RawCategoryText = rawCategory;
                    }
                }

                item.SourceRows.Add(excelRowNumber);

                if (qtyResult.IsValid)
                {
                    item.Quantity += qtyResult.Quantity;
                    item.ValidQuantityRowCount++;
                }
                else
                {
                    item.HasQuantityError = true;
                    item.ErrorQuantityRowCount++;
                    if (string.IsNullOrEmpty(item.QuantityErrorDetail))
                    {
                        item.QuantityErrorDetail = qtyResult.ErrorText;
                    }
                }
            }

            if (keyErrorRows.Count > 0)
            {
                string rowList = string.Join(", ", keyErrorRows.Count > 10 ? keyErrorRows.GetRange(0, 10) : keyErrorRows);
                string suffix = keyErrorRows.Count > 10 ? $" и ещё {keyErrorRows.Count - 10}" : string.Empty;
                warnings.Add($"Ошибки формул в столбце {options.ExcelKeyColumn} (строки: {rowList}{suffix}) — строки пропущены.");
            }

            return result;
        }

        private static int DetermineDataStartArrayRow(
            object[,] values,
            int rowLb,
            int rowUb,
            int colLb,
            int colUb,
            int rangeFirstRow,
            int rangeFirstCol,
            int keyCol,
            int catCol,
            ComparisonOptions options)
        {
            if (options.ExcelStartRow > 0)
            {
                int manualOffset = options.ExcelStartRow - rangeFirstRow;
                int target = rowLb + manualOffset;
                return target < rowLb ? rowLb : target;
            }

            // Ищем шапку в первых 20 строках диапазона по наличию "Обозначение" в A или "Тип связи" в H
            int maxHeaderScan = Math.Min(rowUb, rowLb + 19);
            for (int r = rowLb; r <= maxHeaderScan; r++)
            {
                string keyHeader = ReadCellAsCleanText(values, r, colLb, colUb, rangeFirstCol, keyCol).ToLowerInvariant();
                string catHeader = ReadCellAsCleanText(values, r, colLb, colUb, rangeFirstCol, catCol).ToLowerInvariant();

                bool looksLikeKeyHeader = keyHeader == "обозначение" || keyHeader.Contains("обозначение");
                bool looksLikeCatHeader = catHeader == "тип связи" || catHeader.Contains("тип связи");

                if (looksLikeKeyHeader || looksLikeCatHeader)
                {
                    return r + 1;
                }
            }

            return rowLb;
        }

        private static object GetCell(object[,] values, int row, int colLb, int colUb, int rangeFirstCol, int targetExcelCol)
        {
            int arrCol = colLb + (targetExcelCol - rangeFirstCol);
            if (arrCol < colLb || arrCol > colUb)
            {
                return null;
            }

            return values[row, arrCol];
        }

        private static string ReadCellAsCleanText(object[,] values, int row, int colLb, int colUb, int rangeFirstCol, int targetExcelCol)
        {
            object raw = GetCell(values, row, colLb, colUb, rangeFirstCol, targetExcelCol);
            if (raw == null || raw == DBNull.Value || IsComErrorCode(raw, out _, out _))
            {
                return string.Empty;
            }

            return StringNormalizer.CleanDisplayText(Convert.ToString(raw, CultureInfo.CurrentCulture));
        }

        private static bool MatchesAny(string normalized, IEnumerable<string> keywords)
        {
            if (keywords == null)
            {
                return false;
            }

            foreach (string kw in keywords)
            {
                if (!string.IsNullOrWhiteSpace(kw) &&
                    string.Equals(normalized, kw.Trim().ToLowerInvariant(), StringComparison.Ordinal))
                {
                    return true;
                }
            }

            return false;
        }

        private static bool IsStringErrorToken(string text)
        {
            return text.StartsWith("#", StringComparison.Ordinal) &&
                   (text.Equals("#ЗНАЧ!", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#VALUE!", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#Н/Д", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#N/A", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#ССЫЛКА!", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#REF!", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#ИМЯ?", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#NAME?", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#ДЕЛ/0!", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#DIV/0!", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#ЧИСЛО!", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#NUM!", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#ПУСТО!", StringComparison.OrdinalIgnoreCase) ||
                    text.Equals("#NULL!", StringComparison.OrdinalIgnoreCase));
        }

        private static bool TryParsePositiveDecimal(string text, out decimal value)
        {
            value = 0;
            const NumberStyles styles = NumberStyles.Float | NumberStyles.AllowThousands;

            if (decimal.TryParse(text, styles, CultureInfo.CurrentCulture, out decimal current) && current > 0)
            {
                value = current;
                return true;
            }

            if (decimal.TryParse(text, styles, CultureInfo.InvariantCulture, out decimal inv) && inv > 0)
            {
                value = inv;
                return true;
            }

            string normalizedDecimal = text.Replace(" ", string.Empty).Replace(',', '.');
            if (decimal.TryParse(normalizedDecimal, NumberStyles.Float, CultureInfo.InvariantCulture, out decimal fallback) && fallback > 0)
            {
                value = fallback;
                return true;
            }

            return false;
        }
    }
}
