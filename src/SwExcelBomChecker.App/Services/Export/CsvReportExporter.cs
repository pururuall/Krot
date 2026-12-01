using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using SwExcelBomChecker.Models;

namespace SwExcelBomChecker.Services.Export
{
    public sealed class CsvReportExporter
    {
        private const string Separator = ";";

        public string BuildCsvContent(IEnumerable<ComparisonResultItem> items, bool includeReferenceColumn = true)
        {
            var sb = new StringBuilder();

            var headers = new List<string>
            {
                "Статус",
                "Обозначение / Ключ"
            };

            if (includeReferenceColumn)
            {
                headers.Add("Справка (Excel B)");
            }

            headers.Add("Тип");
            headers.Add("Кол-во SW");
            headers.Add("Кол-во Excel");
            headers.Add("ЕИ");
            headers.Add("Разница");
            headers.Add("Комментарий");

            sb.AppendLine(string.Join(Separator, headers));

            if (items != null)
            {
                foreach (ComparisonResultItem item in items)
                {
                    if (item == null)
                    {
                        continue;
                    }

                    var cells = new List<string>
                    {
                        EscapeCsv(item.StatusDisplay),
                        EscapeCsv(item.Key)
                    };

                    if (includeReferenceColumn)
                    {
                        cells.Add(EscapeCsv(item.ReferenceText));
                    }

                    cells.Add(EscapeCsv(item.CategoryDisplay));
                    cells.Add(EscapeCsv(item.SwQuantityDisplay));
                    cells.Add(EscapeCsv(item.ExcelQuantityDisplay));
                    cells.Add(EscapeCsv(item.Unit));
                    cells.Add(EscapeCsv(item.DifferenceDisplay));
                    cells.Add(EscapeCsv(item.Comment));

                    sb.AppendLine(string.Join(Separator, cells));
                }
            }

            return sb.ToString();
        }

        public void ExportToFile(string filePath, IEnumerable<ComparisonResultItem> items, bool includeReferenceColumn = true)
        {
            if (string.IsNullOrWhiteSpace(filePath))
            {
                throw new ArgumentException("Не указан путь для сохранения CSV-отчёта.", nameof(filePath));
            }

            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            string content = BuildCsvContent(items, includeReferenceColumn);
            var utf8WithBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: true);
            File.WriteAllText(filePath, content, utf8WithBom);
        }

        private static string EscapeCsv(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return string.Empty;
            }

            bool mustQuote = value.IndexOf(';') >= 0 ||
                             value.IndexOf('"') >= 0 ||
                             value.IndexOf('\r') >= 0 ||
                             value.IndexOf('\n') >= 0;

            if (!mustQuote)
            {
                return value;
            }

            return "\"" + value.Replace("\"", "\"\"") + "\"";
        }
    }
}
