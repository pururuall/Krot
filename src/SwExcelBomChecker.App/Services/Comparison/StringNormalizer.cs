using System.Collections.Generic;
using System.Text;
using SwExcelBomChecker.Models;

namespace SwExcelBomChecker.Services.Comparison
{
    public static class StringNormalizer
    {
        private static readonly Dictionary<char, char> HomoglyphMap = new Dictionary<char, char>
        {
            // Заглавная кириллица -> латиница
            { 'А', 'A' },
            { 'В', 'B' },
            { 'С', 'C' },
            { 'Е', 'E' },
            { 'К', 'K' },
            { 'М', 'M' },
            { 'Н', 'H' },
            { 'О', 'O' },
            { 'Р', 'P' },
            { 'Т', 'T' },
            { 'Х', 'X' },
            // Строчная кириллица -> латиница (для режима с учётом регистра)
            { 'а', 'a' },
            { 'е', 'e' },
            { 'о', 'o' },
            { 'р', 'p' },
            { 'с', 'c' },
            { 'х', 'x' }
        };

        /// <summary>
        /// Очищает строку для отображения: заменяет \u00A0 и переносы на пробел, сжимает пробелы, делает Trim.
        /// </summary>
        public static string CleanDisplayText(string input)
        {
            if (string.IsNullOrEmpty(input))
            {
                return string.Empty;
            }

            var sb = new StringBuilder(input.Length);
            bool prevWasSpace = true;

            foreach (char raw in input)
            {
                if (raw == '\u200B' || raw == '\uFEFF')
                {
                    continue;
                }

                bool isSpace = raw == ' ' || raw == '\u00A0' || raw == '\u2007' || raw == '\u202F' ||
                               raw == '\t' || raw == '\r' || raw == '\n' || char.IsWhiteSpace(raw);

                if (isSpace)
                {
                    if (!prevWasSpace)
                    {
                        sb.Append(' ');
                        prevWasSpace = true;
                    }
                }
                else
                {
                    sb.Append(raw);
                    prevWasSpace = false;
                }
            }

            int len = sb.Length;
            while (len > 0 && sb[len - 1] == ' ')
            {
                len--;
            }

            return sb.ToString(0, len);
        }

        public static string Normalize(string input, ComparisonOptions options)
        {
            bool ignoreCase = options?.IgnoreCase ?? true;
            bool unifyCyrillicLatin = options?.UnifyCyrillicLatin ?? true;
            return Normalize(input, ignoreCase, unifyCyrillicLatin);
        }

        public static string Normalize(string input, bool ignoreCase, bool unifyCyrillicLatin)
        {
            string cleaned = CleanDisplayText(input);
            if (cleaned.Length == 0)
            {
                return string.Empty;
            }

            if (ignoreCase)
            {
                cleaned = cleaned.ToUpperInvariant();
            }

            var sb = new StringBuilder(cleaned.Length);
            foreach (char ch in cleaned)
            {
                char current = ch;
                if (current == 'ё')
                {
                    current = 'е';
                }
                else if (current == 'Ё')
                {
                    current = 'Е';
                }

                if (unifyCyrillicLatin && HomoglyphMap.TryGetValue(current, out char mapped))
                {
                    current = mapped;
                }

                sb.Append(current);
            }

            return sb.ToString();
        }
    }
}
