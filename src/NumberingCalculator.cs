using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace NumeradorWord
{
    public static class NumberingCalculator
    {
        public static List<PageNumberAssignment> ComputeAssignments(
            IList<WordPageInfo> pages,
            NumberingOptions options)
        {
            var result = new List<PageNumberAssignment>();
            if (pages == null || pages.Count == 0)
            {
                return result;
            }
            if (options == null)
            {
                options = new NumberingOptions();
            }

            int totalDocPages = pages.Count;
            int totalSelected = 0;
            for (int i = 0; i < pages.Count; i++)
            {
                if (pages[i].IsSelected)
                {
                    totalSelected++;
                }
            }

            int seqIndex = 0;
            for (int i = 0; i < pages.Count; i++)
            {
                WordPageInfo page = pages[i];
                if (!page.IsSelected)
                {
                    result.Add(new PageNumberAssignment
                    {
                        PhysicalPage = page.PageNumber,
                        NumericValue = 0,
                        DisplayText = string.Empty,
                        IsNumbered = false
                    });
                    continue;
                }

                int numericValue;
                if (options.Mode == NumberingMode.RealPageNumber)
                {
                    numericValue = page.PageNumber + (options.StartNumber - 1);
                }
                else
                {
                    numericValue = options.StartNumber + seqIndex;
                }
                seqIndex++;

                string displayText;
                if (!string.IsNullOrWhiteSpace(page.CustomOverride))
                {
                    displayText = page.CustomOverride.Trim();
                }
                else
                {
                    displayText = FormatNumber(numericValue, totalDocPages, totalSelected, options);
                }

                result.Add(new PageNumberAssignment
                {
                    PhysicalPage = page.PageNumber,
                    NumericValue = numericValue,
                    DisplayText = displayText,
                    IsNumbered = true
                });
            }

            return result;
        }

        /// <summary>Desmarca as primeiras <paramref name="count"/> páginas sem alterar as demais.</summary>
        public static void UnselectLeadingPages(IList<WordPageInfo> pages, int count)
        {
            if (pages == null) return;
            for (int i = 0; i < pages.Count && i < count; i++)
            {
                pages[i].IsSelected = false;
            }
        }

        /// <summary>
        /// Marca as páginas a partir de <paramref name="fromPage"/> com a paridade pedida e desmarca as demais.
        /// Devolve quantas ficaram marcadas.
        /// </summary>
        public static int SelectFrom(IList<WordPageInfo> pages, int fromPage, PageParity parity)
        {
            int selected = 0;
            if (pages == null) return selected;
            foreach (WordPageInfo page in pages)
            {
                bool even = page.PageNumber % 2 == 0;
                page.IsSelected = page.PageNumber >= fromPage &&
                    (parity == PageParity.All || (parity == PageParity.Even) == even);
                if (page.IsSelected) selected++;
            }
            return selected;
        }

        public static string FormatNumber(
            int value,
            int totalDocPages,
            int totalSelectedPages,
            NumberingOptions options)
        {
            switch (options.FormatStyle)
            {
                case NumberFormatStyle.Arabic:
                    return value.ToString();

                case NumberFormatStyle.PagePrefix:
                    return "Página " + value;

                case NumberFormatStyle.SlashTotalDoc:
                    return value + " / " + totalDocPages;

                case NumberFormatStyle.PageOfTotalDoc:
                    return "Página " + value + " de " + totalDocPages;

                case NumberFormatStyle.PageOfTotalSelected:
                    return "Página " + value + " de " + totalSelectedPages;

                case NumberFormatStyle.RomanUpper:
                    return ToRoman(value);

                case NumberFormatStyle.RomanLower:
                    return ToRoman(value).ToLowerInvariant();

                case NumberFormatStyle.Custom:
                    return (options.CustomPrefix ?? string.Empty) + value + (options.CustomSuffix ?? string.Empty);

                default:
                    return value.ToString();
            }
        }

        public static string ToRoman(int number)
        {
            if (number <= 0)
            {
                return number.ToString();
            }
            if (number > 3999)
            {
                return number.ToString();
            }

            int[] values = { 1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1 };
            string[] numerals = { "M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I" };

            var sb = new StringBuilder();
            int remaining = number;
            for (int i = 0; i < values.Length; i++)
            {
                while (remaining >= values[i])
                {
                    sb.Append(numerals[i]);
                    remaining -= values[i];
                }
            }
            return sb.ToString();
        }

        /// <summary>
        /// Parses expressions like "3-10, 12, 15-20", "3-", "-5" into a set of valid 1-based page numbers.
        /// </summary>
        public static HashSet<int> ParsePageRange(string expression, int totalPages, out string error)
        {
            error = null;
            var pages = new HashSet<int>();
            if (totalPages <= 0)
            {
                error = "O documento não possui páginas válidas.";
                return pages;
            }
            if (string.IsNullOrWhiteSpace(expression))
            {
                error = "Informe pelo menos uma página ou intervalo (ex: 3-10, 12).";
                return pages;
            }

            string[] tokens = expression.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string rawToken in tokens)
            {
                string token = rawToken.Trim();
                if (token.Length == 0) continue;

                int dashIdx = token.IndexOf('-');
                if (dashIdx >= 0)
                {
                    string left = token.Substring(0, dashIdx).Trim();
                    string right = token.Substring(dashIdx + 1).Trim();

                    int start = 1;
                    int end = totalPages;

                    if (!string.IsNullOrEmpty(left))
                    {
                        if (!int.TryParse(left, out start))
                        {
                            error = "Intervalo inválido: '" + token + "'.";
                            return new HashSet<int>();
                        }
                    }

                    if (!string.IsNullOrEmpty(right))
                    {
                        if (!int.TryParse(right, out end))
                        {
                            error = "Intervalo inválido: '" + token + "'.";
                            return new HashSet<int>();
                        }
                    }

                    if (start > end)
                    {
                        int tmp = start;
                        start = end;
                        end = tmp;
                    }

                    start = Math.Max(1, start);
                    end = Math.Min(totalPages, end);
                    for (int p = start; p <= end; p++)
                    {
                        pages.Add(p);
                    }
                }
                else
                {
                    int single;
                    if (!int.TryParse(token, out single))
                    {
                        error = "Número de página inválido: '" + token + "'.";
                        return new HashSet<int>();
                    }
                    if (single >= 1 && single <= totalPages)
                    {
                        pages.Add(single);
                    }
                }
            }

            if (pages.Count == 0)
            {
                error = "Nenhuma página dentro do intervalo válido (1 a " + totalPages + ").";
            }

            return pages;
        }

        public static string BuildDefaultOutputPath(string sourcePath)
        {
            string dir = Path.GetDirectoryName(sourcePath) ?? string.Empty;
            string name = Path.GetFileNameWithoutExtension(sourcePath);
            string ext = Path.GetExtension(sourcePath);
            if (string.IsNullOrEmpty(ext))
            {
                ext = ".docx";
            }
            if (name.EndsWith("_numerado", StringComparison.OrdinalIgnoreCase))
            {
                return Path.Combine(dir, name + ext);
            }
            return Path.Combine(dir, name + "_numerado" + ext);
        }

        public static string EscapeForWordIfLiteral(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }
            // Word IF field string literals are enclosed in double quotes; escape " and \ safely.
            return text.Replace("\\", "\\\\").Replace("\"", "\\\"");
        }
    }
}
