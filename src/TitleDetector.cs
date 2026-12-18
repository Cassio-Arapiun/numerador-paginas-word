using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace NumeradorWord
{
    public enum TitleSource
    {
        Structure = 0,
        Pattern = 1,
        Visual = 2,
        Manual = 3
    }

    public class TitleCandidate
    {
        public string Text { get; set; }
        public TitleSource Source { get; set; }
        public bool Enabled { get; set; }

        public TitleCandidate()
        {
            Text = string.Empty;
            Enabled = true;
        }

        public string SourceLabel
        {
            get
            {
                switch (Source)
                {
                    case TitleSource.Structure: return "estrutura do Word";
                    case TitleSource.Pattern: return "sugestão por texto";
                    case TitleSource.Visual: return "sugestão visual";
                    default: return "manual";
                }
            }
        }
    }

    /// <summary>Dados de um parágrafo do corpo do documento, na ordem em que aparecem.</summary>
    public class ParagraphInfo
    {
        public int Page { get; set; }
        public string Text { get; set; }
        public string StyleName { get; set; }
        /// <summary>1 a 9 para títulos (outlineLvl 0 a 8); 10 para corpo de texto.</summary>
        public int OutlineLevel { get; set; }
        /// <summary>Zero quando o parágrafo mistura tamanhos.</summary>
        public float FontSize { get; set; }
        public bool Bold { get; set; }
        public bool AllCaps { get; set; }
        public bool InTable { get; set; }

        public ParagraphInfo()
        {
            Text = string.Empty;
            StyleName = string.Empty;
            OutlineLevel = 10;
        }
    }

    public static class TitleDetector
    {
        private static readonly Regex Numbered = new Regex(@"^\d{1,2}(\.\d{1,2}){0,4}\.?\s+\p{L}");
        private static readonly Regex Prefixed = new Regex(@"^(CAPITULO|ANEXO|APENDICE)\b");
        private static readonly Regex Institutional = new Regex(
            @"\b(UNIVERSIDADE|FACULDADE|INSTITUTO|CENTRO UNIVERSITARIO|CURSO DE|PROGRAMA DE|DEPARTAMENTO|CAMPUS|COORDENACAO)\b");
        private static readonly Regex TocEntry = new Regex(@"(\t|\.{4,}|…{2,})\s*([0-9]+|[ivxlcIVXLC]+)\s*$");

        private static readonly HashSet<string> KnownSections = new HashSet<string>
        {
            "INTRODUCAO", "CONCLUSAO", "CONCLUSOES", "CONSIDERACOES FINAIS", "REFERENCIAS",
            "REFERENCIAS BIBLIOGRAFICAS", "AGRADECIMENTOS", "DEDICATORIA", "RESUMO", "ABSTRACT",
            "SUMARIO", "METODOLOGIA", "RESULTADOS", "RESULTADOS E DISCUSSAO", "REVISAO DE LITERATURA"
        };

        /// <summary>Devolve os candidatos a título de cada página (índice 0 = página 1).</summary>
        public static List<List<TitleCandidate>> Detect(IList<ParagraphInfo> paragraphs, int totalPages)
        {
            var result = new List<List<TitleCandidate>>();
            for (int i = 0; i < totalPages; i++) result.Add(new List<TitleCandidate>());
            if (paragraphs == null) return result;

            float bodySize = BodyFontSize(paragraphs);
            HashSet<string> recurring = RecurringLines(paragraphs);

            for (int i = 0; i < paragraphs.Count; i++)
            {
                ParagraphInfo p = paragraphs[i];
                if (p.Page < 1 || p.Page > totalPages) continue;

                string text = (p.Text ?? string.Empty).Trim();
                if (text.Length == 0 || IsTocEntry(p, text)) continue;

                TitleSource source;
                if (p.OutlineLevel >= 1 && p.OutlineLevel <= 9)
                {
                    source = TitleSource.Structure;
                }
                else
                {
                    string key = Normalize(text);
                    if (p.InTable || Institutional.IsMatch(key)) continue;

                    if (MatchesPattern(p, text, key, bodySize))
                    {
                        source = TitleSource.Pattern;
                    }
                    else if (p.Page > 1 && !recurring.Contains(key) && LooksLikeTitle(paragraphs, i, text, bodySize))
                    {
                        source = TitleSource.Visual;
                    }
                    else
                    {
                        continue;
                    }
                }

                List<TitleCandidate> page = result[p.Page - 1];
                string clean = Regex.Replace(text, @"\s+", " ");
                if (!page.Any(c => c.Text == clean))
                {
                    page.Add(new TitleCandidate { Text = clean, Source = source });
                }
            }

            // Havendo evidência mais forte na página, a sugestão apenas visual vira ruído.
            foreach (List<TitleCandidate> page in result)
            {
                if (page.Any(c => c.Source != TitleSource.Visual)) page.RemoveAll(c => c.Source == TitleSource.Visual);
            }
            return result;
        }

        /// <summary>
        /// Texto da coluna "Títulos/Capítulos": os títulos marcados da página; senão o último título anterior
        /// com "(continuação)"; senão o conteúdo da página.
        /// </summary>
        public static string Describe(IList<WordPageInfo> pages, int index)
        {
            WordPageInfo page = pages[index];
            List<TitleCandidate> own = Active(page);
            if (own.Count > 0)
            {
                return string.Join(Environment.NewLine,
                    own.Select(c => c.Text + "  [" + c.SourceLabel + "]").ToArray());
            }

            for (int i = index - 1; i >= 0; i--)
            {
                List<TitleCandidate> previous = Active(pages[i]);
                if (previous.Count > 0) return previous[previous.Count - 1].Text + " (continuação)";
            }
            return page.HeadingPreview;
        }

        private static List<TitleCandidate> Active(WordPageInfo page)
        {
            return page.Titles == null
                ? new List<TitleCandidate>()
                : page.Titles.Where(c => c.Enabled && !string.IsNullOrWhiteSpace(c.Text)).ToList();
        }

        private static bool IsTocEntry(ParagraphInfo p, string text)
        {
            string style = Normalize(p.StyleName ?? string.Empty);
            // "Sumário 1", "TOC 2"; o título da própria página de sumário não tem número no estilo.
            return Regex.IsMatch(style, @"^(TOC|SUMARIO|INDICE) \d") || TocEntry.IsMatch(text);
        }

        private static bool MatchesPattern(ParagraphInfo p, string text, string key, float bodySize)
        {
            if (text.Length > 90) return false;
            bool emphasized = p.Bold || p.AllCaps || IsUpperCase(text) || p.FontSize > bodySize + 0.4f;
            if (!emphasized) return false;

            if (KnownSections.Contains(key.TrimEnd(':'))) return true;
            if (Prefixed.IsMatch(key)) return true;
            return Numbered.IsMatch(text) && !EndsWithPunctuation(text);
        }

        private static bool LooksLikeTitle(IList<ParagraphInfo> all, int i, string text, float bodySize)
        {
            ParagraphInfo p = all[i];
            if (text.Length > 70 || EndsWithPunctuation(text) || !text.Any(char.IsLetter)) return false;
            if (p.FontSize < bodySize + 1f) return false;

            bool blankBefore = i == 0 || all[i - 1].Page != p.Page || string.IsNullOrWhiteSpace(all[i - 1].Text);
            bool blankAfter = i == all.Count - 1 || string.IsNullOrWhiteSpace(all[i + 1].Text);
            return blankBefore || blankAfter;
        }

        /// <summary>Tamanho de fonte que cobre mais caracteres do documento.</summary>
        private static float BodyFontSize(IList<ParagraphInfo> paragraphs)
        {
            var weights = new Dictionary<float, int>();
            foreach (ParagraphInfo p in paragraphs)
            {
                if (p.FontSize <= 0 || string.IsNullOrWhiteSpace(p.Text)) continue;
                int current;
                weights.TryGetValue(p.FontSize, out current);
                weights[p.FontSize] = current + p.Text.Length;
            }
            return weights.Count == 0 ? 12f : weights.OrderByDescending(w => w.Value).First().Key;
        }

        private static HashSet<string> RecurringLines(IList<ParagraphInfo> paragraphs)
        {
            return new HashSet<string>(paragraphs
                .Where(p => !string.IsNullOrWhiteSpace(p.Text))
                .GroupBy(p => Normalize(p.Text))
                .Where(g => g.Select(p => p.Page).Distinct().Count() > 1)
                .Select(g => g.Key));
        }

        private static bool EndsWithPunctuation(string text)
        {
            return ".,;:!?".IndexOf(text[text.Length - 1]) >= 0;
        }

        private static bool IsUpperCase(string text)
        {
            return text.Any(char.IsLetter) && !text.Any(char.IsLower);
        }

        /// <summary>Maiúsculas, sem acentos e com espaços simples, para comparação.</summary>
        private static string Normalize(string text)
        {
            var sb = new StringBuilder();
            foreach (char c in text.Trim().Normalize(NormalizationForm.FormD))
            {
                if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark) sb.Append(c);
            }
            return Regex.Replace(sb.ToString().ToUpperInvariant(), @"\s+", " ");
        }
    }
}
