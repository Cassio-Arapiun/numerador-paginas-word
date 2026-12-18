using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Windows.Forms;
using NumeradorWord;

namespace NumeradorWord.Tests
{
    internal static class UnitTests
    {
        private static int _passed;
        private static int _failed;

        [STAThread]
        private static int Main()
        {
            Console.OutputEncoding = Encoding.UTF8;
            Console.WriteLine("================================================");
            Console.WriteLine("  Numerador de Páginas Word — Testes Unitários");
            Console.WriteLine("================================================\n");

            Run("ComputeAssignments_RealPageNumber_Default", Test_ComputeAssignments_RealPageNumber_Default);
            Run("ComputeAssignments_RealPageNumber_CustomStart", Test_ComputeAssignments_RealPageNumber_CustomStart);
            Run("ComputeAssignments_SequentialSelected", Test_ComputeAssignments_SequentialSelected);
            Run("ComputeAssignments_AllFormatStyles", Test_ComputeAssignments_AllFormatStyles);
            Run("ComputeAssignments_CustomOverridePerPage", Test_ComputeAssignments_CustomOverridePerPage);
            Run("ComputeAssignments_EmptyAndNullInputs", Test_ComputeAssignments_EmptyAndNullInputs);
            Run("ComputeAssignments_AllUnchecked", Test_ComputeAssignments_AllUnchecked);

            Run("UnselectLeadingPages_KeepsOtherChoices", Test_UnselectLeadingPages_KeepsOtherChoices);
            Run("SelectFrom_ParityCountsFromStartPage", Test_SelectFrom_ParityCountsFromStartPage);
            Run("TitleDetector_SourcesAndExclusions", Test_TitleDetector_SourcesAndExclusions);
            Run("TitleDetector_ContinuationAndFallback", Test_TitleDetector_ContinuationAndFallback);
            Run("AppSettings_RoundTripAndFallback", Test_AppSettings_RoundTripAndFallback);

            Run("ToRoman_StandardAndBoundaryValues", Test_ToRoman_StandardAndBoundaryValues);

            Run("ParsePageRange_SingleAndMultiRanges", Test_ParsePageRange_SingleAndMultiRanges);
            Run("ParsePageRange_OpenEndedAndReversed", Test_ParsePageRange_OpenEndedAndReversed);
            Run("ParsePageRange_SemicolonsAndClamping", Test_ParsePageRange_SemicolonsAndClamping);
            Run("ParsePageRange_InvalidInputsReturnError", Test_ParsePageRange_InvalidInputsReturnError);

            Run("BuildDefaultOutputPath_VariousExtensions", Test_BuildDefaultOutputPath_VariousExtensions);
            Run("EscapeForWordIfLiteral_QuotesAndBackslashes", Test_EscapeForWordIfLiteral_QuotesAndBackslashes);

            Run("OpenXmlFallback_ExactPagesWithoutDoubleCounting", Test_OpenXmlFallback_ExactPagesWithoutDoubleCounting);
            Run("OpenXmlFallback_WordAndCharCounts", Test_OpenXmlFallback_WordAndCharCounts);
            Run("OpenXmlFallback_InvalidFileThrows", Test_OpenXmlFallback_InvalidFileThrows);

            Run("UiSmoke_MainFormAndDialogsInstantiateAndDispose", Test_UiSmoke_MainFormAndDialogsInstantiateAndDispose);

            Console.WriteLine("\n================================================");
            Console.WriteLine(string.Format("  Resultado: {0} passou(aram) | {1} falhou(aram)", _passed, _failed));
            Console.WriteLine("================================================");

            return _failed == 0 ? 0 : 1;
        }

        private static void Run(string name, Action test)
        {
            try
            {
                test();
                _passed++;
                Console.ForegroundColor = ConsoleColor.Green;
                Console.Write("[PASS] ");
                Console.ResetColor();
                Console.WriteLine(name);
            }
            catch (Exception ex)
            {
                _failed++;
                Console.ForegroundColor = ConsoleColor.Red;
                Console.Write("[FAIL] ");
                Console.ResetColor();
                Console.WriteLine(name + " -> " + ex.Message);
            }
        }

        private static void AssertEqual<T>(T expected, T actual, string message = "")
        {
            if (!EqualityComparer<T>.Default.Equals(expected, actual))
            {
                throw new Exception(string.Format("{0} (esperado: '{1}', obtido: '{2}')", message, expected, actual));
            }
        }

        private static void AssertTrue(bool condition, string message)
        {
            if (!condition) throw new Exception(message);
        }

        private static List<WordPageInfo> CreateSamplePages(int count, params int[] selectedPages)
        {
            var set = new HashSet<int>(selectedPages);
            var list = new List<WordPageInfo>();
            for (int i = 1; i <= count; i++)
            {
                list.Add(new WordPageInfo
                {
                    PageNumber = i,
                    HeadingPreview = "Página " + i,
                    TextPreview = "Conteúdo da página " + i,
                    IsSelected = set.Contains(i)
                });
            }
            return list;
        }

        // ==================== NumberingCalculator Tests ====================

        private static void Test_ComputeAssignments_RealPageNumber_Default()
        {
            var pages = CreateSamplePages(6, 3, 4, 6);
            var opts = new NumberingOptions { Mode = NumberingMode.RealPageNumber, StartNumber = 1 };
            var res = NumberingCalculator.ComputeAssignments(pages, opts);

            AssertEqual(6, res.Count, "Total assignments");
            AssertTrue(!res[0].IsNumbered && res[0].DisplayText == "", "Page 1 unnumbered");
            AssertTrue(!res[1].IsNumbered, "Page 2 unnumbered");
            AssertTrue(res[2].IsNumbered && res[2].DisplayText == "3", "Page 3 -> 3");
            AssertTrue(res[3].IsNumbered && res[3].DisplayText == "4", "Page 4 -> 4");
            AssertTrue(!res[4].IsNumbered, "Page 5 unnumbered");
            AssertTrue(res[5].IsNumbered && res[5].DisplayText == "6", "Page 6 -> 6");
        }

        private static void Test_ComputeAssignments_RealPageNumber_CustomStart()
        {
            var pages = CreateSamplePages(4, 2, 4);
            var opts = new NumberingOptions { Mode = NumberingMode.RealPageNumber, StartNumber = 10 };
            var res = NumberingCalculator.ComputeAssignments(pages, opts);

            AssertEqual("11", res[1].DisplayText, "Page 2 with start 10 -> 11");
            AssertEqual("13", res[3].DisplayText, "Page 4 with start 10 -> 13");
        }

        private static void Test_ComputeAssignments_SequentialSelected()
        {
            var pages = CreateSamplePages(6, 3, 5, 6);
            var opts = new NumberingOptions { Mode = NumberingMode.SequentialSelected, StartNumber = 1 };
            var res = NumberingCalculator.ComputeAssignments(pages, opts);

            AssertEqual("1", res[2].DisplayText, "1st selected -> 1");
            AssertEqual("2", res[4].DisplayText, "2nd selected -> 2");
            AssertEqual("3", res[5].DisplayText, "3rd selected -> 3");
        }

        private static void Test_ComputeAssignments_AllFormatStyles()
        {
            var pages = CreateSamplePages(10, 4, 5);

            var r1 = NumberingCalculator.ComputeAssignments(pages, new NumberingOptions { FormatStyle = NumberFormatStyle.PagePrefix });
            AssertEqual("Página 4", r1[3].DisplayText, "PagePrefix");

            var r2 = NumberingCalculator.ComputeAssignments(pages, new NumberingOptions { FormatStyle = NumberFormatStyle.SlashTotalDoc });
            AssertEqual("4 / 10", r2[3].DisplayText, "SlashTotalDoc");

            var r3 = NumberingCalculator.ComputeAssignments(pages, new NumberingOptions { FormatStyle = NumberFormatStyle.PageOfTotalDoc });
            AssertEqual("Página 4 de 10", r3[3].DisplayText, "PageOfTotalDoc");

            var r4 = NumberingCalculator.ComputeAssignments(pages, new NumberingOptions { FormatStyle = NumberFormatStyle.PageOfTotalSelected });
            AssertEqual("Página 4 de 2", r4[3].DisplayText, "PageOfTotalSelected");

            var r5 = NumberingCalculator.ComputeAssignments(pages, new NumberingOptions { FormatStyle = NumberFormatStyle.RomanUpper });
            AssertEqual("IV", r5[3].DisplayText, "RomanUpper");

            var r6 = NumberingCalculator.ComputeAssignments(pages, new NumberingOptions { FormatStyle = NumberFormatStyle.RomanLower });
            AssertEqual("iv", r6[3].DisplayText, "RomanLower");

            var r7 = NumberingCalculator.ComputeAssignments(pages, new NumberingOptions
            {
                FormatStyle = NumberFormatStyle.Custom,
                CustomPrefix = "[",
                CustomSuffix = "]"
            });
            AssertEqual("[4]", r7[3].DisplayText, "Custom prefix/suffix");
        }

        private static void Test_ComputeAssignments_CustomOverridePerPage()
        {
            var pages = CreateSamplePages(3, 1, 2, 3);
            pages[2].CustomOverride = "Anexo A";
            var res = NumberingCalculator.ComputeAssignments(pages, new NumberingOptions());

            AssertEqual("1", res[0].DisplayText, "Normal page 1");
            AssertEqual("2", res[1].DisplayText, "Normal page 2");
            AssertEqual("Anexo A", res[2].DisplayText, "Overridden page 3");
        }

        private static void Test_ComputeAssignments_EmptyAndNullInputs()
        {
            AssertEqual(0, NumberingCalculator.ComputeAssignments(null, new NumberingOptions()).Count, "Null pages");
            AssertEqual(0, NumberingCalculator.ComputeAssignments(new List<WordPageInfo>(), null).Count, "Empty pages + null options");

            var pages = CreateSamplePages(2, 1, 2);
            var res = NumberingCalculator.ComputeAssignments(pages, null);
            AssertEqual("1", res[0].DisplayText, "Null options fallback");
        }

        private static void Test_ComputeAssignments_AllUnchecked()
        {
            var pages = CreateSamplePages(4);
            var res = NumberingCalculator.ComputeAssignments(pages, new NumberingOptions());
            foreach (var a in res)
            {
                AssertTrue(!a.IsNumbered && a.DisplayText == "", "Unchecked page should not be numbered");
            }
        }

        private static void Test_ToRoman_StandardAndBoundaryValues()
        {
            AssertEqual("0", NumberingCalculator.ToRoman(0), "0");
            AssertEqual("-5", NumberingCalculator.ToRoman(-5), "-5");
            AssertEqual("I", NumberingCalculator.ToRoman(1), "1");
            AssertEqual("IV", NumberingCalculator.ToRoman(4), "4");
            AssertEqual("IX", NumberingCalculator.ToRoman(9), "9");
            AssertEqual("XIV", NumberingCalculator.ToRoman(14), "14");
            AssertEqual("XLII", NumberingCalculator.ToRoman(42), "42");
            AssertEqual("XCIX", NumberingCalculator.ToRoman(99), "99");
            AssertEqual("CDXLIV", NumberingCalculator.ToRoman(444), "444");
            AssertEqual("MCMXCIX", NumberingCalculator.ToRoman(1999), "1999");
            AssertEqual("MMXXVI", NumberingCalculator.ToRoman(2026), "2026");
            AssertEqual("MMMCMXCIX", NumberingCalculator.ToRoman(3999), "3999");
            AssertEqual("4000", NumberingCalculator.ToRoman(4000), "4000 out of Roman range");
        }

        private static void Test_ParsePageRange_SingleAndMultiRanges()
        {
            string err;
            var set = NumberingCalculator.ParsePageRange("2, 4-6, 9", 10, out err);
            AssertTrue(err == null, "No error expected: " + err);
            AssertEqual(5, set.Count, "Count");
            AssertTrue(set.Contains(2) && set.Contains(4) && set.Contains(5) && set.Contains(6) && set.Contains(9), "Contains expected pages");
        }

        private static void Test_ParsePageRange_OpenEndedAndReversed()
        {
            string err;
            var s1 = NumberingCalculator.ParsePageRange("-3, 8-", 10, out err);
            AssertTrue(err == null, "Open ranges valid");
            AssertEqual(6, s1.Count, "1,2,3,8,9,10");
            AssertTrue(s1.Contains(1) && s1.Contains(3) && s1.Contains(8) && s1.Contains(10), "Expected open bounds");

            var s2 = NumberingCalculator.ParsePageRange("7-5", 10, out err);
            AssertTrue(err == null, "Reversed range auto-swapped");
            AssertEqual(3, s2.Count, "5,6,7");
        }

        private static void Test_ParsePageRange_SemicolonsAndClamping()
        {
            string err;
            var set = NumberingCalculator.ParsePageRange("1; 8-99", 10, out err);
            AssertTrue(err == null, "Clamping valid");
            AssertEqual(4, set.Count, "1, 8, 9, 10");
            AssertTrue(!set.Contains(11), "Should clamp at totalPages");
        }

        private static void Test_ParsePageRange_InvalidInputsReturnError()
        {
            string err;
            NumberingCalculator.ParsePageRange("", 10, out err);
            AssertTrue(err != null, "Empty expression should error");

            NumberingCalculator.ParsePageRange("abc", 10, out err);
            AssertTrue(err != null, "Non-numeric token should error");

            NumberingCalculator.ParsePageRange("20, 30", 10, out err);
            AssertTrue(err != null, "Out-of-range singles should error");

            NumberingCalculator.ParsePageRange("1-2", 0, out err);
            AssertTrue(err != null, "Zero totalPages should error");
        }

        private static void Test_BuildDefaultOutputPath_VariousExtensions()
        {
            AssertEqual(@"C:\docs\tcc_numerado.docx", NumberingCalculator.BuildDefaultOutputPath(@"C:\docs\tcc.docx"), "Normal docx");
            AssertEqual(@"C:\docs\tcc_numerado.docx", NumberingCalculator.BuildDefaultOutputPath(@"C:\docs\tcc_numerado.docx"), "Already suffixed");
            AssertEqual(@"C:\docs\relatorio_numerado.doc", NumberingCalculator.BuildDefaultOutputPath(@"C:\docs\relatorio.doc"), "Legacy doc");
        }

        private static void Test_EscapeForWordIfLiteral_QuotesAndBackslashes()
        {
            AssertEqual("", NumberingCalculator.EscapeForWordIfLiteral(null), "Null");
            AssertEqual("Pág. \\\"1\\\"", NumberingCalculator.EscapeForWordIfLiteral("Pág. \"1\""), "Double quotes escaped");
            AssertEqual("A\\\\B", NumberingCalculator.EscapeForWordIfLiteral("A\\B"), "Backslash escaped");
        }

        // ==================== OpenXmlFallbackService Tests ====================

        private static string CreateSyntheticDocx(int appPages, string documentBodyXml)
        {
            string path = Path.Combine(Path.GetTempPath(), "numword_ut_" + Guid.NewGuid().ToString("N") + ".docx");
            using (var zip = ZipFile.Open(path, ZipArchiveMode.Create))
            {
                var appEntry = zip.CreateEntry("docProps/app.xml");
                using (var sw = new StreamWriter(appEntry.Open(), Encoding.UTF8))
                {
                    sw.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?><Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"><Pages>" + appPages + "</Pages></Properties>");
                }

                var docEntry = zip.CreateEntry("word/document.xml");
                using (var sw = new StreamWriter(docEntry.Open(), Encoding.UTF8))
                {
                    sw.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>" + documentBodyXml + "</w:body></w:document>");
                }
            }
            return path;
        }

        private static void Test_OpenXmlFallback_ExactPagesWithoutDoubleCounting()
        {
            string body =
                "<w:p><w:r><w:t>Capa do Trabalho</w:t></w:r></w:p>" +
                "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>" +
                "<w:p><w:r><w:lastRenderedPageBreak/><w:t>Introdução Geral</w:t></w:r></w:p>" +
                "<w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>" +
                "<w:p><w:r><w:lastRenderedPageBreak/><w:t>Conclusão Final</w:t></w:r></w:p>";

            string path = CreateSyntheticDocx(3, body);
            try
            {
                var info = OpenXmlFallbackService.InspectDocx(path);
                AssertEqual(3, info.TotalPages, "Must count 3 pages without double-counting br+lastRenderedPageBreak");
                AssertEqual("Capa do Trabalho", info.Pages[0].HeadingPreview, "Page 1 heading");
                AssertEqual("Introdução Geral", info.Pages[1].HeadingPreview, "Page 2 heading");
                AssertEqual("Conclusão Final", info.Pages[2].HeadingPreview, "Page 3 heading");
            }
            finally
            {
                try { File.Delete(path); } catch { }
            }
        }

        private static void Test_OpenXmlFallback_WordAndCharCounts()
        {
            string body = "<w:p><w:r><w:t>Pré-requisito de e-mail em 18/12/2026</w:t></w:r></w:p>";
            string path = CreateSyntheticDocx(1, body);
            try
            {
                var info = OpenXmlFallbackService.InspectDocx(path);
                AssertEqual(5, info.Pages[0].WordCount, "Hyphenated words & date count as 1 word each");
                AssertEqual(37, info.Pages[0].CharCount, "Characters with spaces");
                AssertEqual(33, info.Pages[0].CharCountNoSpaces, "Characters without spaces");
            }
            finally
            {
                try { File.Delete(path); } catch { }
            }
        }

        private static void Test_OpenXmlFallback_InvalidFileThrows()
        {
            bool threwMissing = false;
            try { OpenXmlFallbackService.InspectDocx(@"C:\nao_existe_12345.docx"); }
            catch (FileNotFoundException) { threwMissing = true; }
            AssertTrue(threwMissing, "Missing file must throw FileNotFoundException");

            string tempTxt = Path.Combine(Path.GetTempPath(), "numword_ut_" + Guid.NewGuid().ToString("N") + ".doc");
            File.WriteAllText(tempTxt, "dummy");
            bool threwUnsupported = false;
            try { OpenXmlFallbackService.InspectDocx(tempTxt); }
            catch (NotSupportedException) { threwUnsupported = true; }
            finally { try { File.Delete(tempTxt); } catch { } }
            AssertTrue(threwUnsupported, "Legacy .doc in OpenXML fallback must throw NotSupportedException");
        }

        private static void Test_UnselectLeadingPages_KeepsOtherChoices()
        {
            var pages = CreateSamplePages(5, 1, 2, 3, 5);
            NumberingCalculator.UnselectLeadingPages(pages, 2);
            AssertTrue(!pages[0].IsSelected && !pages[1].IsSelected, "Leading pages unchecked");
            AssertTrue(pages[2].IsSelected && !pages[3].IsSelected && pages[4].IsSelected, "Other choices kept");
            NumberingCalculator.UnselectLeadingPages(pages, 99);
            AssertTrue(!pages[4].IsSelected, "Count beyond total is safe");
        }

        private static void Test_SelectFrom_ParityCountsFromStartPage()
        {
            var pages = CreateSamplePages(10);
            AssertEqual(3, NumberingCalculator.SelectFrom(pages, 6, PageParity.Even), "Even from 6");
            AssertTrue(!pages[1].IsSelected && !pages[3].IsSelected, "Even pages before 6 stay unchecked");
            AssertTrue(pages[5].IsSelected && !pages[6].IsSelected && pages[7].IsSelected && pages[9].IsSelected, "6, 8, 10");
            AssertEqual(2, NumberingCalculator.SelectFrom(pages, 6, PageParity.Odd), "Odd from 6");
            AssertEqual(5, NumberingCalculator.SelectFrom(pages, 6, PageParity.All), "All from 6");
        }

        private static ParagraphInfo Para(int page, string text, float size = 12f, bool bold = false, int level = 10, bool table = false, string style = "")
        {
            return new ParagraphInfo { Page = page, Text = text, FontSize = size, Bold = bold, OutlineLevel = level, InTable = table, StyleName = style };
        }

        private static void Test_TitleDetector_SourcesAndExclusions()
        {
            string body = "Um parágrafo de corpo de texto suficientemente longo para definir o tamanho predominante.";
            var list = new List<ParagraphInfo>
            {
                Para(1, "UNIVERSIDADE FEDERAL", 14, true), Para(1, "Meu Trabalho", 18, true), Para(1, ""),
                Para(2, "1 INTRODUÇÃO\t5", 12, true), Para(2, "2 Método ........ 9", 12, true), Para(2, "Entrada", 12, true, 1, false, "Sumário 1"),
                Para(3, "Contexto do estudo", 12, false, 2), Para(3, body), Para(3, "Título grande", 16),
                Para(4, "1.1 Objetivos", 12, true), Para(4, "1. item de lista.", 12, true), Para(4, "Célula", 16, true, 10, true), Para(4, body),
                Para(5, ""), Para(5, "Um olhar sobre o campo", 16), Para(5, body),
                Para(6, "REFERÊNCIAS", 12), Para(6, body),
                Para(7, "Introdução", 12), Para(7, body)
            };
            var found = TitleDetector.Detect(list, 7);
            AssertEqual(0, found[0].Count, "Cover: institutional and visual excluded");
            AssertEqual(0, found[1].Count, "TOC entries excluded");
            AssertEqual(1, found[2].Count, "Structure drops visual noise");
            AssertEqual(TitleSource.Structure, found[2][0].Source);
            AssertEqual(1, found[3].Count, "Numbered only, no list item or table cell");
            AssertEqual(TitleSource.Pattern, found[3][0].Source);
            AssertEqual(TitleSource.Visual, found[4][0].Source);
            AssertEqual("REFERÊNCIAS", found[5][0].Text);
            AssertEqual(0, found[6].Count, "Known section without emphasis");
        }

        private static void Test_TitleDetector_ContinuationAndFallback()
        {
            var pages = CreateSamplePages(3);
            pages[0].HeadingPreview = "Capa";
            foreach (var p in pages) p.Titles = new List<TitleCandidate>();
            pages[1].Titles.Add(new TitleCandidate { Text = "Método", Source = TitleSource.Structure });
            AssertEqual("Capa", TitleDetector.Describe(pages, 0), "No previous title: content");
            AssertEqual("Método  [estrutura do Word]", TitleDetector.Describe(pages, 1));
            AssertEqual("Método (continuação)", TitleDetector.Describe(pages, 2));
            pages[1].Titles[0].Enabled = false;
            AssertEqual(pages[2].HeadingPreview, TitleDetector.Describe(pages, 2), "Unchecked title is ignored");
        }

        private static void Test_AppSettings_RoundTripAndFallback()
        {
            string path = Path.Combine(Path.GetTempPath(), "numword_ut_" + Guid.NewGuid().ToString("N") + ".ini");
            try
            {
                AssertEqual(NumberPosition.Footer, AppSettings.Load(path).Position, "Missing file uses defaults");

                new AppSettings
                {
                    Mode = NumberingMode.SequentialSelected,
                    Position = NumberPosition.Header,
                    FormatStyle = NumberFormatStyle.Custom,
                    CustomPrefix = "Fl. = ",
                    CustomSuffix = " ",
                    FontName = "Times New Roman",
                    FontSize = 12,
                    Bold = true
                }.Save(path);
                AppSettings loaded = AppSettings.Load(path);
                AssertEqual(NumberingMode.SequentialSelected, loaded.Mode);
                AssertEqual(NumberPosition.Header, loaded.Position);
                AssertEqual("Fl. = ", loaded.CustomPrefix);
                AssertEqual(" ", loaded.CustomSuffix);
                AssertEqual("Times New Roman", loaded.FontName);
                AssertEqual(12, loaded.FontSize);
                AssertTrue(loaded.Bold, "Bold restored");

                File.WriteAllText(path, "Mode=999\nPosition=lixo\nFontSize=abc");
                loaded = AppSettings.Load(path);
                AssertEqual(NumberingMode.RealPageNumber, loaded.Mode, "Invalid enum");
                AssertEqual(NumberPosition.Footer, loaded.Position, "Garbage enum");
                AssertEqual(10, loaded.FontSize, "Garbage size");

                new AppSettings { Remember = false, Bold = true }.Save(path);
                loaded = AppSettings.Load(path);
                AssertTrue(!loaded.Remember && !loaded.Bold, "Remember=false keeps defaults");
            }
            finally
            {
                try { File.Delete(path); } catch { }
            }
        }

        // ==================== UI Instantiation Smoke Tests ====================

        private static void Test_UiSmoke_MainFormAndDialogsInstantiateAndDispose()
        {
            using (var splash = new SplashForm())
            {
                splash.SetProgress(0.5f, "Testando...");
                AssertTrue(splash.Width > 0 && splash.Height > 0, "SplashForm valid dimensions");
            }

            using (var about = new ModernAboutDialog(1f))
            {
                AssertTrue(about.Width > 0 && about.Height > 0, "ModernAboutDialog valid dimensions");
            }

            using (var okDlg = new ModernSuccessDialog("Salvo", "3 páginas numeradas", "", 1f))
            {
                AssertTrue(okDlg.Width > 0 && okDlg.Height > 0, "ModernSuccessDialog valid dimensions");
            }

            using (var overlay = new LoadingOverlayControl(1f))
            {
                overlay.StartLoading("Lendo...");
                overlay.UpdateLoading(50, "Metade");
                overlay.StopLoading();
                AssertTrue(!overlay.Visible, "LoadingOverlay hides cleanly");
            }

            using (var form = new MainForm(null))
            {
                AssertTrue(form.Width > 0 && form.Height > 0, "MainForm instantiates cleanly");
            }
        }
    }
}
