using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace NumeradorWord
{
    public static class WordComService
    {
        // Word COM constants
        private const int wdAlertsNone = 0;
        private const int wdDoNotSaveChanges = 0;
        private const int wdStatisticWords = 0;
        private const int wdStatisticPages = 2;
        private const int wdStatisticCharacters = 3;
        private const int wdStatisticCharactersWithSpaces = 5;
        private const int wdGoToPage = 1;
        private const int wdGoToAbsolute = 1;
        private const int wdActiveEndSectionNumber = 2;
        private const int wdCollapseStart = 1;
        private const int wdCollapseEnd = 0;
        private const int wdFieldEmpty = -1;
        private const int wdFieldPage = 33;
        private const int wdHeaderFooterPrimary = 1;
        private const int wdHeaderFooterFirstPage = 2;
        private const int wdHeaderFooterEvenPages = 3;
        private const int wdAlignParagraphLeft = 0;
        private const int wdAlignParagraphCenter = 1;
        private const int wdAlignParagraphRight = 2;
        private const int wdExportFormatPDF = 17;
        private const int wdWithInTable = 12;
        private const int wdFormatDocument97 = 0;
        private const int wdFormatRtf = 6;
        private const int wdFormatXmlDocument = 12;

        public static bool IsWordInstalled()
        {
            return Type.GetTypeFromProgID("Word.Application") != null;
        }

        public static WordDocumentInfo InspectDocument(
            string filePath,
            Action<int, int, string> onProgress = null)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                throw new FileNotFoundException("Arquivo Word não encontrado.", filePath);
            }

            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
            {
                throw new InvalidOperationException("Microsoft Word não está instalado neste computador.");
            }

            dynamic wordApp = null;
            dynamic doc = null;

            try
            {
                if (onProgress != null) onProgress(0, 100, "Iniciando Microsoft Word em segundo plano...");

                wordApp = Activator.CreateInstance(wordType);
                wordApp.Visible = false;
                wordApp.DisplayAlerts = wdAlertsNone;
                wordApp.ScreenUpdating = false;

                if (onProgress != null) onProgress(10, 100, "Abrindo documento e calculando páginas...");

                string fullPath = Path.GetFullPath(filePath);
                doc = wordApp.Documents.Open(
                    FileName: fullPath,
                    ConfirmConversions: false,
                    ReadOnly: true,
                    AddToRecentFiles: false,
                    OpenAndRepair: false,
                    NoEncodingDialog: true);

                doc.Repaginate();

                int totalPages = Convert.ToInt32(doc.ComputeStatistics(wdStatisticPages, false));
                if (totalPages < 1) totalPages = 1;

                int sectionCount = Convert.ToInt32(doc.Sections.Count);
                int docEnd = Convert.ToInt32(doc.Content.End);

                var info = new WordDocumentInfo
                {
                    FilePath = fullPath,
                    FileName = Path.GetFileName(fullPath),
                    TotalPages = totalPages,
                    SectionCount = sectionCount,
                    UsedWordCom = true,
                    EngineNote = "Leitura exata via Microsoft Word"
                };

                // Pre-compute start offsets for every page
                int[] pageStarts = new int[totalPages];
                int[] pageSections = new int[totalPages];

                for (int p = 1; p <= totalPages; p++)
                {
                    if (onProgress != null)
                    {
                        int pct = 15 + (int)((p / (double)totalPages) * 80.0);
                        onProgress(pct, 100, "Lendo página " + p + " de " + totalPages + "...");
                    }

                    dynamic goToRange = doc.GoTo(wdGoToPage, wdGoToAbsolute, p);
                    pageStarts[p - 1] = Convert.ToInt32(goToRange.Start);
                    try
                    {
                        pageSections[p - 1] = Convert.ToInt32(goToRange.Information[wdActiveEndSectionNumber]);
                    }
                    catch
                    {
                        pageSections[p - 1] = 1;
                    }
                }

                for (int p = 1; p <= totalPages; p++)
                {
                    int startPos = pageStarts[p - 1];
                    int endPos = (p < totalPages) ? pageStarts[p] : docEnd;
                    if (endPos < startPos) endPos = startPos;

                    string rawText = string.Empty;
                    int nativeWords = -1;
                    int nativeCharsWithSpaces = -1;
                    int nativeCharsNoSpaces = -1;
                    try
                    {
                        dynamic pageRange = doc.Range(startPos, endPos);
                        rawText = pageRange.Text as string ?? string.Empty;
                        nativeWords = Convert.ToInt32(pageRange.ComputeStatistics(wdStatisticWords));
                        nativeCharsWithSpaces = Convert.ToInt32(pageRange.ComputeStatistics(wdStatisticCharactersWithSpaces));
                        nativeCharsNoSpaces = Convert.ToInt32(pageRange.ComputeStatistics(wdStatisticCharacters));
                    }
                    catch
                    {
                        rawText = string.Empty;
                    }

                    string heading;
                    string preview;
                    int fallbackWords;
                    int fallbackChars;
                    int fallbackCharsNoSpaces;
                    ExtractPreview(rawText, out heading, out preview, out fallbackWords, out fallbackChars, out fallbackCharsNoSpaces);

                    info.Pages.Add(new WordPageInfo
                    {
                        PageNumber = p,
                        HeadingPreview = heading,
                        TextPreview = preview,
                        WordCount = nativeWords >= 0 ? nativeWords : fallbackWords,
                        CharCount = nativeCharsWithSpaces >= 0 ? nativeCharsWithSpaces : fallbackChars,
                        CharCountNoSpaces = nativeCharsNoSpaces >= 0 ? nativeCharsNoSpaces : fallbackCharsNoSpaces,
                        SectionIndex = pageSections[p - 1],
                        IsSelected = true
                    });
                }

                if (onProgress != null) onProgress(100, 100, "Leitura concluída: " + totalPages + " página(s).");
                return info;
            }
            finally
            {
                CloseWordQuietly(doc, wordApp);
            }
        }

        /// <summary>Lê os parágrafos do corpo (sem cabeçalhos, rodapés e caixas de texto) para detectar títulos.</summary>
        public static List<ParagraphInfo> ReadParagraphs(
            string filePath,
            int totalPages,
            Action<int, int, string> onProgress = null)
        {
            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
            {
                throw new InvalidOperationException("Microsoft Word não está instalado neste computador.");
            }

            dynamic wordApp = null;
            dynamic doc = null;
            try
            {
                if (onProgress != null) onProgress(5, 100, "Iniciando Microsoft Word...");
                wordApp = Activator.CreateInstance(wordType);
                wordApp.Visible = false;
                wordApp.DisplayAlerts = wdAlertsNone;
                wordApp.ScreenUpdating = false;
                doc = wordApp.Documents.Open(
                    FileName: Path.GetFullPath(filePath),
                    ConfirmConversions: false,
                    ReadOnly: true,
                    AddToRecentFiles: false,
                    OpenAndRepair: false,
                    NoEncodingDialog: true);
                doc.Repaginate();

                var pageStarts = new List<int>();
                for (int p = 1; p <= totalPages; p++)
                {
                    pageStarts.Add(Convert.ToInt32(doc.GoTo(wdGoToPage, wdGoToAbsolute, p).Start));
                }

                var result = new List<ParagraphInfo>();
                int count = Math.Max(1, Convert.ToInt32(doc.Paragraphs.Count));
                int index = 0;
                foreach (dynamic paragraph in doc.Paragraphs)
                {
                    if (onProgress != null && index % 25 == 0)
                    {
                        onProgress(10 + (int)(index * 85.0 / count), 100, "Procurando títulos...");
                    }
                    index++;

                    dynamic range = paragraph.Range;
                    string raw = range.Text as string ?? string.Empty;

                    // Uma quebra de página no início do parágrafo pertence à página anterior.
                    int start = Convert.ToInt32(range.Start) + (raw.Length - raw.TrimStart('\f').Length);
                    int found = pageStarts.BinarySearch(start);
                    int page = found >= 0 ? found + 1 : ~found;

                    var info = new ParagraphInfo
                    {
                        Page = Math.Max(1, page),
                        Text = raw.Trim('\r', '\n', '\a', '\f', '\v', ' ', '\t')
                    };

                    if (info.Text.Length > 0)
                    {
                        try
                        {
                            float size = Convert.ToSingle(range.Font.Size);
                            info.FontSize = size > 0 && size < 1000 ? size : 0;
                        }
                        catch { }
                    }

                    // Só parágrafos curtos podem ser títulos: evita chamadas COM no corpo do texto.
                    if (info.Text.Length > 0 && info.Text.Length <= 200)
                    {
                        try { info.OutlineLevel = Convert.ToInt32(paragraph.OutlineLevel); } catch { }
                        try { info.Bold = Convert.ToInt32(range.Font.Bold) == -1; } catch { }
                        try { info.AllCaps = Convert.ToInt32(range.Font.AllCaps) == -1; } catch { }
                        try { info.InTable = Convert.ToBoolean(range.Information[wdWithInTable]); } catch { }
                        try { info.StyleName = Convert.ToString(range.Style.NameLocal); } catch { }
                        try
                        {
                            string number = range.ListFormat.ListString as string ?? string.Empty;
                            if (number.Any(char.IsDigit)) info.Text = number + " " + info.Text;
                        }
                        catch { }
                    }

                    result.Add(info);
                }
                return result;
            }
            finally
            {
                CloseWordQuietly(doc, wordApp);
            }
        }

        public static ApplyResult ApplyNumbering(
            string sourcePath,
            string outputPath,
            IList<WordPageInfo> pages,
            NumberingOptions options,
            bool exportPdfToo = false,
            Action<int, int, string> onProgress = null)
        {
            if (string.IsNullOrWhiteSpace(sourcePath) || !File.Exists(sourcePath))
            {
                throw new FileNotFoundException("Arquivo Word de origem não encontrado.", sourcePath);
            }

            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
            {
                throw new InvalidOperationException("Microsoft Word não está instalado neste computador.");
            }

            string fullSource = Path.GetFullPath(sourcePath);
            string fullOutput = Path.GetFullPath(outputPath);

            string workingPath = PrepareWorkingCopy(fullSource, fullOutput);

            List<PageNumberAssignment> assignments = NumberingCalculator.ComputeAssignments(pages, options);
            var numbered = new List<PageNumberAssignment>();
            foreach (var a in assignments)
            {
                if (a.IsNumbered) numbered.Add(a);
            }

            dynamic wordApp = null;
            dynamic doc = null;

            try
            {
                if (onProgress != null) onProgress(5, 100, "Abrindo documento no Microsoft Word...");

                wordApp = Activator.CreateInstance(wordType);
                wordApp.Visible = false;
                wordApp.DisplayAlerts = wdAlertsNone;
                wordApp.ScreenUpdating = false;

                doc = wordApp.Documents.Open(
                    FileName: workingPath,
                    ConfirmConversions: false,
                    ReadOnly: false,
                    AddToRecentFiles: false,
                    OpenAndRepair: false,
                    NoEncodingDialog: true);

                doc.Repaginate();
                int actualPages = Convert.ToInt32(doc.ComputeStatistics(wdStatisticPages, false));
                int sectionCount = Convert.ToInt32(doc.Sections.Count);

                // Ensure continuous physical page numbering across all sections so { PAGE } matches 1..N
                for (int s = 1; s <= sectionCount; s++)
                {
                    dynamic sec = doc.Sections.Item(s);
                    try
                    {
                        sec.Headers.Item(wdHeaderFooterPrimary).PageNumbers.RestartNumberingAtSection = false;
                    }
                    catch { }
                    try
                    {
                        sec.Footers.Item(wdHeaderFooterPrimary).PageNumbers.RestartNumberingAtSection = false;
                    }
                    catch { }
                }

                // Check if we can use a super-compact expression (all pages, suffix [K..N], or prefix [1..K])
                bool hasCustomOverrides = false;
                for (int i = 0; i < pages.Count; i++)
                {
                    if (pages[i].IsSelected && !string.IsNullOrWhiteSpace(pages[i].CustomOverride))
                    {
                        hasCustomOverrides = true;
                        break;
                    }
                }

                bool canUseRangeOptimization =
                    !hasCustomOverrides &&
                    numbered.Count > 0 &&
                    IsSingleContiguousRange(numbered);

                for (int s = 1; s <= sectionCount; s++)
                {
                    if (onProgress != null)
                    {
                        int pct = 20 + (int)((s / (double)sectionCount) * 60.0);
                        onProgress(pct, 100, "Aplicando numeração na seção " + s + " de " + sectionCount + "...");
                    }

                    dynamic sec = doc.Sections.Item(s);
                    var activeTypes = new List<int> { wdHeaderFooterPrimary };

                    try
                    {
                        if (Convert.ToInt32(sec.PageSetup.DifferentFirstPageHeaderFooter) != 0)
                        {
                            activeTypes.Add(wdHeaderFooterFirstPage);
                        }
                    }
                    catch { }

                    try
                    {
                        if (Convert.ToInt32(sec.PageSetup.OddAndEvenPagesHeaderFooter) != 0)
                        {
                            activeTypes.Add(wdHeaderFooterEvenPages);
                        }
                    }
                    catch { }

                    foreach (int hfType in activeTypes)
                    {
                        dynamic hf = (options.Position == NumberPosition.Header)
                            ? sec.Headers.Item(hfType)
                            : sec.Footers.Item(hfType);

                        if (s > 1)
                        {
                            bool linked = false;
                            try { linked = Convert.ToBoolean(hf.LinkToPrevious); } catch { }
                            if (linked) continue;
                        }

                        string bookmarkName = "NUMWORD_S" + s + "_T" + hfType;
                        PrepareHeaderFooterRange(doc, hf, bookmarkName, options.ReplaceExistingInTarget);

                        if (numbered.Count == 0)
                        {
                            continue;
                        }

                        dynamic targetRange = hf.Range;
                        if (options.ReplaceExistingInTarget)
                        {
                            targetRange.Text = "";
                            targetRange.Collapse(wdCollapseStart);
                        }
                        else
                        {
                            // Append on a fresh paragraph if existing content is non-empty
                            string existing = targetRange.Text as string ?? string.Empty;
                            if (existing.Trim('\r', '\n', ' ', '\t').Length > 0)
                            {
                                targetRange.Collapse(wdCollapseEnd);
                                targetRange.InsertParagraphAfter();
                                targetRange.Collapse(wdCollapseEnd);
                            }
                            else
                            {
                                targetRange.Collapse(wdCollapseStart);
                            }
                        }

                        int rangeStart = Convert.ToInt32(targetRange.Start);

                        if (canUseRangeOptimization && CanUseFastField(numbered, actualPages))
                        {
                            InsertOptimizedRangeField(hf, targetRange, numbered, actualPages, options);
                        }
                        else
                        {
                            InsertPerPageIfFields(hf, numbered);
                        }

                        int rangeEnd = Convert.ToInt32(hf.Range.End);
                        if (rangeEnd > rangeStart)
                        {
                            try
                            {
                                dynamic fmtRng = hf.Range.Duplicate;
                                fmtRng.Start = rangeStart;
                                fmtRng.End = rangeEnd;

                                ApplyFormatting(fmtRng, options);

                                try
                                {
                                    if (doc.Bookmarks.Exists(bookmarkName))
                                    {
                                        doc.Bookmarks.Item(bookmarkName).Delete();
                                    }
                                    doc.Bookmarks.Add(bookmarkName, fmtRng);
                                }
                                catch { }
                            }
                            catch
                            {
                                ApplyFormatting(hf.Range, options);
                            }
                        }
                        else
                        {
                            ApplyFormatting(hf.Range, options);
                        }

                        try { hf.Range.Fields.Update(); } catch { }
                    }
                }

                if (onProgress != null) onProgress(85, 100, "Atualizando campos e salvando documento...");

                doc.Repaginate();
                SaveToOutput(doc, workingPath, fullOutput);

                string pdfPath = null;
                if (exportPdfToo)
                {
                    if (onProgress != null) onProgress(92, 100, "Exportando PDF...");
                    pdfPath = Path.ChangeExtension(fullOutput, ".pdf");
                    doc.ExportAsFixedFormat(pdfPath, wdExportFormatPDF);
                }

                if (onProgress != null) onProgress(100, 100, "Concluído com sucesso!");

                return new ApplyResult
                {
                    Success = true,
                    OutputPath = fullOutput,
                    PdfPath = pdfPath,
                    NumberedPagesCount = numbered.Count,
                    TotalPages = actualPages,
                    Message = numbered.Count > 0
                        ? "Numeração aplicada em " + numbered.Count + " de " + actualPages + " página(s)."
                        : "Numeração removida com sucesso de todas as páginas."
                };
            }
            finally
            {
                CloseWordQuietly(doc, wordApp);
                DeleteWorkingCopy(workingPath, fullOutput);
            }
        }

        public static ApplyResult RemoveAllNumbering(
            string sourcePath,
            string outputPath,
            bool clearHeaders,
            bool clearFooters,
            Action<int, int, string> onProgress = null)
        {
            if (string.IsNullOrWhiteSpace(sourcePath) || !File.Exists(sourcePath))
            {
                throw new FileNotFoundException("Arquivo Word de origem não encontrado.", sourcePath);
            }

            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
            {
                throw new InvalidOperationException("Microsoft Word não está instalado neste computador.");
            }

            string fullSource = Path.GetFullPath(sourcePath);
            string fullOutput = Path.GetFullPath(outputPath);

            string workingPath = PrepareWorkingCopy(fullSource, fullOutput);

            dynamic wordApp = null;
            dynamic doc = null;

            try
            {
                if (onProgress != null) onProgress(10, 100, "Abrindo documento no Word...");

                wordApp = Activator.CreateInstance(wordType);
                wordApp.Visible = false;
                wordApp.DisplayAlerts = wdAlertsNone;
                wordApp.ScreenUpdating = false;

                doc = wordApp.Documents.Open(
                    FileName: workingPath,
                    ConfirmConversions: false,
                    ReadOnly: false,
                    AddToRecentFiles: false,
                    OpenAndRepair: false,
                    NoEncodingDialog: true);

                int sectionCount = Convert.ToInt32(doc.Sections.Count);
                int totalPages = Convert.ToInt32(doc.ComputeStatistics(wdStatisticPages, false));

                int[] allTypes = { wdHeaderFooterPrimary, wdHeaderFooterFirstPage, wdHeaderFooterEvenPages };

                for (int s = 1; s <= sectionCount; s++)
                {
                    dynamic sec = doc.Sections.Item(s);
                    foreach (int hfType in allTypes)
                    {
                        if (clearHeaders)
                        {
                            try
                            {
                                dynamic h = sec.Headers.Item(hfType);
                                if (s == 1 || !Convert.ToBoolean(h.LinkToPrevious))
                                {
                                    RemoveShapesAndFramesWithPageField(h);
                                    h.Range.Text = "";
                                }
                            }
                            catch { }
                        }

                        if (clearFooters)
                        {
                            try
                            {
                                dynamic f = sec.Footers.Item(hfType);
                                if (s == 1 || !Convert.ToBoolean(f.LinkToPrevious))
                                {
                                    RemoveShapesAndFramesWithPageField(f);
                                    f.Range.Text = "";
                                }
                            }
                            catch { }
                        }
                    }
                }

                SaveToOutput(doc, workingPath, fullOutput);
                if (onProgress != null) onProgress(100, 100, "Numeração removida com sucesso!");

                return new ApplyResult
                {
                    Success = true,
                    OutputPath = fullOutput,
                    NumberedPagesCount = 0,
                    TotalPages = totalPages,
                    Message = "Numeração removida com sucesso."
                };
            }
            finally
            {
                CloseWordQuietly(doc, wordApp);
                DeleteWorkingCopy(workingPath, fullOutput);
            }
        }

        public static string ExportToPdf(string sourcePath, string pdfPath)
        {
            if (string.IsNullOrWhiteSpace(sourcePath) || !File.Exists(sourcePath))
            {
                throw new FileNotFoundException("Arquivo Word de origem não encontrado.", sourcePath);
            }
            if (string.IsNullOrWhiteSpace(pdfPath))
            {
                throw new ArgumentException("Caminho de destino do PDF inválido.", "pdfPath");
            }
            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
            {
                throw new InvalidOperationException("Microsoft Word não está instalado neste computador.");
            }

            dynamic wordApp = null;
            dynamic doc = null;

            try
            {
                wordApp = Activator.CreateInstance(wordType);
                wordApp.Visible = false;
                wordApp.DisplayAlerts = wdAlertsNone;
                wordApp.ScreenUpdating = false;

                doc = wordApp.Documents.Open(
                    FileName: Path.GetFullPath(sourcePath),
                    ConfirmConversions: false,
                    ReadOnly: true,
                    AddToRecentFiles: false,
                    OpenAndRepair: false,
                    NoEncodingDialog: true);

                doc.Repaginate();
                string fullPdf = Path.GetFullPath(pdfPath);
                doc.ExportAsFixedFormat(fullPdf, wdExportFormatPDF);
                return fullPdf;
            }
            finally
            {
                CloseWordQuietly(doc, wordApp);
            }
        }

        /// <summary>
        /// Devolve o arquivo que o Word deve editar. Com o mesmo formato, é o próprio destino. Com formato
        /// diferente, é uma cópia temporária no formato de origem, convertida depois por SaveToOutput.
        /// </summary>
        private static string PrepareWorkingCopy(string fullSource, string fullOutput)
        {
            string outDir = Path.GetDirectoryName(fullOutput);
            if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
            {
                Directory.CreateDirectory(outDir);
            }

            if (string.Equals(fullSource, fullOutput, StringComparison.OrdinalIgnoreCase))
            {
                return fullOutput;
            }

            string sourceExt = Path.GetExtension(fullSource);
            string workingPath = string.Equals(sourceExt, Path.GetExtension(fullOutput), StringComparison.OrdinalIgnoreCase)
                ? fullOutput
                : Path.Combine(Path.GetTempPath(), "numword_work_" + Guid.NewGuid().ToString("N") + sourceExt);
            File.Copy(fullSource, workingPath, true);
            return workingPath;
        }

        private static void SaveToOutput(dynamic doc, string workingPath, string fullOutput)
        {
            if (string.Equals(workingPath, fullOutput, StringComparison.OrdinalIgnoreCase))
            {
                doc.Save();
                return;
            }

            string ext = Path.GetExtension(fullOutput).ToLowerInvariant();
            int format = ext == ".doc" ? wdFormatDocument97 : (ext == ".rtf" ? wdFormatRtf : wdFormatXmlDocument);
            doc.SaveAs2(FileName: fullOutput, FileFormat: format, AddToRecentFiles: false);
        }

        private static void DeleteWorkingCopy(string workingPath, string fullOutput)
        {
            if (string.Equals(workingPath, fullOutput, StringComparison.OrdinalIgnoreCase)) return;
            try { File.Delete(workingPath); } catch { }
        }

        private static bool IsSingleContiguousRange(List<PageNumberAssignment> numbered)
        {
            if (numbered.Count <= 1) return true;
            for (int i = 1; i < numbered.Count; i++)
            {
                if (numbered[i].PhysicalPage != numbered[i - 1].PhysicalPage + 1)
                {
                    return false;
                }
            }
            return true;
        }

        private static bool CanUseFastField(List<PageNumberAssignment> numbered, int actualPages)
        {
            int first = numbered[0].PhysicalPage;
            int last = numbered[numbered.Count - 1].PhysicalPage;
            // Fast field applies without nested IF when selection is ALL pages, suffix [K..N], or prefix [1..K]
            return (first == 1 && last == actualPages) || (last == actualPages) || (first == 1);
        }

        private static void InsertOptimizedRangeField(
            dynamic hf,
            dynamic insertRange,
            List<PageNumberAssignment> numbered,
            int actualPages,
            NumberingOptions options)
        {
            int first = numbered[0].PhysicalPage;
            int last = numbered[numbered.Count - 1].PhysicalPage;
            int delta = numbered[0].NumericValue - first;

            string prefix;
            string suffix;
            string formatSwitch;
            GetPrefixSuffixAndSwitch(options, actualPages, numbered.Count, out prefix, out suffix, out formatSwitch);

            bool allPages = (first == 1 && last == actualPages);
            if (allPages)
            {
                if (!string.IsNullOrEmpty(prefix))
                {
                    dynamic preRng = hf.Range.Duplicate;
                    preRng.Collapse(wdCollapseEnd);
                    preRng.InsertAfter(prefix);
                }

                dynamic valRng = hf.Range.Duplicate;
                valRng.Collapse(wdCollapseEnd);
                InsertPageValueField(valRng, delta, formatSwitch);

                if (!string.IsNullOrEmpty(suffix))
                {
                    dynamic sufRng = hf.Range.Duplicate;
                    sufRng.Collapse(wdCollapseEnd);
                    sufRng.InsertAfter(suffix);
                }
                return;
            }

            // Single boundary IF: either >= first (when last == actualPages) or <= last (when first == 1)
            string op = (last == actualPages) ? ">=" : "<=";
            int boundary = (last == actualPages) ? first : last;

            dynamic insRng = hf.Range.Duplicate;
            insRng.Collapse(wdCollapseEnd);
            dynamic outerField = insRng.Fields.Add(insRng, wdFieldEmpty, "", false);
            dynamic code = outerField.Code;
            code.Text = "IF ";
            code.Collapse(wdCollapseEnd);

            code.Fields.Add(code, wdFieldPage, "", false);

            dynamic endCode = outerField.Code;
            endCode.Collapse(wdCollapseEnd);
            endCode.InsertAfter(" " + op + " " + boundary + " \"" + NumberingCalculator.EscapeForWordIfLiteral(prefix));

            endCode = outerField.Code;
            endCode.Collapse(wdCollapseEnd);
            InsertPageValueField(endCode, delta, formatSwitch);

            endCode = outerField.Code;
            endCode.Collapse(wdCollapseEnd);
            endCode.InsertAfter(NumberingCalculator.EscapeForWordIfLiteral(suffix) + "\" \"\"");
        }

        private static void InsertPageValueField(dynamic rng, int delta, string formatSwitch)
        {
            if (delta == 0)
            {
                string pageSwitch = string.IsNullOrEmpty(formatSwitch) ? "" : " " + formatSwitch;
                rng.Fields.Add(rng, wdFieldPage, pageSwitch, false);
            }
            else
            {
                // { = { PAGE } + delta \* ... } or { = { PAGE } - abs(delta) \* ... }
                dynamic formulaField = rng.Fields.Add(rng, wdFieldEmpty, "", false);
                dynamic fCode = formulaField.Code;
                fCode.Text = "= ";
                fCode.Collapse(wdCollapseEnd);
                fCode.Fields.Add(fCode, wdFieldPage, "", false);

                dynamic fEnd = formulaField.Code;
                fEnd.Collapse(wdCollapseEnd);
                string opStr = delta > 0 ? (" + " + delta) : (" - " + Math.Abs(delta));
                string sw = string.IsNullOrEmpty(formatSwitch) ? "" : (" " + formatSwitch);
                fEnd.InsertAfter(opStr + sw);
            }
        }

        private static void InsertPerPageIfFields(dynamic hf, List<PageNumberAssignment> numbered)
        {
            foreach (var item in numbered)
            {
                dynamic ins = hf.Range.Duplicate;
                ins.Collapse(wdCollapseEnd);
                dynamic outerField = ins.Fields.Add(ins, wdFieldEmpty, "", false);

                dynamic code = outerField.Code;
                code.Text = "IF ";
                code.Collapse(wdCollapseEnd);
                code.Fields.Add(code, wdFieldPage, "", false);

                dynamic endCode = outerField.Code;
                endCode.Collapse(wdCollapseEnd);
                string escaped = NumberingCalculator.EscapeForWordIfLiteral(item.DisplayText);
                endCode.InsertAfter(" = " + item.PhysicalPage + " \"" + escaped + "\" \"\"");
            }
        }

        private static void GetPrefixSuffixAndSwitch(
            NumberingOptions options,
            int totalDocPages,
            int totalSelectedPages,
            out string prefix,
            out string suffix,
            out string formatSwitch)
        {
            prefix = string.Empty;
            suffix = string.Empty;
            formatSwitch = string.Empty;

            switch (options.FormatStyle)
            {
                case NumberFormatStyle.Arabic:
                    break;
                case NumberFormatStyle.PagePrefix:
                    prefix = "Página ";
                    break;
                case NumberFormatStyle.SlashTotalDoc:
                    suffix = " / " + totalDocPages;
                    break;
                case NumberFormatStyle.PageOfTotalDoc:
                    prefix = "Página ";
                    suffix = " de " + totalDocPages;
                    break;
                case NumberFormatStyle.PageOfTotalSelected:
                    prefix = "Página ";
                    suffix = " de " + totalSelectedPages;
                    break;
                case NumberFormatStyle.RomanUpper:
                    formatSwitch = "\\* ROMAN";
                    break;
                case NumberFormatStyle.RomanLower:
                    formatSwitch = "\\* roman";
                    break;
                case NumberFormatStyle.Custom:
                    prefix = options.CustomPrefix ?? string.Empty;
                    suffix = options.CustomSuffix ?? string.Empty;
                    break;
            }
        }

        private static void PrepareHeaderFooterRange(
            dynamic doc,
            dynamic hf,
            string bookmarkName,
            bool replaceExisting)
        {
            try
            {
                if (doc.Bookmarks.Exists(bookmarkName))
                {
                    dynamic bm = doc.Bookmarks.Item(bookmarkName);
                    bm.Range.Text = "";
                    try { bm.Delete(); } catch { }
                }
            }
            catch { }

            if (replaceExisting)
            {
                RemoveShapesAndFramesWithPageField(hf);
                try
                {
                    hf.Range.Text = "";
                }
                catch { }
            }
        }

        private static void RemoveShapesAndFramesWithPageField(dynamic hf)
        {
            try
            {
                int frameCount = Convert.ToInt32(hf.Range.Frames.Count);
                for (int i = frameCount; i >= 1; i--)
                {
                    try
                    {
                        dynamic fr = hf.Range.Frames.Item(i);
                        if (ContainsPageField(fr.Range))
                        {
                            fr.Range.Text = "";
                            fr.Delete();
                        }
                    }
                    catch { }
                }
            }
            catch { }

            try
            {
                int shapeCount = Convert.ToInt32(hf.Shapes.Count);
                for (int i = shapeCount; i >= 1; i--)
                {
                    try
                    {
                        dynamic sh = hf.Shapes.Item(i);
                        if (Convert.ToInt32(sh.TextFrame.HasText) != 0)
                        {
                            if (ContainsPageField(sh.TextFrame.TextRange))
                            {
                                sh.Delete();
                            }
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        private static bool ContainsPageField(dynamic range)
        {
            try
            {
                int fCount = Convert.ToInt32(range.Fields.Count);
                for (int i = 1; i <= fCount; i++)
                {
                    string codeText = (range.Fields.Item(i).Code.Text as string ?? string.Empty).ToUpperInvariant();
                    if (codeText.Contains("PAGE"))
                    {
                        return true;
                    }
                }
            }
            catch { }
            return false;
        }

        private static void ApplyFormatting(dynamic range, NumberingOptions options)
        {
            try
            {
                range.Font.Name = string.IsNullOrWhiteSpace(options.FontName) ? "Arial" : options.FontName;
                range.Font.Size = options.FontSize > 0 ? options.FontSize : 10f;
                range.Font.Bold = options.Bold ? 1 : 0;
                range.Font.Italic = options.Italic ? 1 : 0;

                int align = wdAlignParagraphRight;
                if (options.Alignment == HorizontalAlign.Left) align = wdAlignParagraphLeft;
                else if (options.Alignment == HorizontalAlign.Center) align = wdAlignParagraphCenter;

                range.ParagraphFormat.Alignment = align;
            }
            catch { }
        }

        private static void ExtractPreview(
            string rawText,
            out string heading,
            out string preview,
            out int wordCount,
            out int charCountWithSpaces,
            out int charCountNoSpaces)
        {
            if (string.IsNullOrEmpty(rawText))
            {
                heading = "(Página em branco ou somente imagens)";
                preview = "(Sem texto detectado nesta página)";
                wordCount = 0;
                charCountWithSpaces = 0;
                charCountNoSpaces = 0;
                return;
            }

            // Normalize Word paragraph marks, table cell markers, page breaks
            string normalized = rawText
                .Replace("\r\n", "\n")
                .Replace("\r", "\n")
                .Replace("\f", "\n")
                .Replace("\v", "\n")
                .Replace("\a", " ")
                .Replace("\t", " ");

            // Strip remaining non-printable control chars except \n
            var sbClean = new StringBuilder(normalized.Length);
            foreach (char c in normalized)
            {
                if (c == '\n' || !char.IsControl(c))
                {
                    sbClean.Append(c);
                }
            }

            string[] rawLines = sbClean.ToString().Split('\n');
            var cleanLines = new List<string>();
            foreach (string line in rawLines)
            {
                string trimmed = Regex.Replace(line.Trim(), @"\s+", " ");
                if (trimmed.Length > 0)
                {
                    cleanLines.Add(trimmed);
                }
            }

            if (cleanLines.Count == 0)
            {
                heading = "(Página em branco ou somente imagens)";
                preview = "(Sem texto detectado nesta página)";
                wordCount = 0;
                charCountWithSpaces = 0;
                charCountNoSpaces = 0;
                return;
            }

            string firstLine = cleanLines[0];
            heading = firstLine.Length > 72 ? firstLine.Substring(0, 69) + "..." : firstLine;

            string joined = string.Join(Environment.NewLine, cleanLines.ToArray());
            preview = joined.Length > 600 ? joined.Substring(0, 597) + "..." : joined;

            // Match Word-like tokenization for fallback (hyphenated words, decimals, dates count as 1 word)
            wordCount = Regex.Matches(joined, @"[\p{L}\p{N}]+(?:[-'’.,/:][\p{L}\p{N}]+)*").Count;
            string flat = string.Join(" ", cleanLines.ToArray());
            charCountWithSpaces = flat.Length;
            charCountNoSpaces = flat.Replace(" ", "").Length;
        }

        private static void CloseWordQuietly(dynamic doc, dynamic wordApp)
        {
            if (doc != null)
            {
                try { doc.Close(wdDoNotSaveChanges); } catch { }
                try { Marshal.FinalReleaseComObject(doc); } catch { }
            }
            if (wordApp != null)
            {
                try { wordApp.Quit(wdDoNotSaveChanges); } catch { }
                try { Marshal.FinalReleaseComObject(wordApp); } catch { }
            }
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }
}
