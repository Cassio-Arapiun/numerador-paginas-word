using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace NumeradorWord
{
    public static class OpenXmlFallbackService
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        public static WordDocumentInfo InspectDocx(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                throw new FileNotFoundException("Arquivo .docx não encontrado.", filePath);
            }

            if (!filePath.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
            {
                throw new NotSupportedException("O modo alternativo (sem Word instalado) suporta apenas arquivos .docx.");
            }

            int appPages = 0;
            var pageBuffers = new List<StringBuilder>();
            pageBuffers.Add(new StringBuilder());
            int sectionCount = 1;

            using (ZipArchive zip = ZipFile.OpenRead(filePath))
            {
                ZipArchiveEntry appEntry = zip.GetEntry("docProps/app.xml");
                if (appEntry != null)
                {
                    try
                    {
                        using (Stream s = appEntry.Open())
                        {
                            XDocument appXml = XDocument.Load(s);
                            foreach (XElement el in appXml.Descendants())
                            {
                                if (el.Name.LocalName == "Pages")
                                {
                                    int parsed;
                                    if (int.TryParse(el.Value, out parsed) && parsed > 0)
                                    {
                                        appPages = parsed;
                                    }
                                    break;
                                }
                            }
                        }
                    }
                    catch { }
                }

                ZipArchiveEntry docEntry = zip.GetEntry("word/document.xml");
                if (docEntry != null)
                {
                    using (Stream s = docEntry.Open())
                    {
                        XDocument docXml = XDocument.Load(s);
                        XElement body = docXml.Root != null ? docXml.Root.Element(W + "body") : null;
                        if (body != null)
                        {
                            bool justBrokeExplicit = false;
                            foreach (XElement node in body.Descendants())
                            {
                                if (node.Name == W + "lastRenderedPageBreak")
                                {
                                    if (!justBrokeExplicit)
                                    {
                                        pageBuffers.Add(new StringBuilder());
                                    }
                                    justBrokeExplicit = false;
                                }
                                else if (node.Name == W + "br")
                                {
                                    XAttribute typeAttr = node.Attribute(W + "type");
                                    if (typeAttr != null && string.Equals(typeAttr.Value, "page", StringComparison.OrdinalIgnoreCase))
                                    {
                                        pageBuffers.Add(new StringBuilder());
                                        justBrokeExplicit = true;
                                    }
                                }
                                else if (node.Name == W + "sectPr")
                                {
                                    if (node.Parent != null && node.Parent.Name == W + "pPr")
                                    {
                                        sectionCount++;
                                        pageBuffers.Add(new StringBuilder());
                                        justBrokeExplicit = true;
                                    }
                                }
                                else if (node.Name == W + "t")
                                {
                                    if (!string.IsNullOrEmpty(node.Value))
                                    {
                                        pageBuffers[pageBuffers.Count - 1].Append(node.Value);
                                        justBrokeExplicit = false;
                                    }
                                }
                                else if (node.Name == W + "p")
                                {
                                    if (pageBuffers[pageBuffers.Count - 1].Length > 0)
                                    {
                                        pageBuffers[pageBuffers.Count - 1].AppendLine();
                                    }
                                }
                            }
                        }
                    }
                }
            }

            int totalPages = Math.Max(appPages, pageBuffers.Count);
            if (totalPages < 1) totalPages = 1;

            while (pageBuffers.Count < totalPages)
            {
                pageBuffers.Add(new StringBuilder());
            }

            var info = new WordDocumentInfo
            {
                FilePath = Path.GetFullPath(filePath),
                FileName = Path.GetFileName(filePath),
                TotalPages = totalPages,
                SectionCount = sectionCount,
                UsedWordCom = false,
                EngineNote = "Leitura via OpenXML (Microsoft Word não disponível)"
            };

            for (int i = 0; i < totalPages; i++)
            {
                string raw = pageBuffers[i].ToString().Trim();
                string heading = "(Sem prévia de texto)";
                string preview = "(Sem texto detectado nesta página)";
                int wordCount = 0;
                int charCount = 0;
                int charCountNoSpaces = 0;

                if (!string.IsNullOrWhiteSpace(raw))
                {
                    string[] lines = raw.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                    var cleanLines = new List<string>();
                    foreach (string line in lines)
                    {
                        string t = Regex.Replace(line.Trim(), @"\s+", " ");
                        if (t.Length > 0) cleanLines.Add(t);
                    }
                    if (cleanLines.Count > 0)
                    {
                        heading = cleanLines[0].Length > 72 ? cleanLines[0].Substring(0, 69) + "..." : cleanLines[0];
                        string joined = string.Join(Environment.NewLine, cleanLines.ToArray());
                        preview = joined.Length > 600 ? joined.Substring(0, 597) + "..." : joined;
                        wordCount = Regex.Matches(joined, @"[\p{L}\p{N}]+(?:[-'’.,/:][\p{L}\p{N}]+)*").Count;
                        string flat = string.Join(" ", cleanLines.ToArray());
                        charCount = flat.Length;
                        charCountNoSpaces = flat.Replace(" ", "").Length;
                    }
                }

                info.Pages.Add(new WordPageInfo
                {
                    PageNumber = i + 1,
                    HeadingPreview = heading,
                    TextPreview = preview,
                    WordCount = wordCount,
                    CharCount = charCount,
                    CharCountNoSpaces = charCountNoSpaces,
                    SectionIndex = 1,
                    IsSelected = true
                });
            }

            return info;
        }
    }
}
