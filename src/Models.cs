using System;
using System.Collections.Generic;

namespace NumeradorWord
{
    public enum NumberingMode
    {
        RealPageNumber = 0,
        SequentialSelected = 1
    }

    public enum PageParity
    {
        All = 0,
        Even = 1,
        Odd = 2
    }

    public enum NumberFormatStyle
    {
        Arabic = 0,
        PagePrefix = 1,
        SlashTotalDoc = 2,
        PageOfTotalDoc = 3,
        PageOfTotalSelected = 4,
        RomanUpper = 5,
        RomanLower = 6,
        Custom = 7
    }

    public enum NumberPosition
    {
        Header = 0,
        Footer = 1
    }

    public enum HorizontalAlign
    {
        Left = 0,
        Center = 1,
        Right = 2
    }

    public class WordPageInfo
    {
        public int PageNumber { get; set; }
        public string HeadingPreview { get; set; }
        public string TextPreview { get; set; }
        public int WordCount { get; set; }
        public int CharCount { get; set; }
        public int CharCountNoSpaces { get; set; }
        public int SectionIndex { get; set; }
        public bool IsSelected { get; set; }
        public string CustomOverride { get; set; }
        /// <summary>Candidatos a título; null enquanto a detecção não foi executada.</summary>
        public List<TitleCandidate> Titles { get; set; }

        public WordPageInfo()
        {
            HeadingPreview = string.Empty;
            TextPreview = string.Empty;
            SectionIndex = 1;
            IsSelected = true;
            CustomOverride = string.Empty;
        }
    }

    public class WordDocumentInfo
    {
        public string FilePath { get; set; }
        public string FileName { get; set; }
        public int TotalPages { get; set; }
        public int SectionCount { get; set; }
        public bool UsedWordCom { get; set; }
        public string EngineNote { get; set; }
        public List<WordPageInfo> Pages { get; set; }

        public WordDocumentInfo()
        {
            FilePath = string.Empty;
            FileName = string.Empty;
            EngineNote = string.Empty;
            Pages = new List<WordPageInfo>();
        }
    }

    public class NumberingOptions
    {
        public NumberingMode Mode { get; set; }
        public int StartNumber { get; set; }
        public NumberFormatStyle FormatStyle { get; set; }
        public string CustomPrefix { get; set; }
        public string CustomSuffix { get; set; }
        public NumberPosition Position { get; set; }
        public HorizontalAlign Alignment { get; set; }
        public string FontName { get; set; }
        public float FontSize { get; set; }
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public bool ReplaceExistingInTarget { get; set; }
        public bool SaveAsNewFile { get; set; }
        public bool OpenAfterSave { get; set; }

        public NumberingOptions()
        {
            Mode = NumberingMode.RealPageNumber;
            StartNumber = 1;
            FormatStyle = NumberFormatStyle.Arabic;
            CustomPrefix = "Pág. ";
            CustomSuffix = string.Empty;
            Position = NumberPosition.Footer;
            Alignment = HorizontalAlign.Right;
            FontName = "Arial";
            FontSize = 10f;
            Bold = false;
            Italic = false;
            ReplaceExistingInTarget = true;
            SaveAsNewFile = true;
            OpenAfterSave = false;
        }
    }

    public class PageNumberAssignment
    {
        public int PhysicalPage { get; set; }
        public int NumericValue { get; set; }
        public string DisplayText { get; set; }
        public bool IsNumbered { get; set; }
    }

    public class ApplyResult
    {
        public bool Success { get; set; }
        public string OutputPath { get; set; }
        public string PdfPath { get; set; }
        public int NumberedPagesCount { get; set; }
        public int TotalPages { get; set; }
        public string Message { get; set; }
    }
}
