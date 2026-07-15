using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Threading;
using System.Windows.Media;

namespace PdfToWordConverter.Models
{
    public class AppSettings
    {
        public string TesseractDataPath  { get; set; } = @"C:\Program Files\Tesseract-OCR\tessdata";
        public string DefaultDocumentLanguage { get; set; } = "Auto Detect";
        public string DefaultOcrLanguage { get; set; } = "Auto Detect";
        public bool   AutoDetectLanguage { get; set; } = false;
        public bool   UseSmartDetection  { get; set; } = true;
        public bool   PreserveLayout     { get; set; } = false;
        public bool   UseHybridVisualLayer { get; set; } = false;
        public bool   UseLocalAiLayout   { get; set; } = false;
        public int    RenderDpi          { get; set; } = 300;
        public bool   ForceRtl           { get; set; } = true;
        public bool   PreservePageBreaks { get; set; } = true;
        public bool   StrictRtlValidation { get; set; } = false;
        public string DigitMode          { get; set; } = "Preserve digits";
        public string DefaultConversionProfile { get; set; } = "AutoDetect";
        public string DefaultConversionMode { get; set; } = "AutoSmart";
        public string ThemeMode          { get; set; } = "Light";
        public string LogFilePath        { get; set; } = "";
        public string LastOutputFolder   { get; set; } = "";
        public bool   EnableExperimentalTableReconstruction { get; set; } = false;
    }

    public enum ConversionMode
    {
        // Best editable mode for Dari/Pashto. Renders pages then OCRs with fas+pus+eng.
        DariPashtoOcrEditable,
        AutoSmart,
        TextOnly,
        PreserveLayout,
        OcrScannedPdf,
        HybridVisualEditableText,
        ImagesOnly,
        LocalAiPaddleOcrLayout
    }

    public enum ConversionProfileMode
    {
        AutoDetect,
        English,
        Dari,
        Persian,
        Pashto,
        Arabic
    }

    public enum ThemeMode
    {
        Light,
        Dark,
        System
    }

    public enum DigitMode
    {
        PreserveOriginal,
        English,
        Persian,
        ArabicIndic
    }

    public enum RtlLanguage
    {
        Auto,
        English,
        PersianDari,
        Pashto,
        MixedRtl,
        MixedEnglishRtl,
        Arabic
    }

    public class ConversionModeOption
    {
        public ConversionMode Mode        { get; set; }
        public string         Name        { get; set; }
        public string         Description { get; set; }
        public string         Badge       { get; set; }
        public override string ToString() => Name;
    }

    public class ConversionProfileOption
    {
        public ConversionProfileMode Mode { get; set; }
        public string Name { get; set; }
        public string Description { get; set; }
        public override string ToString() => Name;
    }

    public class DocumentLanguageOption : NotifyBase
    {
        public string Name { get; set; }

        private bool _isSelected;
        public bool IsSelected { get { return _isSelected; } set { Set(ref _isSelected, value); } }

        public override string ToString() => Name;
    }

    public class OcrPageResult
    {
        public int PageNumber { get; set; }
        public string Text { get; set; } = "";
        public float Confidence { get; set; }
        public string LanguageUsed { get; set; } = "";
        public bool IsRtl { get; set; }
        public IList<string> Warnings { get; set; } = new List<string>();
        public OcrPageLayout Layout { get; set; }
        public string OcrPreprocessingApplied { get; set; } = "";
        public string OcrPrimaryLanguage { get; set; } = "";
        public string OcrPageSegModeSelected { get; set; } = "";
        public int OcrEnglishLineFallbacks { get; set; }
        public int OcrRejectedLatinTokens { get; set; }
        public double OcrLayoutConfidence { get; set; }
        public bool OcrLayoutFallbackUsed { get; set; }
    }

    public class OcrPageLayout
    {
        public int PageNumber { get; set; }
        public double PageWidth { get; set; }
        public double PageHeight { get; set; }
        public IList<OcrLayoutLine> Lines { get; set; } = new List<OcrLayoutLine>();
        public bool HasLines => Lines != null && Lines.Count > 0;
    }

    public class OcrLayoutLine
    {
        public string Text { get; set; } = "";
        public double X { get; set; }
        public double Y { get; set; }
        public double Width { get; set; }
        public double Height { get; set; }
        public float Confidence { get; set; }
        public bool IsRtl { get; set; }
    }

    public class ConversionRequest
    {
        public string InputPdfPath { get; set; }
        public string OutputDocxPath { get; set; }
        public ConversionMode ConversionMode { get; set; }
        public string DocumentLanguage { get; set; }
        public bool SourceHasSelectableTextHint { get; set; }
        public int Dpi { get; set; } = 300;
        public bool PreservePageBreaks { get; set; } = true;
        public CancellationToken CancellationToken { get; set; }
    }

    public class PdfInspectionResult
    {
        public int PageCount { get; set; }
        public int PagesWithRealText { get; set; }
        public bool HasNativeText { get; set; }
        public bool IsLikelyScanned { get; set; }
        public bool HasMixedTextAndImages { get; set; }
        public bool HasImages { get; set; }
        public bool HasTablesLikely { get; set; }
        public bool IsRightToLeftLikely { get; set; }
        public string SummaryForUser { get; set; } = "";
    }

    public class ResolvedConversionPlan
    {
        public bool UseNativeText { get; set; }
        public bool UseOcr { get; set; }
        public string TesseractLanguage { get; set; } = "";
        public string PaddleLanguage { get; set; } = "";
        public bool IsRightToLeft { get; set; }
        public RtlLanguage RtlLanguage { get; set; } = RtlLanguage.Auto;
        public IList<string> Warnings { get; set; } = new List<string>();
        public string ExplanationForUser { get; set; } = "";
        public string ExportPath { get; set; } = "";
    }

    // ── INPC base so UI updates when Image/IsSelected change ──────────────
    public class NotifyBase : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler PropertyChanged;
        protected void Set<T>(ref T field, T val, [CallerMemberName] string n = null)
        {
            if (Equals(field, val)) return;
            field = val;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(n));
        }
    }

    public class PdfPageThumbnail : NotifyBase
    {
        public int    PageNumber  { get; set; }
        public string Label       => "Page " + PageNumber;

        private ImageSource _thumb;
        public  ImageSource Thumbnail { get { return _thumb; } set { Set(ref _thumb, value); } }

        private string _thumbnailStatus = "Waiting...";
        public string ThumbnailStatus { get { return _thumbnailStatus; } set { Set(ref _thumbnailStatus, value); } }

        private bool _sel;
        public  bool IsSelected   { get { return _sel; } set { Set(ref _sel, value); } }

        private bool _cur;
        public bool IsCurrentPage { get { return _cur; } set { Set(ref _cur, value); } }
    }

    public class PdfPreviewPage : NotifyBase
    {
        public int    PageNumber { get; set; }
        public string Label      => "Page " + PageNumber;

        private ImageSource _img;
        public  ImageSource Image { get { return _img; } set { Set(ref _img, value); } }

        private string _previewStatus = "Loading...";
        public string PreviewStatus { get { return _previewStatus; } set { Set(ref _previewStatus, value); } }
    }

    public class MergePdfItem : NotifyBase
    {
        public string FilePath  { get; set; }
        public string FileName  { get; set; }
        public int    PageCount { get; set; }

        private ImageSource _thumb;
        public  ImageSource Thumbnail  { get { return _thumb; } set { Set(ref _thumb, value); } }

        private bool _sel;
        public  bool IsSelected { get { return _sel; } set { Set(ref _sel, value); } }
    }

    public class ConversionResult
    {
        public string       ExtractedText           { get; set; } = "";
        public int          PageCount               { get; set; }
        public string       OcrLanguage             { get; set; } = "";
        public bool         IsRtl                   { get; set; }
        public string       SourceFilePath          { get; set; }
        public TimeSpan     Duration                { get; set; }
        public ConversionMode Mode                  { get; set; }
        public bool         SourceHasSelectableText { get; set; }
        public ResolvedConversionPlan Plan          { get; set; }
        public NativePdfLayoutResult NativeLayout   { get; set; }
        public bool UsedNativeLayoutPath            { get; set; }
        public bool UsedOcr                         { get; set; }
        public bool UsedDirectSelectableTextFallback { get; set; }
        public bool UsedNativePlainTextFallback     { get; set; }
        public bool UsedLegacyExportFallback        { get; set; }
        public PaddleOcrLayoutResult PaddleLayout   { get; set; }
        public IList<string> Warnings               { get; set; } = new List<string>();
        public IList<OcrPageResult> OcrPages        { get; set; } = new List<OcrPageResult>();
        public float AverageOcrConfidence           { get; set; }
        public int LowConfidencePageCount           { get; set; }
        public bool         HasText => !string.IsNullOrWhiteSpace(ExtractedText);
    }
}
