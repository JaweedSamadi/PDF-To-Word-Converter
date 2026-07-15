using Microsoft.Win32;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using PdfToWordConverter.Core.Exceptions;
using PdfToWordConverter.Helpers;
using PdfToWordConverter.Models;
using PdfToWordConverter.Services;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace PdfToWordConverter.ViewModels
{
    public class MainViewModel : ViewModelBase
    {
        private readonly PdfService _pdf = new PdfService();
        private readonly ExportService _export = new ExportService();
        private NativePdfLayoutExtractionService _nativeLayout = new NativePdfLayoutExtractionService();
        private DocxLayoutWriter _docxLayoutWriter = new DocxLayoutWriter();
        private readonly PdfToolkitService _toolkit = new PdfToolkitService();
        private readonly PaddleOcrLayoutService _paddle = new PaddleOcrLayoutService();
        private readonly Dictionary<int, ImageSource> _readerCache = new Dictionary<int, ImageSource>();
        private readonly Dictionary<int, ImageSource> _thumbCache = new Dictionary<int, ImageSource>();
        private readonly SemaphoreSlim _renderGate = new SemaphoreSlim(1, 1);
        private const int MaxRenderedPageCache = 32;
        private const int MaxThumbnailCache = 32;
        private const int InitialThumbnailRenderBatchSize = 8;
        private const int InitialPreviewPageCount = 40;
        private const int PreviewWindowRadius = 20;
        private const int MaxPreviewPageModels = 100000; // Page models are placeholders; do not remove them.

        private OcrService _ocr;
        private readonly PdfInspectionService _inspection = new PdfInspectionService();
        private readonly ConversionPlanResolver _planResolver = new ConversionPlanResolver();
        private readonly NativeRtlTextRepairService _nativeRtlRepair = new NativeRtlTextRepairService();
        private readonly NativeTextQualityValidator _nativeTextQuality = new NativeTextQualityValidator();
        private AppSettings _settings;
        private CancellationTokenSource _cts;
        private CancellationTokenSource _previewCts;
        private CancellationTokenSource _renderWindowCts;
        private ConversionResult _lastResult;
        private IList<OcrPageResult> _lastOcrPages = new List<OcrPageResult>();
        private string _lastGeneratedWordDocxPath;
        private string _lastGeneratedWordDocxSignature;
        private int _requestedRenderCenter;
        private bool _renderWindowLoopRunning;
        private bool _suppressPageRenderRequests;

        public event Action<int> ScrollToPageRequested;
        public event Action<int, string> ReaderPageNavigationRequested;

        private string _filePath = "";
        public string SelectedFilePath
        {
            get { return _filePath; }
            set
            {
                if (SetProperty(ref _filePath, value))
                {
                    OnPropertyChanged("FileName");
                    OnPropertyChanged("HasFile");
                    OnPropertyChanged("FileSize");
                    OnPropertyChanged("IsDpiVisible");
                    OnPropertyChanged("DpiVisibility");
                    CommandManager.InvalidateRequerySuggested();
                }
            }
        }

        public string FileName { get { return string.IsNullOrEmpty(SelectedFilePath) ? "No PDF selected" : Path.GetFileName(SelectedFilePath); } }
        public bool HasFile { get { return !string.IsNullOrEmpty(SelectedFilePath) && File.Exists(SelectedFilePath); } }
        public string FileSize
        {
            get
            {
                if (!HasFile) return "";
                var fi = new FileInfo(SelectedFilePath);
                return fi.Length < 1048576
                    ? (fi.Length / 1024.0).ToString("F1") + " KB"
                    : (fi.Length / 1048576.0).ToString("F2") + " MB";
            }
        }

        private int _selectedReaderPageNumber = 1;
        public int SelectedReaderPageNumber
        {
            get { return _selectedReaderPageNumber; }
            private set
            {
                if (SetProperty(ref _selectedReaderPageNumber, value))
                {
                    OnPropertyChanged("CurrentPage");
                    OnPropertyChanged("PageInfo");
                    if (!_suppressPageRenderRequests && HasFile && TotalPages > 0)
                    {
                        EnsurePreviewWindowAround(value);
                        _ = RenderPageWindowAsync(value);
                    }
                }
            }
        }

        public int CurrentPage
        {
            get { return SelectedReaderPageNumber; }
            set { NavigateReaderToPage(value); }
        }

        private int _totPages;
        public int TotalPages { get { return _totPages; } set { if (SetProperty(ref _totPages, value)) OnPropertyChanged("PageInfo"); } }

        public string PageInfo { get { return TotalPages > 0 ? "Page " + SelectedReaderPageNumber + " / " + TotalPages : "No preview"; } }

        private string _lastReaderNavigationUri = "";
        public string LastReaderNavigationUri { get { return _lastReaderNavigationUri; } private set { SetProperty(ref _lastReaderNavigationUri, value); } }

        private double _zoom = 1.0;
        public double Zoom { get { return _zoom; } set { if (SetProperty(ref _zoom, value)) OnPropertyChanged("ZoomText"); } }
        public string ZoomText { get { return ((int)(Zoom * 100)) + "%"; } }

        private string _status = "Open a PDF to begin.";
        public string StatusMessage { get { return _status; } set { SetProperty(ref _status, value); } }

        private bool _statusErr;
        public bool IsStatusError { get { return _statusErr; } set { SetProperty(ref _statusErr, value); } }

        private double _progress;
        public double Progress { get { return _progress; } set { SetProperty(ref _progress, value); } }

        private bool _busy;
        public bool IsBusy { get { return _busy; } set { if (SetProperty(ref _busy, value)) CommandManager.InvalidateRequerySuggested(); } }

        private string _extracted = "";
        public string ExtractedText { get { return _extracted; } set { SetProperty(ref _extracted, value); } }

        private bool _hasResult;
        public bool HasResult { get { return _hasResult; } set { if (SetProperty(ref _hasResult, value)) CommandManager.InvalidateRequerySuggested(); } }

        private bool _isRtl;
        public bool IsRtl { get { return _isRtl; } set { SetProperty(ref _isRtl, value); } }

        private string _resolvedPlanSummary = "No plan resolved yet.";
        public string ResolvedPlanSummary { get { return _resolvedPlanSummary; } private set { SetProperty(ref _resolvedPlanSummary, value); } }
        public ResolvedConversionPlan LastResolvedPlan { get; private set; }
        public bool LastConversionUsedNativeLayoutPath { get; private set; }
        public bool LastConversionUsedOcr { get; private set; }
        public bool LastWordExportUsedLegacyFallback { get; private set; }
        public bool LastConversionUsedDirectSelectableTextFallback { get; private set; }
        public bool LastConversionUsedNativePlainTextFallback { get; private set; }
        public string LastConversionExportPath { get; private set; } = "";
        public string LastConversionRoutingLog { get; private set; } = "";

        private bool _sourceHasSelectableTextHint;
        public bool SourceHasSelectableTextHint
        {
            get { return _sourceHasSelectableTextHint; }
            set
            {
                if (SetProperty(ref _sourceHasSelectableTextHint, value))
                {
                    OnPropertyChanged("IsDpiVisible");
                    OnPropertyChanged("DpiVisibility");
                }
            }
        }

        public bool IsDpiVisible { get { return ShouldShowDpiControls(); } }
        public Visibility DpiVisibility { get { return ShouldShowDpiControls() ? Visibility.Visible : Visibility.Collapsed; } }

        private string _pdfInfo = "No file loaded";
        public string PdfInfo { get { return _pdfInfo; } set { SetProperty(ref _pdfInfo, value); } }

        private string _selectedDocumentLanguage = OcrLanguageMapper.AutoDetect;
        public string SelectedDocumentLanguage
        {
            get { return _selectedDocumentLanguage; }
            set
            {
                string normalized = NormalizeVisibleDocumentLanguage(value);
                if (SetProperty(ref _selectedDocumentLanguage, normalized))
                {
                    UpdateDocumentLanguageSelection();
                    OnPropertyChanged("SelectedLanguage");
                    SaveSettings();
                }
            }
        }

        public string SelectedLanguage
        {
            get { return SelectedDocumentLanguage; }
            set { SelectedDocumentLanguage = value; }
        }

        public ObservableCollection<string> Languages { get; } = new ObservableCollection<string>
        {
            OcrLanguageMapper.AutoDetect,
            OcrLanguageMapper.English,
            OcrLanguageMapper.PersianDari,
            OcrLanguageMapper.Pashto,
            OcrLanguageMapper.PersianDariPashtoEnglish
        };

        public ObservableCollection<DocumentLanguageOption> DocumentLanguages { get; } = new ObservableCollection<DocumentLanguageOption>
        {
            new DocumentLanguageOption { Name = OcrLanguageMapper.AutoDetect },
            new DocumentLanguageOption { Name = OcrLanguageMapper.English },
            new DocumentLanguageOption { Name = OcrLanguageMapper.PersianDari },
            new DocumentLanguageOption { Name = OcrLanguageMapper.Pashto },
            new DocumentLanguageOption { Name = OcrLanguageMapper.PersianDariPashtoEnglish }
        };

        public ObservableCollection<int> DpiOptions { get; } = new ObservableCollection<int> { 200, 300, 400 };
        private int _selectedDpi = 300;
        public int SelectedDpi { get { return _selectedDpi; } set { if (SetProperty(ref _selectedDpi, value < 200 ? 300 : value)) SaveSettings(); } }

        public ObservableCollection<string> DigitModes { get; } = new ObservableCollection<string>
        {
            "Preserve digits",
            "Convert to English digits",
            "Convert to Persian digits",
            "Convert to Arabic-Indic digits"
        };
        private string _selectedDigitMode = "Preserve digits";
        public string SelectedDigitMode { get { return _selectedDigitMode; } set { if (SetProperty(ref _selectedDigitMode, value)) SaveSettings(); } }

        public ObservableCollection<string> ThemeModes { get; } = new ObservableCollection<string> { "Light", "Dark", "System" };
        private string _selectedThemeMode = "Light";
        public string SelectedThemeMode
        {
            get { return _selectedThemeMode; }
            set
            {
                if (SetProperty(ref _selectedThemeMode, value))
                {
                    ApplySelectedTheme();
                    SaveSettings();
                }
            }
        }

        private bool _forceRtl = true;
        public bool ForceRtl { get { return _forceRtl; } set { if (SetProperty(ref _forceRtl, value)) SaveSettings(); } }

        private bool _preservePageBreaks = true;
        public bool PreservePageBreaks { get { return _preservePageBreaks; } set { if (SetProperty(ref _preservePageBreaks, value)) SaveSettings(); } }

        private bool _strictRtlValidation;
        public bool StrictRtlValidation { get { return _strictRtlValidation; } set { if (SetProperty(ref _strictRtlValidation, value)) SaveSettings(); } }

        private bool _enableExperimentalTableReconstruction;
        public bool EnableExperimentalTableReconstruction { get { return _enableExperimentalTableReconstruction; } set { if (SetProperty(ref _enableExperimentalTableReconstruction, value)) SaveSettings(); } }

        private string _conversionLog = "";
        public string ConversionLog { get { return _conversionLog; } set { SetProperty(ref _conversionLog, value); } }

        private string _ocrConfidenceText = "OCR confidence: not run";
        public string OcrConfidenceText { get { return _ocrConfidenceText; } set { SetProperty(ref _ocrConfidenceText, value); } }

        private int _lowConfidencePageCount;
        public int LowConfidencePageCount { get { return _lowConfidencePageCount; } set { SetProperty(ref _lowConfidencePageCount, value); } }

        private bool _autoDetect = true;
        public bool AutoDetect { get { return _autoDetect; } set { if (SetProperty(ref _autoDetect, value)) SaveSettings(); } }

        private bool _smartDetect = true;
        public bool SmartDetect { get { return _smartDetect; } set { if (SetProperty(ref _smartDetect, value)) SaveSettings(); } }

        public ObservableCollection<ConversionProfileOption> ConversionProfiles { get; }

        private ConversionProfileOption _selProfile;
        public ConversionProfileOption SelectedConversionProfile
        {
            get { return _selProfile; }
            set
            {
                if (SetProperty(ref _selProfile, value ?? BuildAutoProfile()))
                {
                    SaveSettings();
                    CommandManager.InvalidateRequerySuggested();
                }
            }
        }

        public ObservableCollection<ConversionModeOption> ConversionModes { get; }

        private ConversionModeOption _selMode;
        public ConversionModeOption SelectedMode
        {
            get { return _selMode; }
            set
            {
                if (SetProperty(ref _selMode, value))
                {
                    SaveSettings();
                    OnPropertyChanged("IsDpiVisible");
                    OnPropertyChanged("DpiVisibility");
                    CommandManager.InvalidateRequerySuggested();
                }
            }
        }

        private string _outFolder = "";
        public string OutputFolder { get { return _outFolder; } set { if (SetProperty(ref _outFolder, value)) SaveSettings(); } }

        private string _tessPath;
        public string TessPath { get { return _tessPath; } set { if (SetProperty(ref _tessPath, value)) { _ocr = new OcrService(value); SaveSettings(); } } }

        private string _pageRange = "1-1";
        public string PageRange { get { return _pageRange; } set { SetProperty(ref _pageRange, value); } }

        private int _splitN = 1;
        public int SplitEveryN { get { return _splitN; } set { SetProperty(ref _splitN, Math.Max(1, value)); } }

        public ObservableCollection<PdfPageThumbnail> PageThumbs { get; } = new ObservableCollection<PdfPageThumbnail>();
        public ObservableCollection<PdfPreviewPage> ReaderPages { get; } = new ObservableCollection<PdfPreviewPage>();
        public ObservableCollection<MergePdfItem> MergeFiles { get; } = new ObservableCollection<MergePdfItem>();

        public Func<string, string, string> SavePathProvider { get; set; }
        public bool SuppressCompletionPrompt { get; set; }
        public bool SuppressErrorDialogs { get; set; }
        public bool AllowLegacyFallback { get; set; }
        public NativePdfLayoutExtractionService NativeLayoutService { get { return _nativeLayout; } set { _nativeLayout = value ?? new NativePdfLayoutExtractionService(); } }
        public DocxLayoutWriter DocxLayoutWriterService { get { return _docxLayoutWriter; } set { _docxLayoutWriter = value ?? new DocxLayoutWriter(); } }

        private MergePdfItem _selMerge;
        public MergePdfItem SelectedMerge { get { return _selMerge; } set { SetProperty(ref _selMerge, value); } }

        public ICommand BrowseFileCommand { get; }
        public ICommand SelectDocumentLanguageCommand { get; }
        public ICommand DropFileCommand { get; }
        public ICommand PreviewCommand { get; }
        public ICommand PrevPageCommand { get; }
        public ICommand NextPageCommand { get; }
        public ICommand ZoomInCommand { get; }
        public ICommand ZoomOutCommand { get; }
        public ICommand FitPageCommand { get; }
        public ICommand SelectPageCommand { get; }
        public ICommand ConvertCommand { get; }
        public ICommand SaveWordCommand { get; }
        public ICommand SavePdfCommand { get; }
        public ICommand SavePdfCopyCommand { get; }
        public ICommand CancelCommand { get; }
        public ICommand BrowseOutputCommand { get; }
        public ICommand OpenOutputCommand { get; }
        public ICommand SplitRangeCommand { get; }
        public ICommand ExtractSelectedPagesCommand { get; }
        public ICommand SplitEveryCommand { get; }
        public ICommand SelectAllPagesCommand { get; }
        public ICommand ClearPagesCommand { get; }
        public ICommand InvertPagesCommand { get; }
        public ICommand AddMergeCommand { get; }
        public ICommand SelectMergeCommand { get; }
        public ICommand RemoveMergeCommand { get; }
        public ICommand MoveUpMergeCommand { get; }
        public ICommand MoveDownMergeCommand { get; }
        public ICommand MergeCommand { get; }

        public MainViewModel()
        {
            _settings = AppSettingsManager.Load();
            _tessPath = _settings.TesseractDataPath;
            _ocr = new OcrService(_tessPath);
            string persistedDocumentLanguage = string.IsNullOrWhiteSpace(_settings.DefaultDocumentLanguage)
                ? _settings.DefaultOcrLanguage
                : _settings.DefaultDocumentLanguage;
            _selectedDocumentLanguage = string.IsNullOrWhiteSpace(persistedDocumentLanguage)
                ? OcrLanguageMapper.AutoDetect
                : NormalizeVisibleDocumentLanguage(persistedDocumentLanguage);
            _autoDetect = _settings.AutoDetectLanguage;
            _smartDetect = _settings.UseSmartDetection;
            _outFolder = _settings.LastOutputFolder;
            _selectedDpi = DpiOptions.Contains(_settings.RenderDpi) ? _settings.RenderDpi : 300;
            _forceRtl = _settings.ForceRtl;
            _preservePageBreaks = _settings.PreservePageBreaks;
            _strictRtlValidation = _settings.StrictRtlValidation;
            _enableExperimentalTableReconstruction = _settings.EnableExperimentalTableReconstruction;
            _selectedDigitMode = string.IsNullOrWhiteSpace(_settings.DigitMode) ? "Preserve digits" : _settings.DigitMode;
            _selectedThemeMode = string.IsNullOrWhiteSpace(_settings.ThemeMode) ? "Light" : _settings.ThemeMode;

            ConversionProfiles = new ObservableCollection<ConversionProfileOption>
            {
                BuildAutoProfile(),
                new ConversionProfileOption { Mode = ConversionProfileMode.English, Name = OcrLanguageMapper.English, Description = "Use English text extraction or English OCR." },
                new ConversionProfileOption { Mode = ConversionProfileMode.Dari, Name = OcrLanguageMapper.PersianDari, Description = "Use Persian/Dari OCR and RTL Word output." },
                new ConversionProfileOption { Mode = ConversionProfileMode.Persian, Name = OcrLanguageMapper.PersianDari, Description = "Use Persian/Dari OCR and RTL Word output." },
                new ConversionProfileOption { Mode = ConversionProfileMode.Pashto, Name = OcrLanguageMapper.Pashto, Description = "Use Pashto OCR with Persian/Dari fallback and RTL Word output." },
                new ConversionProfileOption { Mode = ConversionProfileMode.Arabic, Name = OcrLanguageMapper.Arabic, Description = "Use Arabic OCR and RTL Word output when ara.traineddata is installed." }
            };
            _selProfile = BuildAutoProfile();

            ConversionModes = new ObservableCollection<ConversionModeOption>
            {
                new ConversionModeOption { Mode = ConversionMode.AutoSmart, Name = "Auto Recommended", Badge = "Recommended", Description = "Use native text for searchable PDFs and OCR only for scanned PDFs." },
                new ConversionModeOption { Mode = ConversionMode.PreserveLayout, Name = "Editable Word - No OCR", Badge = "Searchable PDFs", Description = "Extract selectable PDF text only. OCR is disabled." },
                new ConversionModeOption { Mode = ConversionMode.OcrScannedPdf, Name = "OCR Scanned PDF", Badge = "Scanned PDFs", Description = "Run OCR page by page and export readable editable text." }
            };
            _selMode = FindMode(_settings.DefaultConversionMode) ?? ConversionModes[0];
            UpdateDocumentLanguageSelection();

            BrowseFileCommand = new RelayCommand(_ => BrowseFile(), _ => !IsBusy);
            SelectDocumentLanguageCommand = new RelayCommand(p => SelectedDocumentLanguage = Convert.ToString(p));
            DropFileCommand = new RelayCommand(p => { var s = p as string; if (!string.IsNullOrWhiteSpace(s)) LoadFile(s); });
            PreviewCommand = new RelayCommand(async _ => await LoadReaderAsync(), _ => HasFile && !IsBusy);
            PrevPageCommand = new RelayCommand(_ => NavigateReaderToPage(SelectedReaderPageNumber - 1), _ => HasFile && SelectedReaderPageNumber > 1);
            NextPageCommand = new RelayCommand(_ => NavigateReaderToPage(SelectedReaderPageNumber + 1), _ => HasFile && SelectedReaderPageNumber < TotalPages);
            ZoomInCommand = new RelayCommand(_ => Zoom = Math.Min(3.0, Zoom + 0.15), _ => ReaderPages.Count > 0);
            ZoomOutCommand = new RelayCommand(_ => Zoom = Math.Max(0.2, Zoom - 0.15), _ => ReaderPages.Count > 0);
            FitPageCommand = new RelayCommand(p => FitWidth(p));
            SelectPageCommand = new RelayCommand(p => { int pg; if (TryInt(p, out pg)) NavigateReaderToPage(pg); }, _ => HasFile);
            ConvertCommand = new RelayCommand(async _ => await ConvertAsync(), _ => HasFile && !IsBusy);
            SaveWordCommand = new RelayCommand(async _ => await SaveWordAsync(), _ => HasFile && !IsBusy);
            SavePdfCommand = new RelayCommand(async _ => await SavePdfCopyAsync(), _ => HasFile && !IsBusy);
            SavePdfCopyCommand = SavePdfCommand;
            CancelCommand = new RelayCommand(_ => CancelActiveWork());
            BrowseOutputCommand = new RelayCommand(_ => BrowseOutput());
            OpenOutputCommand = new RelayCommand(_ => OpenOutput(), _ => !string.IsNullOrEmpty(OutputFolder) && Directory.Exists(OutputFolder));
            SplitRangeCommand = new RelayCommand(async _ => await SplitRangeAsync(), _ => HasFile && !IsBusy);
            ExtractSelectedPagesCommand = new RelayCommand(async _ => await ExtractSelectedPagesAsync(), _ => HasFile && !IsBusy);
            SplitEveryCommand = new RelayCommand(async _ => await SplitEveryAsync(), _ => HasFile && !IsBusy);
            SelectAllPagesCommand = new RelayCommand(_ => SetAllPageSelections(true), _ => PageThumbs.Count > 0);
            ClearPagesCommand = new RelayCommand(_ => SetAllPageSelections(false), _ => PageThumbs.Count > 0);
            InvertPagesCommand = new RelayCommand(_ => InvertPageSelections(), _ => PageThumbs.Count > 0);
            AddMergeCommand = new RelayCommand(async _ => await AddMergeFilesAsync());
            SelectMergeCommand = new RelayCommand(p => SelectMerge(p));
            RemoveMergeCommand = new RelayCommand(p => RemoveMerge(p), _ => MergeFiles.Count > 0);
            MoveUpMergeCommand = new RelayCommand(_ => MoveMerge(-1), _ => SelectedMerge != null);
            MoveDownMergeCommand = new RelayCommand(_ => MoveMerge(1), _ => SelectedMerge != null);
            MergeCommand = new RelayCommand(async _ => await MergeAsync(), _ => MergeFiles.Count >= 2 && !IsBusy);
        }

        public async void LoadFile(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) return;
            if (!_pdf.ValidatePdf(path)) { Stat("Invalid PDF file.", true); return; }

            CancelActiveWork();
            _previewCts?.Cancel();
            _renderWindowCts?.Cancel();
            _previewCts = new CancellationTokenSource();
            var token = _previewCts.Token;
            _readerCache.Clear();
            _thumbCache.Clear();
            ReaderPages.Clear();
            ClearPageThumbs();
            ExtractedText = "";
            HasResult = false;
            _lastResult = null;
            LastResolvedPlan = null;
            LastConversionExportPath = "";
            LastConversionUsedDirectSelectableTextFallback = false;
            LastConversionUsedNativePlainTextFallback = false;
            SourceHasSelectableTextHint = false;
            Progress = 0;
            Zoom = 1.0;
            SelectedFilePath = path;
            if (string.IsNullOrEmpty(OutputFolder)) OutputFolder = Path.GetDirectoryName(path);

            IsBusy = true;
            PdfInfo = "Loading PDF...";
            Stat("Opening PDF...", false);
            _suppressPageRenderRequests = true;
            try
            {
                var info = await Task.Run(() =>
                {
                    token.ThrowIfCancellationRequested();
                    int pages = _pdf.GetPageCount(path);
                    token.ThrowIfCancellationRequested();
                    bool hasText = _pdf.HasSelectableText(path);
                    return Tuple.Create(pages, hasText);
                }, token);

                if (!string.Equals(path, SelectedFilePath, StringComparison.OrdinalIgnoreCase)) return;
                TotalPages = info.Item1;
                PageRange = TotalPages > 0 ? "1-" + TotalPages : "1-1";
                SourceHasSelectableTextHint = info.Item2;
                PdfInfo = TotalPages + " page(s) - " + (info.Item2 ? "selectable text found" : "image-based PDF detected");
                Stat("Ready - " + PdfInfo, false);

                EnsureReaderPlaceholders();
                NavigateReaderToPage(1);
            }
            catch (OperationCanceledException)
            {
                Stat("Loading cancelled.", false);
            }
            catch (Exception ex)
            {
                ShowFriendlyError("Open PDF", ex, "Open failed");
            }
            finally
            {
                _suppressPageRenderRequests = false;
                IsBusy = false;
                Progress = 0;
                if (!token.IsCancellationRequested && HasFile)
                {
                    _ = RenderPageWindowAsync(1);
                    _ = LoadThumbsAsync(path, token);
                }
            }
        }

        private void BrowseFile()
        {
            var dlg = new OpenFileDialog { Title = "Open PDF", Filter = "PDF files (*.pdf)|*.pdf" };
            if (dlg.ShowDialog() == true) LoadFile(dlg.FileName);
        }

        private async Task LoadReaderAsync()
        {
            if (!HasFile) return;
            IsBusy = true;
            Progress = 0;
            _previewCts?.Cancel();
            _previewCts = new CancellationTokenSource();
            var token = _previewCts.Token;
            try
            {
                if (TotalPages <= 0)
                    TotalPages = await Task.Run(() => _pdf.GetPageCount(SelectedFilePath), token);
                EnsureReaderPlaceholders();
                await EnsureRendered(CurrentPage > 0 ? CurrentPage : 1, token);
                NavigateReaderToPage(1);
                _ = RenderPageWindowAsync(1);
                Stat("Reader loaded.", false);
            }
            catch (OperationCanceledException) { Stat("Loading cancelled.", false); }
            catch (Exception ex) { Stat("Preview failed: " + ex.Message, true); }
            finally { IsBusy = false; }
        }

        private async Task LoadFirstPageAsync(string path)
        {
            try
            {
                EnsureReaderPlaceholders();
                await EnsureRendered(1, _previewCts == null ? CancellationToken.None : _previewCts.Token);
                NavigateReaderToPage(1);
                Stat("Preview ready.", false);
                _ = RenderPageWindowAsync(1);
            }
            catch (Exception ex) { Stat("Preview failed: " + ex.Message, true); }
        }

        private async Task RenderPageWindowAsync(int centerPage)
        {
            _requestedRenderCenter = Math.Max(1, centerPage);
            if (_renderWindowLoopRunning) return;

            _renderWindowLoopRunning = true;
            try
            {
                while (HasFile && TotalPages > 0)
                {
                    int center = _requestedRenderCenter;
                    _renderWindowCts?.Cancel();
                    _renderWindowCts = new CancellationTokenSource();
                    var token = _renderWindowCts.Token;
                    string path = SelectedFilePath;

                    try
                    {
                        int start = Math.Max(1, center - 1);
                        int end = Math.Min(TotalPages, center + 1);
                        foreach (int page in Enumerable.Range(start, Math.Max(0, end - start + 1)).OrderBy(p => Math.Abs(p - center)))
                        {
                            token.ThrowIfCancellationRequested();
                            if (!string.Equals(path, SelectedFilePath, StringComparison.OrdinalIgnoreCase)) return;
                            await EnsureRendered(page, token);
                        }
                    }
                    catch (OperationCanceledException) { }

                    if (_requestedRenderCenter == center)
                        break;
                }
            }
            catch (Exception ex) { LoggingService.Warning("Page cache warning: " + ex.Message); }
            finally { _renderWindowLoopRunning = false; }
        }

        private async Task LoadThumbsAsync(string path, CancellationToken token)
        {
            try
            {
                await Task.Delay(250, token);
                int total = TotalPages > 0 ? TotalPages : _pdf.GetPageCount(path);
                EnsureThumbnailPlaceholders(total);

                for (int page = 1; page <= total; page++)
                {
                    token.ThrowIfCancellationRequested();
                    if (!string.Equals(path, SelectedFilePath, StringComparison.OrdinalIgnoreCase)) return;

                    ImageSource img;
                    if (!_thumbCache.TryGetValue(page, out img))
                    {
                        StatusMessage = "Loading thumbnail " + page + " of " + total + "...";
                        img = await RenderPageImageSourceWithGateAsync(path, page, 60, token);
                        _thumbCache[page] = img;
                        TrimCache(_thumbCache, MaxThumbnailCache);
                    }

                    var existing = PageThumbs.FirstOrDefault(x => x.PageNumber == page);
                    if (existing == null)
                    {
                        existing = new PdfPageThumbnail { PageNumber = page };
                        AddPageThumb(existing);
                    }
                    existing.Thumbnail = img;
                    existing.ThumbnailStatus = "";

                    Progress = page * 100.0 / Math.Max(1, total);
                    if (page % InitialThumbnailRenderBatchSize == 0)
                        await Task.Delay(1, token);
                }
                Progress = 0;
                StatusMessage = "All " + total + " pages are ready.";
            }
            catch (OperationCanceledException) { }
            catch (Exception ex) { LoggingService.Warning("Thumbnail load warning: " + ex.Message); }
        }

        private void EnsureThumbnailPlaceholders(int total)
        {
            if (total <= 0) return;
            if (PageThumbs.Count == total && PageThumbs.Select(x => x.PageNumber).SequenceEqual(Enumerable.Range(1, total))) return;
            ClearPageThumbs();
            for (int i = 1; i <= total; i++)
                AddPageThumb(new PdfPageThumbnail { PageNumber = i, ThumbnailStatus = "Waiting..." });
        }

        private void EnsureReaderPlaceholders()
        {
            int total = TotalPages;
            if (total <= 0 && HasFile)
                total = _pdf.GetPageCount(SelectedFilePath);
            if (total <= 0) return;
            if (ReaderPages.Count == total && ReaderPages.Select(x => x.PageNumber).SequenceEqual(Enumerable.Range(1, total))) return;
            ReaderPages.Clear();
            for (int i = 1; i <= total; i++)
                ReaderPages.Add(new PdfPreviewPage { PageNumber = i, PreviewStatus = "Loading..." });
        }

        private void EnsurePreviewWindowAround(int centerPage)
        {
            if (TotalPages <= 0) return;
            EnsureReaderPlaceholders();
            int start = Math.Max(1, centerPage - PreviewWindowRadius);
            int end = Math.Min(TotalPages, centerPage + PreviewWindowRadius);
            for (int page = start; page <= end; page++)
                EnsurePageModel(page);
            // Never remove ReaderPages items. They are lightweight placeholders used by Reader and Split.
        }

        private void EnsurePageModel(int page)
        {
            if (page < 1 || ReaderPages.Any(x => x.PageNumber == page)) return;

            int insertAt = 0;
            while (insertAt < ReaderPages.Count && ReaderPages[insertAt].PageNumber < page)
                insertAt++;
            ReaderPages.Insert(insertAt, new PdfPreviewPage { PageNumber = page });
        }

        private async Task EnsureRendered(int page)
        {
            await EnsureRendered(page, CancellationToken.None);
        }

        private async Task EnsureRendered(int page, CancellationToken token)
        {
            if (!HasFile || page < 1 || (TotalPages > 0 && page > TotalPages)) return;
            if (_readerCache.ContainsKey(page)) return;

            try
            {
                token.ThrowIfCancellationRequested();
                EnsurePageModel(page);
                StatusMessage = "Loading page " + page + " of " + TotalPages + "...";
                if (_readerCache.ContainsKey(page)) return;
                var img = await RenderPageImageSourceWithGateAsync(SelectedFilePath, page, 100, token);
                _readerCache[page] = img;
                TrimRenderedPageCache(page);
                var model = ReaderPages.FirstOrDefault(x => x.PageNumber == page);
                if (model != null)
                {
                    model.Image = img;
                    model.PreviewStatus = "";
                }
                StatusMessage = "Page " + page + " ready.";
            }
            catch (TimeoutException ex)
            {
                LoggingService.Warning("Page render timeout: " + ex.Message);
                var model = ReaderPages.FirstOrDefault(x => x.PageNumber == page);
                if (model != null)
                {
                    model.Image = null;
                    model.PreviewStatus = "Preview failed";
                }
                StatusMessage = "Page " + page + " could not be previewed.";
            }
            catch (Exception ex)
            {
                if (ex is OperationCanceledException) throw;
                LoggingService.Warning("Page render failed: " + ex.Message);
                var model = ReaderPages.FirstOrDefault(x => x.PageNumber == page);
                if (model != null)
                {
                    model.Image = null;
                    model.PreviewStatus = "Preview failed";
                }
                StatusMessage = "Page " + page + " could not be previewed.";
            }
            finally
            {
            }
        }

        private async Task<ImageSource> RenderPageImageSourceWithGateAsync(string path, int page, int dpi, CancellationToken token)
        {
            await _renderGate.WaitAsync(token);
            try
            {
                return await RenderPageImageSourceAsync(path, page, dpi, token);
            }
            finally
            {
                _renderGate.Release();
            }
        }

        private async Task<ImageSource> RenderPageImageSourceAsync(string path, int page, int dpi, CancellationToken token)
        {
            using (var timeout = CancellationTokenSource.CreateLinkedTokenSource(token))
            {
                timeout.CancelAfter(TimeSpan.FromSeconds(20));
                var renderTask = Task.Run(async () =>
                {
                    timeout.Token.ThrowIfCancellationRequested();
                    using (var bmp = await _pdf.RenderPageToImageAsync(path, page, dpi, timeout.Token).ConfigureAwait(false))
                    {
                        timeout.Token.ThrowIfCancellationRequested();
                        return BmpToSource(bmp);
                    }
                }, timeout.Token);

                var completed = await Task.WhenAny(renderTask, Task.Delay(TimeSpan.FromSeconds(20), token)).ConfigureAwait(true);
                if (completed != renderTask)
                {
                    Task observeLateFailure = renderTask.ContinueWith(t =>
                    {
                        if (t.Exception != null)
                            LoggingService.Warning("Late page render failure: " + t.Exception.GetBaseException().Message);
                    }, TaskContinuationOptions.OnlyOnFaulted);
                    if (!token.IsCancellationRequested)
                        throw new TimeoutException("Rendering page " + page + " took too long.");
                    token.ThrowIfCancellationRequested();
                }

                return await renderTask.ConfigureAwait(true);
            }
        }

        public void NavigateReaderToPage(int page)
        {
            if (page < 1) return;
            if (TotalPages <= 0) return;
            if (page > TotalPages) return;

            EnsurePreviewWindowAround(page);
            EnsurePageModel(page);
            SelectedReaderPageNumber = page;
            UpdateReaderThumbnailSelection(page);
            ScrollToPageRequested?.Invoke(page);

            if (HasFile)
            {
                try
                {
                    string uri = LocalPdfReaderNavigation.BuildLocalPdfUri(SelectedFilePath, page);
                    LastReaderNavigationUri = uri;
                    LoggingService.Info("Reader page navigation requested: page " + page + ", uri " + uri);
                    ReaderPageNavigationRequested?.Invoke(page, uri);
                }
                catch (Exception ex)
                {
                    LoggingService.Warning("Reader page navigation URI failed for page " + page + ": " + ex.Message);
                }
            }

            CommandManager.InvalidateRequerySuggested();
        }

        private void UpdateReaderThumbnailSelection(int page)
        {
            foreach (var thumb in PageThumbs)
                thumb.IsCurrentPage = thumb.PageNumber == page;
        }

        private void FitWidth(object value)
        {
            double avail = 760;
            if (value is double) avail = (double)value;
            Zoom = Math.Max(0.2, Math.Min(3.0, (avail - 60) / 830.0));
        }

        public async Task<bool> ConvertAsync(bool manageBusy = true)
        {
            if (manageBusy || _cts == null)
            {
                DisposeCancellationSource(ref _cts);
                _cts = new CancellationTokenSource();
            }
            if (manageBusy) IsBusy = true;
            Progress = 0;
            HasResult = false;
            ExtractedText = "";
            _lastResult = null;
            ClearGeneratedWordCache();
            LastResolvedPlan = null;
            LastConversionUsedNativeLayoutPath = false;
            LastConversionUsedOcr = false;
            LastWordExportUsedLegacyFallback = false;
            LastConversionUsedDirectSelectableTextFallback = false;
            LastConversionUsedNativePlainTextFallback = false;
            LastConversionExportPath = "";
            LastConversionRoutingLog = "";
            ConversionLog = "";
            AppendLog("ExperimentalTableReconstruction=" + (EnableExperimentalTableReconstruction ? "true" : "false"));
            OcrConfidenceText = "OCR confidence: not run";
            LowConfidencePageCount = 0;
            _lastOcrPages = new List<OcrPageResult>();
            var sw = Stopwatch.StartNew();
            var token = _cts.Token;

            try
            {
                var inspection = await Task.Run(() => _inspection.Inspect(SelectedFilePath), token);
                var request = new ConversionRequest
                {
                    InputPdfPath = SelectedFilePath,
                    OutputDocxPath = string.IsNullOrWhiteSpace(OutputFolder) ? SelectedFilePath + ".docx" : Path.Combine(OutputFolder, Path.GetFileNameWithoutExtension(SelectedFilePath) + ".docx"),
                    ConversionMode = ResolveConversionMode(),
                    DocumentLanguage = SelectedDocumentLanguage,
                    SourceHasSelectableTextHint = SourceHasSelectableTextHint,
                    Dpi = SelectedDpi,
                    PreservePageBreaks = PreservePageBreaks,
                    CancellationToken = token
                };
                var plan = _planResolver.Resolve(request, inspection);
                LastResolvedPlan = plan;
                LastConversionExportPath = plan.ExportPath;
                string routeLog = BuildRoutingLog(request.ConversionMode, request.DocumentLanguage, inspection, plan);
                LastConversionRoutingLog = routeLog;
                ResolvedPlanSummary = plan.ExplanationForUser + (plan.Warnings.Count > 0 ? " " + string.Join(" ", plan.Warnings) : "");
                AppendLog("Resolved routing: " + routeLog);
                Stat(ResolvedPlanSummary + " " + routeLog, false);

                _lastResult = await ExecuteResolvedPlanAsync(plan, inspection, sw, token);
                ExtractedText = _lastResult.ExtractedText;
                HasResult = true;
                Progress = 100;
                Stat("Done - click Save Word or Save PDF.", false);
                return true;
            }
            catch (OperationCanceledException) { Stat("Cancelled.", false); Progress = 0; return false; }
            catch (PdfProcessingException ex) { ShowFriendlyError("PDF Error", ex, "Conversion failed"); return false; }
            catch (OcrException ex) { ShowFriendlyError("OCR Error", ex, "Conversion failed"); return false; }
            catch (Exception ex) { ShowFriendlyError("Error", ex, "Conversion failed"); return false; }
            finally
            {
                if (manageBusy)
                {
                    IsBusy = false;
                    DisposeCancellationSource(ref _cts);
                }
            }
        }

        private async Task<ConversionResult> ExecuteResolvedPlanAsync(
            ResolvedConversionPlan plan,
            PdfInspectionResult inspection,
            Stopwatch sw,
            CancellationToken token)
        {
            if (plan == null)
                throw new InvalidOperationException("No conversion plan was resolved.");

            bool hasTxt = (inspection != null && inspection.HasNativeText) || SourceHasSelectableTextHint;
            string text = "";
            PaddleOcrLayoutResult layout = null;
            NativePdfLayoutResult nativeLayout = null;
            bool usedDirectSelectableTextFallback = false;
            bool usedNativePlainTextFallback = false;

            if (plan.UseNativeText)
            {
                Stat("Reading searchable PDF layout with PdfPig using the resolved plan...", false);
                try
                {
                    nativeLayout = await NativeLayoutService.ExtractAsync(SelectedFilePath, plan, Prog("Extracting"), token);
                    var nativeDecision = await EnsureNativeTextQualityAsync(nativeLayout, plan, token);
                    nativeLayout = nativeDecision.Layout;
                    text = nativeDecision.Text;
                    usedDirectSelectableTextFallback = nativeDecision.UsedDirectSelectableTextFallback;
                    usedNativePlainTextFallback = nativeDecision.UsedNativePlainTextFallback;
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    if (ex is PdfProcessingException) throw;
                    throw NativePdfLayoutFailure("Native PDF layout conversion failed: " + ex.Message, ex);
                }

                LastConversionUsedNativeLayoutPath = true;
                LastConversionUsedDirectSelectableTextFallback = usedDirectSelectableTextFallback;
                LastConversionUsedNativePlainTextFallback = usedNativePlainTextFallback;
                if (usedDirectSelectableTextFallback)
                    LastConversionExportPath = "DirectSelectableTextFallback";
                else if (usedNativePlainTextFallback)
                    LastConversionExportPath = "NativePlainTextFallback";
            }
            else if (plan.UseOcr)
            {
                Stat("Creating editable text with OCR using the resolved plan...", false);
                text = await OcrPagesAsync(plan, token);
                LastConversionUsedOcr = true;
            }
            else
            {
                throw new InvalidOperationException("The resolved conversion plan did not choose a supported text path.");
            }

            if (!HasMeaningfulText(text) && (layout == null || !layout.HasLayoutBlocks))
                throw new InvalidOperationException("No readable text was extracted. Check the conversion mode and selected document language.");

            IList<string> rtlWarnings = ValidateOrWarnLikelyReversedRtlText(text);
            foreach (var warning in rtlWarnings)
                plan.Warnings.Add(warning);

            bool rtl = plan.IsRightToLeft;
            IsRtl = rtl;
            return new ConversionResult
            {
                ExtractedText = text,
                PageCount = _pdf.GetPageCount(SelectedFilePath),
                OcrLanguage = plan.TesseractLanguage,
                IsRtl = rtl,
                SourceFilePath = SelectedFilePath,
                Duration = sw.Elapsed,
                Mode = ResolveConversionMode(),
                SourceHasSelectableText = hasTxt,
                Plan = plan,
                NativeLayout = nativeLayout,
                UsedNativeLayoutPath = nativeLayout != null && !usedDirectSelectableTextFallback && !usedNativePlainTextFallback,
                UsedOcr = plan.UseOcr,
                UsedDirectSelectableTextFallback = usedDirectSelectableTextFallback,
                UsedNativePlainTextFallback = usedNativePlainTextFallback,
                PaddleLayout = layout,
                Warnings = plan.Warnings.ToList(),
                OcrPages = _lastOcrPages.ToList(),
                AverageOcrConfidence = CalculateAverageConfidence(_lastOcrPages),
                LowConfidencePageCount = _lastOcrPages.Count(x => x.Confidence > 0 && x.Confidence < 55)
            };
        }

        private async Task<string> OcrPagesAsync(ResolvedConversionPlan plan, CancellationToken token = default(CancellationToken))
        {
            Stat("Reading scanned pages...", false);
            if (!token.CanBeCanceled && _cts != null)
                token = _cts.Token;

            string tessLanguage = plan == null ? "" : plan.TesseractLanguage;
            if (string.IsNullOrWhiteSpace(tessLanguage))
                throw new InvalidOperationException("The resolved conversion plan did not provide an OCR language.");
            string lang = tessLanguage;

            int dpi = Math.Max(200, Math.Min(400, SelectedDpi));
            int totalPages = TotalPages > 0
                ? TotalPages
                : await _pdf.GetPageCountAsync(SelectedFilePath, token);
            if (IsAutoDetectDocumentLanguage())
                lang = await ResolveAutoDetectedScannedOcrLanguageAsync(lang, totalPages, dpi, token);
            _ocr.ValidateTessdataLanguages(lang);
            if (plan != null)
            {
                plan.TesseractLanguage = lang;
                if (IsAutoDetectDocumentLanguage())
                {
                    if (string.Equals(lang, "eng", StringComparison.OrdinalIgnoreCase))
                    {
                        plan.IsRightToLeft = false;
                        plan.RtlLanguage = RtlLanguage.English;
                    }
                    else if (lang.IndexOf("fas", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        plan.IsRightToLeft = true;
                        plan.RtlLanguage = RtlLanguage.PersianDari;
                    }
                }
            }
            AppendLog("OcrLanguageFinal=" + lang);
            var results = await _ocr.ExtractPdfPageResultsAsync(
                _pdf,
                SelectedFilePath,
                totalPages,
                dpi,
                lang,
                Prog2("Reading", 0),
                new Progress<string>(AppendLog),
                token);
            _lastOcrPages = results;
            UpdateOcrSummary(results);
            return BuildOcrText(results);
        }

        private async Task<string> ResolveAutoDetectedScannedOcrLanguageAsync(string fallbackLanguage, int totalPages, int dpi, CancellationToken token)
        {
            const string probeLanguage = "fas+eng";
            int probePages = Math.Max(1, Math.Min(2, totalPages));
            AppendLog("OcrAutoDetectMode=ScannedProbe");
            AppendLog("OcrAutoDetectProbePages=" + probePages);
            try
            {
                _ocr.ValidateTessdataLanguages(probeLanguage);
                var probeResults = await _ocr.ExtractPdfPageResultsAsync(
                    _pdf,
                    SelectedFilePath,
                    probePages,
                    dpi,
                    probeLanguage,
                    null,
                    null,
                    token);
                var probe = OcrService.DetectLanguageFromScriptRatios(probeResults.Select(p => p == null ? "" : p.Text), fallbackLanguage);
                AppendLog("OcrAutoDetectArabicChars=" + probe.ArabicChars);
                AppendLog("OcrAutoDetectLatinChars=" + probe.LatinChars);
                AppendLog("OcrAutoDetectDigitChars=" + probe.DigitChars);
                AppendLog("OcrAutoDetectedLanguage=" + probe.Language);
                AppendLog("OcrAutoDetectConfidence=" + probe.Confidence.ToString("0.00", System.Globalization.CultureInfo.InvariantCulture));
                if (probe.IsAmbiguous)
                    AppendLog("OcrAutoDetectReason=AmbiguousKeepingFallback");
                return probe.Language;
            }
            catch (Exception ex)
            {
                if (ex is OperationCanceledException)
                    throw;
                var probe = OcrService.DetectLanguageFromScriptRatios(new string[0], fallbackLanguage);
                AppendLog("OcrAutoDetectArabicChars=" + probe.ArabicChars);
                AppendLog("OcrAutoDetectLatinChars=" + probe.LatinChars);
                AppendLog("OcrAutoDetectDigitChars=" + probe.DigitChars);
                AppendLog("OcrAutoDetectedLanguage=" + probe.Language);
                AppendLog("OcrAutoDetectConfidence=0.00");
                AppendLog("OcrAutoDetectReason=ProbeFailedKeepingFallback:" + ex.Message);
                return probe.Language;
            }
        }

        private string BuildOcrText(IList<OcrPageResult> results)
        {
            var sb = new System.Text.StringBuilder();
            if (results == null) return "";
            foreach (var page in results.OrderBy(x => x.PageNumber))
            {
                sb.AppendLine("--- Page " + page.PageNumber + " ---");
                DigitMode digitMode = ResolveOcrDigitMode(page);
                string pageText = RtlTextService.FixCommonOcrMistakes(page.Text ?? "", RtlLanguage.Auto);
                pageText = RtlTextService.NormalizeDigits(pageText, digitMode);
                page.Text = pageText;
                NormalizeOcrLayoutTextForWord(page, digitMode);
                sb.AppendLine(pageText.Trim());
                sb.AppendLine();
            }
            return sb.ToString();
        }

        private void NormalizeOcrLayoutTextForWord(OcrPageResult page, DigitMode digitMode)
        {
            if (page == null || page.Layout == null || page.Layout.Lines == null)
                return;
            page.Layout.PageNumber = page.PageNumber;
            foreach (var line in page.Layout.Lines)
            {
                if (line == null)
                    continue;
                string text = RtlTextService.FixCommonOcrMistakes(line.Text ?? "", RtlLanguage.Auto);
                text = RtlTextService.NormalizeDigits(text, digitMode);
                line.Text = text;
                line.IsRtl = RtlTextService.ContainsRtl(text);
            }
        }

        private DigitMode ResolveOcrDigitMode(OcrPageResult page)
        {
            if (IsEnglishOcrOutput(page))
                return DigitMode.PreserveOriginal;
            return SelectedDigitModeValue();
        }

        private bool IsEnglishOcrOutput(OcrPageResult page)
        {
            string selectedLanguage = NormalizeVisibleDocumentLanguage(SelectedDocumentLanguage);
            if (string.Equals(selectedLanguage, OcrLanguageMapper.English, StringComparison.OrdinalIgnoreCase))
                return true;

            string languageUsed = page == null ? "" : page.LanguageUsed;
            var codes = OcrLanguageMapper.SplitTesseractCodes(languageUsed);
            return codes.Count == 1 && string.Equals(codes[0], "eng", StringComparison.OrdinalIgnoreCase);
        }

        private DigitMode SelectedDigitModeValue()
        {
            string mode = (SelectedDigitMode ?? "").ToLowerInvariant();
            if (mode.Contains("english")) return DigitMode.English;
            if (mode.Contains("persian")) return DigitMode.Persian;
            if (mode.Contains("arabic")) return DigitMode.ArabicIndic;
            return DigitMode.PreserveOriginal;
        }

        private void UpdateOcrSummary(IList<OcrPageResult> results)
        {
            float average = CalculateAverageConfidence(results);
            int low = results == null ? 0 : results.Count(x => x.Confidence > 0 && x.Confidence < 55);
            LowConfidencePageCount = low;
            OcrConfidenceText = results == null || results.Count == 0
                ? "OCR confidence: not available"
                : "Average OCR confidence: " + average.ToString("F0") + "%";
            if (low > 0)
                AppendLog("Some pages have low OCR confidence. Try 300 DPI or check the selected OCR language.");
        }

        private static float CalculateAverageConfidence(IList<OcrPageResult> results)
        {
            if (results == null) return 0;
            var valid = results.Where(x => x.Confidence > 0).Select(x => x.Confidence).ToList();
            if (valid.Count == 0) return 0;
            return valid.Average();
        }

        private static bool HasMeaningfulText(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            string cleaned = string.Join(
                "",
                text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                    .Where(line => !line.Trim().StartsWith("--- Page ", StringComparison.OrdinalIgnoreCase))
                    .Where(line => !line.Trim().StartsWith("[OCR failed", StringComparison.OrdinalIgnoreCase)));
            return cleaned.Any(char.IsLetterOrDigit);
        }

        private IList<string> ValidateOrWarnLikelyReversedRtlText(string text)
        {
            var warnings = new List<string>();
            int reversedLines = RtlTextService.CountLikelyReversedRtlLines(text);
            if (reversedLines <= 0) return warnings;

            string warning = "Possible RTL extraction-order issue detected. Reversed RTL line count: " + reversedLines + ".";
            if (StrictRtlValidation)
                throw new InvalidOperationException(warning);

            AppendLog(warning);
            warnings.Add(warning);
            return warnings;
        }

        private sealed class NativeTextQualityDecision
        {
            public NativePdfLayoutResult Layout { get; set; }
            public string Text { get; set; } = "";
            public bool UsedDirectSelectableTextFallback { get; set; }
            public bool UsedNativePlainTextFallback { get; set; }
        }

        private Task<NativeTextQualityDecision> EnsureNativeTextQualityAsync(
            NativePdfLayoutResult layout,
            ResolvedConversionPlan plan,
            CancellationToken token)
        {
            if (layout == null)
                throw NativePdfLayoutFailure("Native PDF layout conversion failed: native layout result was not available.", null);

            AddNativeWarningsToPlan(layout, plan);
            string rawText = layout.RawPlainText ?? "";
            string plainText = layout.PlainText ?? "";
            var rawQuality = _nativeTextQuality.Evaluate(rawText);
            var plainQuality = _nativeTextQuality.Evaluate(plainText);
            double repairedRatio = CalculateRepairedRatio(layout);
            int plainLikelyReversedLines = RtlTextService.CountLikelyReversedRtlLines(plainText);

            AppendLog("RawQuality=" + rawQuality.Summary + ".");
            AppendLog("PlainQuality=" + plainQuality.Summary + ".");
            AppendLog("RtlTokensRepaired=" + layout.RtlTokensRepaired + ".");
            AppendLog("RepairedRatio=" + repairedRatio.ToString("0.00", System.Globalization.CultureInfo.InvariantCulture) + ".");

            bool unsafeNativeLayout = IsNativeLayoutUnsafe(layout, rawQuality, plainQuality, repairedRatio, plainLikelyReversedLines);
            if (!unsafeNativeLayout)
            {
                AddNativeWarningsToPlan(layout, plan);
                AppendLog("FinalTextSource=NativePdfLayout");
                return Task.FromResult(new NativeTextQualityDecision
                {
                    Layout = layout,
                    Text = plainText,
                    UsedDirectSelectableTextFallback = false,
                    UsedNativePlainTextFallback = false
                });
            }

            string coordinateWarning = "Native RTL layout was flagged unsafe, but repaired coordinates were preserved.";
            AppendLog("NativeLayoutUnsafeButCoordinatesPreserved=true");
            if (plan != null && !plan.Warnings.Contains(coordinateWarning))
                plan.Warnings.Add(coordinateWarning);

            AppendLog("FinalTextSource=NativePdfLayout");
            AppendLog("UseOcr=false");
            return Task.FromResult(new NativeTextQualityDecision
            {
                Layout = layout,
                Text = plainText,
                UsedDirectSelectableTextFallback = false,
                UsedNativePlainTextFallback = false
            });
        }

        private static double CalculateRepairedRatio(NativePdfLayoutResult layout)
        {
            if (layout == null || layout.RtlTokensInspected <= 0)
                return layout == null || layout.RtlTokensRepaired <= 0 ? 0 : 1;
            return (double)layout.RtlTokensRepaired / Math.Max(1, layout.RtlTokensInspected);
        }

        private static double CalculateLineRatio(int part, int total)
        {
            if (total <= 0)
                return part <= 0 ? 0 : 1;
            return (double)Math.Max(0, part) / Math.Max(1, total);
        }

        private static int CountDominantRtlLines(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
                return 0;

            int count = 0;
            foreach (string raw in text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string line = raw == null ? "" : raw.Trim();
                if (line.Length > 0 && RtlTextService.IsDominantRtl(line))
                    count++;
            }
            return count;
        }

        private static int CountReadableCharacters(string text)
        {
            if (string.IsNullOrEmpty(text))
                return 0;

            int count = 0;
            foreach (char c in text)
            {
                if (char.IsLetterOrDigit(c))
                    count++;
            }
            return count;
        }

        private static double CalculateNativeLayoutRisk(
            NativePdfLayoutResult layout,
            NativeTextQualityResult rawQuality,
            NativeTextQualityResult plainQuality,
            double repairedRatio,
            int plainLikelyReversedLines)
        {
            double risk = 0;
            if (layout == null)
                return 1000;

            risk += layout.RtlTokensRepaired * 0.50;
            risk += repairedRatio * 20.0;
            risk += plainLikelyReversedLines * 12.0;
            if (rawQuality != null && rawQuality.NeedsRepair)
                risk += 25.0;
            if (plainQuality != null && !plainQuality.IsAcceptable)
                risk += 25.0;
            return risk;
        }

        private static bool IsNativeLayoutUnsafe(
            NativePdfLayoutResult layout,
            NativeTextQualityResult rawQuality,
            NativeTextQualityResult plainQuality,
            double repairedRatio,
            int plainLikelyReversedLines)
        {
            if (layout == null)
                return true;

            int repaired = layout.RtlTokensRepaired;
            bool highRepairCount = repaired >= 50 || (repaired >= 5 && repairedRatio >= 0.20);
            bool repairMaskedBadRawText = rawQuality != null &&
                                          plainQuality != null &&
                                          rawQuality.NeedsRepair &&
                                          plainQuality.IsAcceptable &&
                                          repaired > 0;
            bool plainStillUnsafe = plainQuality != null && !plainQuality.IsAcceptable;
            return highRepairCount ||
                   repairMaskedBadRawText ||
                   plainStillUnsafe ||
                   plainLikelyReversedLines > 0;
        }

        private static string GetDirectFallbackRejectedReason(
            string text,
            NativeTextQualityResult quality,
            double directRisk,
            double nativeRisk,
            int directReversedLines,
            double directReversedRatio,
            double nativeReversedRatio,
            bool nativeWasRejected)
        {
            if (!HasMeaningfulText(text))
                return "DirectTextEmpty";
            if (quality == null)
                return "DirectQualityUnavailable";

            bool directVeryReversed = directReversedLines >= 2 && directReversedRatio >= 0.75;
            if (directVeryReversed)
                return "DirectReversedLineRatioTooHigh";

            bool directClearlyLowerReversedRatio = directReversedRatio + 0.20 < nativeReversedRatio;
            bool directSaferThanNative = directRisk < nativeRisk;
            if (!directSaferThanNative && !nativeWasRejected && !directClearlyLowerReversedRatio)
                return "DirectTextNotSaferThanNative";
            if (directRisk > nativeRisk && !directClearlyLowerReversedRatio)
                return "DirectQualityWorseThanNative";

            return "";
        }

        private static void AddNativeWarningsToPlan(NativePdfLayoutResult layout, ResolvedConversionPlan plan)
        {
            if (layout == null || layout.Warnings == null || plan == null) return;
            foreach (string warning in layout.Warnings)
            {
                if (!string.IsNullOrWhiteSpace(warning) && !plan.Warnings.Contains(warning))
                    plan.Warnings.Add(warning);
            }
        }

        private void AppendLog(string message)
        {
            if (string.IsNullOrWhiteSpace(message)) return;
            ConversionLog = (ConversionLog ?? "") + "[" + DateTime.Now.ToString("HH:mm:ss") + "] " + message + Environment.NewLine;
            StatusMessage = message;
            LoggingService.Info(message);
        }

        private static string BuildRoutingLog(ConversionMode mode, string documentLanguage, PdfInspectionResult inspection, ResolvedConversionPlan plan)
        {
            bool hasNativeText = inspection != null && inspection.HasNativeText;
            bool isLikelyScanned = inspection != null && inspection.IsLikelyScanned;
            bool useNativeText = plan != null && plan.UseNativeText;
            bool useOcr = plan != null && plan.UseOcr;
            string exportPath = plan == null ? "" : plan.ExportPath;
            return "Mode=" + mode +
                   ", DocumentLanguage=" + documentLanguage +
                   ", HasNativeText=" + hasNativeText +
                   ", IsLikelyScanned=" + isLikelyScanned +
                   ", UseNativeText=" + useNativeText +
                   ", UseOcr=" + useOcr +
                   ", ExportPath=" + exportPath;
        }

        private PdfProcessingException NativePdfLayoutFailure(string message, Exception inner)
        {
            if (string.IsNullOrWhiteSpace(message))
                message = "Native PDF layout conversion failed.";
            return new PdfProcessingException(message, SelectedFilePath, -1, inner);
        }

        public async Task SaveWordAsync()
        {
            string savePath = PickSave("Word document (*.docx)|*.docx", Path.GetFileNameWithoutExtension(SelectedFilePath) + ".docx");
            if (string.IsNullOrEmpty(savePath)) return;
            savePath = NormalizeWordSavePath(savePath);

            DisposeCancellationSource(ref _cts);
            _cts = new CancellationTokenSource();
            IsBusy = true;
            Progress = 0;
            string tempPath = null;
            bool usedCachedWordDocx = false;
            try
            {
                LastWordExportUsedLegacyFallback = false;
                LogWordSavePreflight(savePath);
                EnsureWritableWordOutputDirectory(Path.GetDirectoryName(savePath));
                bool outputLocked = IsOutputFileLocked(savePath);
                AppendLog("WordSaveFileLocked=" + (outputLocked ? "true" : "false"));
                if (outputLocked)
                    throw new IOException("Output file is open or locked. Close it and try again.");
                var mode = ResolveConversionMode();

                if (_lastResult == null || _lastResult.Mode != mode)
                {
                    bool converted = await ConvertAsync(false);
                    if (!converted || _lastResult == null)
                    {
                        if ((StatusMessage ?? "").IndexOf("Native RTL text extraction failed quality validation", StringComparison.OrdinalIgnoreCase) >= 0)
                            throw new InvalidOperationException("Native RTL text extraction failed quality validation.");
                        throw new InvalidOperationException("Word export stopped because conversion did not complete successfully.");
                    }
                }

                bool hasNativeLayoutText = _lastResult != null && _lastResult.NativeLayout != null && _lastResult.NativeLayout.HasText;
                if (mode != ConversionMode.ImagesOnly && _lastResult != null && !HasMeaningfulText(_lastResult.ExtractedText) &&
                    !hasNativeLayoutText && (_lastResult.PaddleLayout == null || !_lastResult.PaddleLayout.HasLayoutBlocks))
                {
                    throw new InvalidOperationException("Word export stopped because no readable text was produced.");
                }

                bool rtl = _lastResult != null && _lastResult.Plan != null
                    ? _lastResult.Plan.IsRightToLeft
                    : ((_lastResult != null && _lastResult.IsRtl) || IsRtlRequestedOrDetected(ExtractedText));
                tempPath = CreateTempOutputPath(savePath, ".docx");
                string wordCacheSignature = BuildGeneratedWordDocxSignature(mode);

                if (TryCopyGeneratedWordDocxFromCache(wordCacheSignature, tempPath))
                {
                    usedCachedWordDocx = true;
                    AppendLog("WordSaveUsingCachedDocx=true");
                }
                else
                {
                    AppendLog("WordSaveUsingCachedDocx=false");

                    if (_lastResult != null && (_lastResult.UsedDirectSelectableTextFallback || _lastResult.UsedNativePlainTextFallback))
                    {
                        string finalTextSource = _lastResult.UsedNativePlainTextFallback ? "NativePlainTextFallback" : "DirectSelectableTextFallback";
                        LastConversionUsedDirectSelectableTextFallback = _lastResult.UsedDirectSelectableTextFallback;
                        LastConversionUsedNativePlainTextFallback = _lastResult.UsedNativePlainTextFallback;
                        LastConversionExportPath = finalTextSource;
                        AppendLog("Writing controlled plain text fallback; this is not the legacy native-writer fallback and OCR is not used.");
                        AppendLog("FinalTextSource=" + finalTextSource);
                        AppendLog("FallbackFormatting=" + (EnableExperimentalTableReconstruction ? "SimpleRtlParagraphsWithTables" : "SimpleRtlParagraphs"));
                        AppendLog("ExperimentalTableReconstruction=" + (EnableExperimentalTableReconstruction ? "true" : "false"));
                        AppendLog("UseOcr=false");
                        Stat("Writing controlled plain text fallback Word document...", false);
                        var cleanup = await SaveDirectSelectableTextWordAsync(_lastResult.ExtractedText, tempPath, rtl, PreservePageBreaks, _lastResult.NativeLayout, EnableExperimentalTableReconstruction, _cts.Token);
                        AppendLog("FallbackHeaderFooterCleanup=true");
                        AppendLog("RemovedRepeatedLines=" + cleanup.Item1);
                        AppendLog("RemovedPageNumbers=" + cleanup.Item2);
                        AppendLog("FallbackDirectionMode=PerParagraphStrict");
                        AppendLog("RtlParagraphs=" + cleanup.Item3);
                        AppendLog("LtrParagraphs=" + cleanup.Item4);
                        AppendLog("FallbackTablesDetected=" + cleanup.Item5);
                        AppendLog("FallbackTableRows=" + cleanup.Item6);
                        if (EnableExperimentalTableReconstruction)
                        {
                            AppendLog("TableDetectionMode=CoordinateBasedExperimental");
                            AppendLog("GeometryPagesScanned=" + cleanup.GeometryPagesScanned);
                            AppendLog("GeometryLinesScanned=" + cleanup.GeometryLinesScanned);
                            AppendLog("GeometryXClusters=" + cleanup.GeometryXClusters);
                            AppendLog("GeometryMultiColumnRows=" + cleanup.GeometryMultiColumnRows);
                            AppendLog("GeometryCandidateTables=" + cleanup.GeometryCandidateTables);
                            AppendLog("GeometryAcceptedTables=" + cleanup.GeometryAcceptedTables);
                            AppendLog("GeometryWrittenTables=" + cleanup.GeometryWrittenTables);
                            AppendLog("GeometryRtlCellsChecked=" + cleanup.GeometryRtlCellsChecked);
                            AppendLog("GeometryRtlCellsRepaired=" + cleanup.GeometryRtlCellsRepaired);
                            AppendLog("GeometryRtlCellsStillUnsafe=" + cleanup.GeometryRtlCellsStillUnsafe);
                            AppendLog("GeometryRtlCellRepairSamples=" + cleanup.GeometryRtlCellRepairSamples);
                            AppendLog("GeometryTablesSkippedRepairedRtl=" + cleanup.GeometryTablesSkippedRepairedRtl);
                            AppendLog("GeometryTablesSkippedUnsafeText=" + cleanup.GeometryTablesSkippedUnsafeText);
                            AppendLog("GeometryUnsafeCellSamples=" + cleanup.GeometryUnsafeCellSamples);
                            AppendLog("GeometryTablesSkippedBadSizing=" + cleanup.GeometryTablesSkippedBadSizing);
                            AppendLog("GeometryTableWidthMode=" + cleanup.GeometryTableWidthMode);
                            AppendLog("GeometryTableCellWidthMode=" + cleanup.GeometryTableCellWidthMode);
                            AppendLog("GeometryTableFontSize=" + cleanup.GeometryTableFontSize);
                            AppendLog("GeometryTableMaterializationFailed=" + cleanup.GeometryTableMaterializationFailed);
                            AppendLog("GeometryTableMaterializationRejectReasons=" + cleanup.GeometryTableMaterializationRejectReasons);
                            AppendLog("GeometryTablesDetected=" + cleanup.Item5);
                            AppendLog("GeometryTableRows=" + cleanup.Item6);
                            AppendLog("GeometryTableColumns=" + cleanup.Item7);
                            AppendLog("GeometryCandidateTopScores=" + cleanup.GeometryCandidateTopScores);
                            AppendLog("GeometryCandidateRejectReasons=" + cleanup.GeometryCandidateRejectReasons);
                            if (cleanup.GeometryCandidateTables == 0)
                                AppendLog("ExperimentalTablesSkipped=LowConfidence");
                            if (cleanup.Item5 == 0)
                                AppendLog("GeometryTableSkipReason=" + cleanup.GeometrySkipReason);
                        }
                        AppendLog("UseOcr=false");
                    }
                    else if (_lastResult != null && _lastResult.Plan != null && _lastResult.Plan.UseNativeText)
                    {
                        if (_lastResult.NativeLayout == null)
                            throw NativePdfLayoutFailure("Native PDF layout conversion failed: native layout result was not available.", null);

                        try
                        {
                            var nativeDecision = await EnsureNativeTextQualityAsync(_lastResult.NativeLayout, _lastResult.Plan, _cts.Token);
                            _lastResult.NativeLayout = nativeDecision.Layout;
                            _lastResult.ExtractedText = nativeDecision.Text;
                            _lastResult.UsedDirectSelectableTextFallback = nativeDecision.UsedDirectSelectableTextFallback;
                            _lastResult.UsedNativePlainTextFallback = nativeDecision.UsedNativePlainTextFallback;
                            ExtractedText = _lastResult.ExtractedText;
                            if (nativeDecision.UsedDirectSelectableTextFallback || nativeDecision.UsedNativePlainTextFallback)
                            {
                                string finalTextSource = nativeDecision.UsedNativePlainTextFallback ? "NativePlainTextFallback" : "DirectSelectableTextFallback";
                                LastConversionUsedDirectSelectableTextFallback = nativeDecision.UsedDirectSelectableTextFallback;
                                LastConversionUsedNativePlainTextFallback = nativeDecision.UsedNativePlainTextFallback;
                                LastConversionExportPath = finalTextSource;
                                AppendLog("Writing controlled plain text fallback; this is not the legacy native-writer fallback and OCR is not used.");
                                AppendLog("FinalTextSource=" + finalTextSource);
                                AppendLog("FallbackFormatting=" + (EnableExperimentalTableReconstruction ? "SimpleRtlParagraphsWithTables" : "SimpleRtlParagraphs"));
                                AppendLog("ExperimentalTableReconstruction=" + (EnableExperimentalTableReconstruction ? "true" : "false"));
                                AppendLog("UseOcr=false");
                                Stat("Writing controlled plain text fallback Word document...", false);
                                var cleanup = await SaveDirectSelectableTextWordAsync(_lastResult.ExtractedText, tempPath, rtl, PreservePageBreaks, _lastResult.NativeLayout, EnableExperimentalTableReconstruction, _cts.Token);
                                AppendLog("FallbackHeaderFooterCleanup=true");
                                AppendLog("RemovedRepeatedLines=" + cleanup.Item1);
                                AppendLog("RemovedPageNumbers=" + cleanup.Item2);
                                AppendLog("FallbackDirectionMode=PerParagraphStrict");
                                AppendLog("RtlParagraphs=" + cleanup.Item3);
                                AppendLog("LtrParagraphs=" + cleanup.Item4);
                                AppendLog("FallbackTablesDetected=" + cleanup.Item5);
                                AppendLog("FallbackTableRows=" + cleanup.Item6);
                                if (EnableExperimentalTableReconstruction)
                                {
                                    AppendLog("TableDetectionMode=CoordinateBasedExperimental");
                                    AppendLog("GeometryPagesScanned=" + cleanup.GeometryPagesScanned);
                                    AppendLog("GeometryLinesScanned=" + cleanup.GeometryLinesScanned);
                                    AppendLog("GeometryXClusters=" + cleanup.GeometryXClusters);
                                    AppendLog("GeometryMultiColumnRows=" + cleanup.GeometryMultiColumnRows);
                                    AppendLog("GeometryCandidateTables=" + cleanup.GeometryCandidateTables);
                                    AppendLog("GeometryAcceptedTables=" + cleanup.GeometryAcceptedTables);
                                    AppendLog("GeometryWrittenTables=" + cleanup.GeometryWrittenTables);
                                    AppendLog("GeometryRtlCellsChecked=" + cleanup.GeometryRtlCellsChecked);
                                    AppendLog("GeometryRtlCellsRepaired=" + cleanup.GeometryRtlCellsRepaired);
                                    AppendLog("GeometryRtlCellsStillUnsafe=" + cleanup.GeometryRtlCellsStillUnsafe);
                                    AppendLog("GeometryRtlCellRepairSamples=" + cleanup.GeometryRtlCellRepairSamples);
                                    AppendLog("GeometryTablesSkippedRepairedRtl=" + cleanup.GeometryTablesSkippedRepairedRtl);
                                    AppendLog("GeometryTablesSkippedUnsafeText=" + cleanup.GeometryTablesSkippedUnsafeText);
                                    AppendLog("GeometryUnsafeCellSamples=" + cleanup.GeometryUnsafeCellSamples);
                                    AppendLog("GeometryTablesSkippedBadSizing=" + cleanup.GeometryTablesSkippedBadSizing);
                                    AppendLog("GeometryTableWidthMode=" + cleanup.GeometryTableWidthMode);
                                    AppendLog("GeometryTableCellWidthMode=" + cleanup.GeometryTableCellWidthMode);
                                    AppendLog("GeometryTableFontSize=" + cleanup.GeometryTableFontSize);
                                    AppendLog("GeometryTableMaterializationFailed=" + cleanup.GeometryTableMaterializationFailed);
                                    AppendLog("GeometryTableMaterializationRejectReasons=" + cleanup.GeometryTableMaterializationRejectReasons);
                                    AppendLog("GeometryTablesDetected=" + cleanup.Item5);
                                    AppendLog("GeometryTableRows=" + cleanup.Item6);
                                    AppendLog("GeometryTableColumns=" + cleanup.Item7);
                                    AppendLog("GeometryCandidateTopScores=" + cleanup.GeometryCandidateTopScores);
                                    AppendLog("GeometryCandidateRejectReasons=" + cleanup.GeometryCandidateRejectReasons);
                                    if (cleanup.GeometryCandidateTables == 0)
                                        AppendLog("ExperimentalTablesSkipped=LowConfidence");
                                    if (cleanup.Item5 == 0)
                                        AppendLog("GeometryTableSkipReason=" + cleanup.GeometrySkipReason);
                                }
                                AppendLog("UseOcr=false");
                            }
                            else
                            {
                                Stat("Writing searchable PDF layout with native DOCX writer...", false);
                                AppendLog("NativeLayoutMode=AbsoluteCoordinates");
                                await DocxLayoutWriterService.SaveAsync(_lastResult.NativeLayout, tempPath, _lastResult.Plan, PreservePageBreaks, Prog("Writing"), _cts.Token);
                            }
                        }
                        catch (Exception nativeEx)
                        {
                            if (nativeEx is PdfProcessingException) throw;
                            throw NativePdfLayoutFailure("Native PDF layout conversion failed: " + nativeEx.Message, nativeEx);
                        }
                    }
                    else if (_lastResult != null && _lastResult.Plan != null && _lastResult.Plan.UseOcr)
                    {
                        Stat("Writing editable OCR text Word document using the resolved plan...", false);
                        var ocrLayout = await _export.SaveOcrLinePreservingWordAsync(
                            SelectedFilePath,
                            _lastResult.OcrPages,
                            _lastResult.ExtractedText,
                            tempPath,
                            rtl,
                            PreservePageBreaks,
                            _cts.Token);
                        AppendLog("OcrWordLayoutMode=" + (ocrLayout.BoundingBoxesUsed ? "BoundingBoxLines" : "LinePreserving"));
                        AppendLog("OcrPagesWritten=" + ocrLayout.PagesWritten);
                        AppendLog("OcrLinesWritten=" + ocrLayout.LinesWritten);
                        AppendLog("OcrBoundingBoxesAvailable=" + (ocrLayout.BoundingBoxesAvailable ? "true" : "false"));
                        AppendLog("OcrBoundingBoxesUsed=" + (ocrLayout.BoundingBoxesUsed ? "true" : "false"));
                        AppendLog("OcrLayoutLines=" + ocrLayout.LayoutLines);
                        AppendLog("OcrLayoutMode=" + ocrLayout.LayoutMode);
                        AppendLog("OcrOriginalPages=" + ocrLayout.OriginalPages);
                        AppendLog("OcrWordPagesExpected=" + ocrLayout.WordPagesExpected);
                        AppendLog("OcrPageFitScale=" + ocrLayout.PageFitScale);
                        AppendLog("OcrOverflowLines=" + ocrLayout.OverflowLines);
                        AppendLog("OcrExtraPagesCreated=" + ocrLayout.ExtraPagesCreated);
                    }
                    else if (mode == ConversionMode.ImagesOnly)
                    {
                        Stat("Writing visual reference Word document...", false);
                        await _export.SaveVisualPdfWordAsync(SelectedFilePath, tempPath, 200, Prog("Writing"), _cts.Token);
                    }
                    else if (mode == ConversionMode.HybridVisualEditableText)
                    {
                        Stat("Writing visual reference with editable text...", false);
                        await _export.SaveHybridPdfWordAsync(SelectedFilePath, _lastResult.ExtractedText, tempPath, rtl, 150, Prog("Writing"), _cts.Token);
                    }
                    else if (_lastResult != null && _lastResult.PaddleLayout != null && _lastResult.PaddleLayout.HasLayoutBlocks)
                    {
                        Stat("Writing editable Word document...", false);
                        await _export.SavePaddleLayoutWordAsync(_lastResult.PaddleLayout, tempPath, rtl, Prog("Writing"), _cts.Token);
                    }
                    else if (_lastResult != null && !_lastResult.SourceHasSelectableText && _lastResult.UsedOcr)
                    {
                        Stat("Writing editable OCR text Word document...", false);
                        var ocrLayout = await _export.SaveOcrLinePreservingWordAsync(
                            SelectedFilePath,
                            _lastResult.OcrPages,
                            _lastResult.ExtractedText,
                            tempPath,
                            rtl,
                            PreservePageBreaks,
                            _cts.Token);
                        AppendLog("OcrWordLayoutMode=" + (ocrLayout.BoundingBoxesUsed ? "BoundingBoxLines" : "LinePreserving"));
                        AppendLog("OcrPagesWritten=" + ocrLayout.PagesWritten);
                        AppendLog("OcrLinesWritten=" + ocrLayout.LinesWritten);
                        AppendLog("OcrBoundingBoxesAvailable=" + (ocrLayout.BoundingBoxesAvailable ? "true" : "false"));
                        AppendLog("OcrBoundingBoxesUsed=" + (ocrLayout.BoundingBoxesUsed ? "true" : "false"));
                        AppendLog("OcrLayoutLines=" + ocrLayout.LayoutLines);
                        AppendLog("OcrLayoutMode=" + ocrLayout.LayoutMode);
                        AppendLog("OcrOriginalPages=" + ocrLayout.OriginalPages);
                        AppendLog("OcrWordPagesExpected=" + ocrLayout.WordPagesExpected);
                        AppendLog("OcrPageFitScale=" + ocrLayout.PageFitScale);
                        AppendLog("OcrOverflowLines=" + ocrLayout.OverflowLines);
                        AppendLog("OcrExtraPagesCreated=" + ocrLayout.ExtraPagesCreated);
                    }
                    else if (_lastResult != null && !_lastResult.SourceHasSelectableText)
                    {
                        Stat("Writing readable editable Word document...", false);
                        await _export.SaveAsWordAsync(_lastResult.ExtractedText, tempPath, rtl, PreservePageBreaks, _cts.Token);
                    }
                    else
                    {
                        Stat("Writing readable editable Word document...", false);
                        await _export.SaveAsWordAsync(_lastResult.ExtractedText, tempPath, rtl, PreservePageBreaks, _cts.Token);
                    }
                }

                CleanupLayoutTemp(_lastResult);
                ValidateDocx(tempPath);
                if (!usedCachedWordDocx)
                    SaveGeneratedWordDocxToCache(tempPath, wordCacheSignature);
                ReplaceOutputFile(tempPath, savePath);
                tempPath = null;
                AppendLog("WordSaveSucceeded=true");
                Finish(savePath);
            }
            catch (OperationCanceledException ex)
            {
                LogWordSaveFailure(ex);
                Stat("Cancelled.", false);
            }
            catch (Exception ex)
            {
                LogWordSaveFailure(ex);
                ShowFriendlyError("Save Word", ex, "Save failed");
            }
            finally
            {
                TryDeleteFile(tempPath);
                IsBusy = false;
                DisposeCancellationSource(ref _cts);
            }
        }

        private async Task SavePdfCopyAsync()
        {
            string savePath = PickSave("PDF file (*.pdf)|*.pdf", Path.GetFileNameWithoutExtension(SelectedFilePath) + "_copy.pdf");
            if (string.IsNullOrEmpty(savePath)) return;
            DisposeCancellationSource(ref _cts);
            _cts = new CancellationTokenSource();
            IsBusy = true;
            Progress = 0;
            try
            {
                EnsureWritableFolder(Path.GetDirectoryName(savePath));
                Stat("Saving PDF copy...", false);
                await _toolkit.SaveCopyAsync(SelectedFilePath, savePath, Prog("Saving"), _cts.Token);
                Finish(savePath);
            }
            catch (OperationCanceledException) { Stat("Cancelled.", false); }
            catch (Exception ex) { ShowFriendlyError("Save PDF", ex, "Save failed"); }
            finally
            {
                IsBusy = false;
                DisposeCancellationSource(ref _cts);
            }
        }

        public async Task SplitRangeAsync()
        {
            string rawInput = PageRange ?? "";
            string normalizedInput = PdfToolkitService.NormalizePageSelectionInput(rawInput);
            IList<int> pages;
            try
            {
                pages = PdfToolkitService.ParsePageSelection(rawInput, Math.Max(1, TotalPages));
            }
            catch (Exception ex)
            {
                ShowFriendlyError("Split PDF", ex, "Invalid page range");
                return;
            }

            string savePath = PickSave("PDF file (*.pdf)|*.pdf", Path.GetFileNameWithoutExtension(SelectedFilePath) + "_pages.pdf");
            if (string.IsNullOrEmpty(savePath)) return;
            DisposeCancellationSource(ref _cts);
            _cts = new CancellationTokenSource();
            IsBusy = true;
            try
            {
                EnsureWritableFolder(Path.GetDirectoryName(savePath));
                LogSplitOperation("PageRange", rawInput, normalizedInput, pages, pages.Count, savePath);
                await _toolkit.SplitByRangeAsync(SelectedFilePath, savePath, pages, _cts.Token);
                Finish(savePath);
            }
            catch (OperationCanceledException) { Stat("Cancelled.", false); }
            catch (Exception ex) { ShowFriendlyError("Split PDF", ex, "Split failed"); }
            finally
            {
                IsBusy = false;
                DisposeCancellationSource(ref _cts);
            }
        }

        public async Task ExtractSelectedPagesAsync()
        {
            var pages = GetCheckedPageNumbersForSplit();
            if (pages.Count == 0)
            {
                Stat("No pages selected.", true);
                return;
            }

            string savePath = PickSave("PDF file (*.pdf)|*.pdf", Path.GetFileNameWithoutExtension(SelectedFilePath) + "_selected_pages.pdf");
            if (string.IsNullOrEmpty(savePath)) return;
            DisposeCancellationSource(ref _cts);
            _cts = new CancellationTokenSource();
            IsBusy = true;
            try
            {
                EnsureWritableFolder(Path.GetDirectoryName(savePath));
                LogSplitOperation("SelectedPages", "thumbnail-checkboxes", CompressPageRange(pages), pages, pages.Count, savePath);
                await _toolkit.SplitByRangeAsync(SelectedFilePath, savePath, pages, _cts.Token);
                Finish(savePath);
            }
            catch (OperationCanceledException) { Stat("Cancelled.", false); }
            catch (Exception ex) { ShowFriendlyError("Split PDF", ex, "Split failed"); }
            finally
            {
                IsBusy = false;
                DisposeCancellationSource(ref _cts);
            }
        }

        private void SetAllPageSelections(bool selected)
        {
            foreach (var thumb in PageThumbs)
                thumb.IsSelected = selected;
            UpdateSelectedPageStatus();
        }

        private void InvertPageSelections()
        {
            foreach (var thumb in PageThumbs)
                thumb.IsSelected = !thumb.IsSelected;
            UpdateSelectedPageStatus();
        }

        public IList<int> GetCheckedPageNumbersForSplit()
        {
            return PageThumbs
                .Where(x => x.IsSelected)
                .Select(x => x.PageNumber)
                .Where(x => x > 0)
                .Distinct()
                .OrderBy(x => x)
                .ToList();
        }

        private void UpdateSelectedPageStatus()
        {
            var selected = GetCheckedPageNumbersForSplit();
            Stat(selected.Count + " page(s) selected.", false);
        }

        private void AddPageThumb(PdfPageThumbnail thumb)
        {
            if (thumb == null) return;
            thumb.PropertyChanged += PageThumb_PropertyChanged;
            PageThumbs.Add(thumb);
        }

        private void ClearPageThumbs()
        {
            foreach (var thumb in PageThumbs)
                thumb.PropertyChanged -= PageThumb_PropertyChanged;
            PageThumbs.Clear();
        }

        private void PageThumb_PropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName == "IsSelected")
                UpdateSelectedPageStatus();
        }

        private static string CompressPageRange(IList<int> pages)
        {
            if (pages == null || pages.Count == 0) return "";
            var parts = new List<string>();
            int start = pages[0];
            int previous = pages[0];
            for (int i = 1; i < pages.Count; i++)
            {
                if (pages[i] == previous + 1)
                {
                    previous = pages[i];
                    continue;
                }
                parts.Add(start == previous ? start.ToString() : start + "-" + previous);
                start = previous = pages[i];
            }
            parts.Add(start == previous ? start.ToString() : start + "-" + previous);
            return string.Join(",", parts);
        }

        private void LogSplitOperation(string mode, string input, string normalizedInput, IList<int> pages, int outputPages, string outputFile)
        {
            string selected = pages == null || pages.Count == 0 ? "all" : CompressPageRange(pages);
            AppendLog("SplitMode=" + mode);
            AppendLog("SplitInput=" + (input ?? ""));
            AppendLog("SplitNormalizedInput=" + (normalizedInput ?? ""));
            AppendLog("SplitSelectedPages=" + selected);
            AppendLog("SplitOutputPages=" + Math.Max(0, outputPages));
            AppendLog("SplitOutputFile=" + (outputFile ?? ""));
        }

        private async Task SplitEveryAsync()
        {
            if (string.IsNullOrEmpty(OutputFolder)) BrowseOutput();
            if (string.IsNullOrEmpty(OutputFolder)) return;
            DisposeCancellationSource(ref _cts);
            _cts = new CancellationTokenSource();
            IsBusy = true;
            try
            {
                EnsureWritableFolder(OutputFolder);
                int every = Math.Max(1, SplitEveryN);
                int totalPages = TotalPages > 0 ? TotalPages : _pdf.GetPageCount(SelectedFilePath);
                LogSplitOperation("EveryN", every.ToString(), every.ToString(), null, totalPages, OutputFolder);
                await _toolkit.SplitEveryNPagesAsync(SelectedFilePath, OutputFolder, every, Prog("Splitting"), _cts.Token);
                Stat("Saved split files to: " + OutputFolder, false);
            }
            catch (OperationCanceledException) { Stat("Cancelled.", false); }
            catch (Exception ex) { ShowFriendlyError("Split PDF", ex, "Split failed"); }
            finally
            {
                IsBusy = false;
                DisposeCancellationSource(ref _cts);
            }
        }

        private async Task AddMergeFilesAsync()
        {
            var dlg = new OpenFileDialog { Title = "Add PDFs", Filter = "PDF files (*.pdf)|*.pdf", Multiselect = true };
            if (dlg.ShowDialog() != true) return;

            foreach (var file in dlg.FileNames)
            {
                if (MergeFiles.Any(x => string.Equals(x.FilePath, file, StringComparison.OrdinalIgnoreCase))) continue;
                var item = new MergePdfItem { FilePath = file, FileName = Path.GetFileName(file), PageCount = _pdf.GetPageCount(file) };
                MergeFiles.Add(item);
                SelectedMerge = item;
                UpdateMergeSelection();
                try
                {
                    item.Thumbnail = await RenderPageImageSourceWithGateAsync(file, 1, 72, CancellationToken.None);
                }
                catch (Exception ex)
                {
                    LoggingService.Warning("Merge thumbnail preview failed for " + file + ": " + ex.Message);
                }
            }
            CommandManager.InvalidateRequerySuggested();
        }

        private void RemoveMerge(object parameter)
        {
            var item = parameter as MergePdfItem ?? SelectedMerge;
            if (item == null) return;
            MergeFiles.Remove(item);
            SelectedMerge = MergeFiles.FirstOrDefault();
            UpdateMergeSelection();
        }

        private void SelectMerge(object parameter)
        {
            var item = parameter as MergePdfItem;
            if (item == null) return;
            SelectedMerge = item;
            UpdateMergeSelection();
        }

        private void UpdateMergeSelection()
        {
            foreach (var item in MergeFiles)
                item.IsSelected = ReferenceEquals(item, SelectedMerge);
            CommandManager.InvalidateRequerySuggested();
        }

        private void MoveMerge(int delta)
        {
            if (SelectedMerge == null) return;
            int index = MergeFiles.IndexOf(SelectedMerge);
            int next = index + delta;
            if (index < 0 || next < 0 || next >= MergeFiles.Count) return;
            MergeFiles.Move(index, next);
            UpdateMergeSelection();
        }

        private async Task MergeAsync()
        {
            string savePath = PickSave("PDF file (*.pdf)|*.pdf", "merged.pdf");
            if (string.IsNullOrEmpty(savePath)) return;
            DisposeCancellationSource(ref _cts);
            _cts = new CancellationTokenSource();
            IsBusy = true;
            try
            {
                EnsureWritableFolder(Path.GetDirectoryName(savePath));
                await _toolkit.MergeAsync(MergeFiles.Select(x => x.FilePath), savePath, Prog("Merging"), _cts.Token);
                Finish(savePath);
            }
            catch (OperationCanceledException) { Stat("Cancelled.", false); }
            catch (Exception ex) { ShowFriendlyError("Merge PDFs", ex, "Merge failed"); }
            finally
            {
                IsBusy = false;
                DisposeCancellationSource(ref _cts);
            }
        }

        private void CancelActiveWork()
        {
            try { if (_cts != null) _cts.Cancel(); } catch (Exception ex) { LoggingService.Warning("Cancel conversion failed: " + ex.Message); }
            try { if (_previewCts != null) _previewCts.Cancel(); } catch (Exception ex) { LoggingService.Warning("Cancel preview failed: " + ex.Message); }
            try { if (_renderWindowCts != null) _renderWindowCts.Cancel(); } catch (Exception ex) { LoggingService.Warning("Cancel render window failed: " + ex.Message); }
            if (HasFile) Stat("Loading cancelled.", false);
        }

        private static void DisposeCancellationSource(ref CancellationTokenSource source)
        {
            if (source == null) return;
            try { source.Dispose(); }
            catch (Exception ex) { LoggingService.Warning("Cancellation source dispose failed: " + ex.Message); }
            source = null;
        }

        private void TrimRenderedPageCache(int keepNearPage)
        {
            if (_readerCache.Count <= MaxRenderedPageCache) return;

            var remove = _readerCache.Keys
                .OrderByDescending(k => Math.Abs(k - keepNearPage))
                .Take(_readerCache.Count - MaxRenderedPageCache)
                .ToList();

            foreach (int key in remove)
            {
                _readerCache.Remove(key);
                var model = ReaderPages.FirstOrDefault(x => x.PageNumber == key);
                if (model != null)
                {
                    model.Image = null;
                    model.PreviewStatus = "Loading...";
                }
            }
        }

        private static void TrimCache(Dictionary<int, ImageSource> cache, int maxItems, int keepNearPage = -1)
        {
            if (cache == null || cache.Count <= maxItems) return;

            var remove = cache.Keys
                .OrderByDescending(k => keepNearPage > 0 ? Math.Abs(k - keepNearPage) : k)
                .Take(cache.Count - maxItems)
                .ToList();

            foreach (int key in remove)
                cache.Remove(key);
        }

        private void BrowseOutput()
        {
            using (var dlg = new System.Windows.Forms.FolderBrowserDialog())
            {
                dlg.Description = "Choose output folder";
                dlg.SelectedPath = Directory.Exists(OutputFolder) ? OutputFolder : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                if (dlg.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                    OutputFolder = dlg.SelectedPath;
            }
        }

        private void OpenOutput()
        {
            if (!string.IsNullOrEmpty(OutputFolder) && Directory.Exists(OutputFolder))
                Process.Start("explorer.exe", "\"" + OutputFolder + "\"");
        }

        private string PickSave(string filter, string defaultName)
        {
            if (SavePathProvider != null)
                return SavePathProvider(filter, defaultName);

            var initDir = Directory.Exists(OutputFolder) ? OutputFolder : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            var dlg = new SaveFileDialog { Filter = filter, FileName = defaultName, InitialDirectory = initDir, OverwritePrompt = true };
            return dlg.ShowDialog() == true ? dlg.FileName : null;
        }

        private void Finish(string path)
        {
            OutputFolder = Path.GetDirectoryName(path);
            SaveSettings();
            Progress = 100;
            Stat("Saved: " + path, false);
            if (SuppressCompletionPrompt)
                return;

            if (MessageBox.Show("Saved successfully.\nOpen containing folder?\n\n" + path, "Saved", MessageBoxButton.YesNo, MessageBoxImage.Information) == MessageBoxResult.Yes)
                Process.Start("explorer.exe", "/select,\"" + path + "\"");
        }

        private static string CreateTempOutputPath(string finalPath, string extension)
        {
            string dir = Path.GetDirectoryName(finalPath);
            if (string.IsNullOrWhiteSpace(dir))
                dir = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);

            string name = Path.GetFileNameWithoutExtension(finalPath);
            string safeExtension = string.IsNullOrWhiteSpace(extension) ? Path.GetExtension(finalPath) : extension;
            return Path.Combine(dir, name + "." + Guid.NewGuid().ToString("N") + ".tmp" + safeExtension);
        }

        private static string NormalizeWordSavePath(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
                return path;

            string fullPath = Path.GetFullPath(path);
            if (!string.Equals(Path.GetExtension(fullPath), ".docx", StringComparison.OrdinalIgnoreCase))
                fullPath += ".docx";
            return fullPath;
        }

        private void LogWordSavePreflight(string savePath)
        {
            string dir = Path.GetDirectoryName(savePath);
            AppendLog("WordSaveOutputPath=" + savePath);
            AppendLog("WordSaveDirectoryExists=" + (!string.IsNullOrWhiteSpace(dir) && Directory.Exists(dir) ? "true" : "false"));
            AppendLog("WordSaveFileExists=" + (File.Exists(savePath) ? "true" : "false"));
        }

        private void EnsureWritableWordOutputDirectory(string folder)
        {
            if (string.IsNullOrWhiteSpace(folder))
                throw new IOException("The selected output folder is invalid.");

            if (!Directory.Exists(folder))
                Directory.CreateDirectory(folder);

            EnsureWritableFolder(folder);
        }

        private static bool IsOutputFileLocked(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
                return false;

            try
            {
                using (new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                {
                }

                return false;
            }
            catch (IOException)
            {
                return true;
            }
            catch (UnauthorizedAccessException)
            {
                return true;
            }
        }

        private string BuildGeneratedWordDocxSignature(ConversionMode mode)
        {
            if (_lastResult == null)
                return "";

            string sourcePath = string.IsNullOrWhiteSpace(_lastResult.SourceFilePath) ? SelectedFilePath : _lastResult.SourceFilePath;
            sourcePath = string.IsNullOrWhiteSpace(sourcePath) ? "" : Path.GetFullPath(sourcePath);
            string exportPath = _lastResult.Plan == null ? "" : _lastResult.Plan.ExportPath;
            string planLanguage = _lastResult.Plan == null ? "" : _lastResult.Plan.TesseractLanguage;
            return string.Join("|", new[]
            {
                sourcePath,
                _lastResult.GetHashCode().ToString(System.Globalization.CultureInfo.InvariantCulture),
                mode.ToString(),
                exportPath,
                planLanguage,
                PreservePageBreaks ? "PreservePageBreaks=true" : "PreservePageBreaks=false",
                EnableExperimentalTableReconstruction ? "ExperimentalTables=true" : "ExperimentalTables=false"
            });
        }

        private bool TryCopyGeneratedWordDocxFromCache(string signature, string targetTempPath)
        {
            if (string.IsNullOrWhiteSpace(signature) ||
                !string.Equals(signature, _lastGeneratedWordDocxSignature, StringComparison.Ordinal) ||
                string.IsNullOrWhiteSpace(_lastGeneratedWordDocxPath) ||
                !File.Exists(_lastGeneratedWordDocxPath))
                return false;

            try
            {
                ValidateDocx(_lastGeneratedWordDocxPath);
                File.Copy(_lastGeneratedWordDocxPath, targetTempPath, true);
                return true;
            }
            catch (Exception ex)
            {
                LoggingService.Warning("Could not reuse cached Word export: " + ex.Message);
                ClearGeneratedWordCache();
                return false;
            }
        }

        private void SaveGeneratedWordDocxToCache(string sourcePath, string signature)
        {
            if (string.IsNullOrWhiteSpace(sourcePath) || string.IsNullOrWhiteSpace(signature) || !File.Exists(sourcePath))
                return;

            try
            {
                string cacheDir = Path.Combine(Path.GetTempPath(), "PdfToWordConverter.WordCache");
                Directory.CreateDirectory(cacheDir);
                string cachePath = Path.Combine(cacheDir, "word-" + Guid.NewGuid().ToString("N") + ".docx");
                File.Copy(sourcePath, cachePath, true);
                ClearGeneratedWordCache();
                _lastGeneratedWordDocxPath = cachePath;
                _lastGeneratedWordDocxSignature = signature;
            }
            catch (Exception ex)
            {
                LoggingService.Warning("Could not cache generated Word export: " + ex.Message);
            }
        }

        private void ClearGeneratedWordCache()
        {
            string path = _lastGeneratedWordDocxPath;
            _lastGeneratedWordDocxPath = null;
            _lastGeneratedWordDocxSignature = null;
            TryDeleteFile(path);
        }

        private void LogWordSaveFailure(Exception ex)
        {
            Exception root = GetRootException(ex);
            AppendLog("WordSaveExceptionType=" + (root == null ? "" : root.GetType().FullName));
            AppendLog("WordSaveExceptionMessage=" + (root == null ? "" : root.Message));
            AppendLog("WordSaveSucceeded=false");
        }

        private static Exception GetRootException(Exception ex)
        {
            if (ex == null)
                return null;

            while (ex.InnerException != null)
                ex = ex.InnerException;
            return ex;
        }

        private static void ReplaceOutputFile(string tempPath, string finalPath)
        {
            if (string.IsNullOrWhiteSpace(tempPath) || !File.Exists(tempPath))
                throw new IOException("The temporary output file was not created.");

            string dir = Path.GetDirectoryName(finalPath);
            if (!string.IsNullOrWhiteSpace(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            if (File.Exists(finalPath))
            {
                try
                {
                    File.Replace(tempPath, finalPath, null);
                    return;
                }
                catch (Exception replaceEx)
                {
                    if (IsLikelyOutputFileLockException(replaceEx))
                        throw CreateOutputFileLockedException(replaceEx);

                    try
                    {
                        File.Delete(finalPath);
                    }
                    catch (Exception deleteEx)
                    {
                        if (IsLikelyOutputFileLockException(deleteEx))
                            throw CreateOutputFileLockedException(deleteEx);
                        throw;
                    }
                }
            }

            try
            {
                File.Move(tempPath, finalPath);
            }
            catch (Exception moveEx)
            {
                if (IsLikelyOutputFileLockException(moveEx))
                    throw CreateOutputFileLockedException(moveEx);
                throw;
            }
        }

        private static IOException CreateOutputFileLockedException(Exception inner)
        {
            return new IOException("Output file is open or locked. Close it and try again.", inner);
        }

        private static bool IsLikelyOutputFileLockException(Exception ex)
        {
            return ex is IOException || ex is UnauthorizedAccessException;
        }

        private sealed class ExperimentalGeometryCell
        {
            public string Text { get; set; } = "";
            public string RawText { get; set; } = "";
            public double X { get; set; }
            public double Y { get; set; }
            public double Width { get; set; }
            public double Height { get; set; }
        }

        private sealed class ExperimentalGeometryTable
        {
            public int PageIndex { get; set; }
            public IList<List<string>> Rows { get; set; } = new List<List<string>>();
            public IList<List<string>> RawRows { get; set; } = new List<List<string>>();
            public IList<string> UsedTextSequence { get; set; } = new List<string>();
            public IList<int> ColumnWidthsTwips { get; set; } = new List<int>();
            public int TableWidthTwips { get; set; }
            public bool IsRightToLeft { get; set; }
            public int ColumnCount { get; set; }
            public int RowCount { get; set; }
            public int MultiColumnRowCount { get; set; }
            public double AverageColumnsPerRow { get; set; }
            public double ColumnAlignmentScore { get; set; }
            public double VerticalSpacingScore { get; set; }
            public double ConfidenceScore { get; set; }
            public string RejectReason { get; set; } = "";
        }

        private sealed class ExperimentalGeometryDiagnostics
        {
            public int PagesScanned { get; set; }
            public int LinesScanned { get; set; }
            public int XClusters { get; set; }
            public int MultiColumnRows { get; set; }
            public int CandidateTables { get; set; }
            public int AcceptedTables { get; set; }
            public IList<ExperimentalGeometryTable> RejectedCandidates { get; set; } = new List<ExperimentalGeometryTable>();
            public string SkipReason { get; set; } = "LowConfidence";
        }

        private sealed class DirectTextWordSaveResult
        {
            public int RemovedRepeatedLines { get; set; }
            public int RemovedPageNumbers { get; set; }
            public int RtlParagraphs { get; set; }
            public int LtrParagraphs { get; set; }
            public int TablesDetected { get; set; }
            public int TableRows { get; set; }
            public int TableColumns { get; set; }
            public int GeometryPagesScanned { get; set; }
            public int GeometryLinesScanned { get; set; }
            public int GeometryXClusters { get; set; }
            public int GeometryMultiColumnRows { get; set; }
            public int GeometryCandidateTables { get; set; }
            public int GeometryAcceptedTables { get; set; }
            public int GeometryWrittenTables { get; set; }
            public int GeometryTableMaterializationFailed { get; set; }
            public int GeometryRtlCellsChecked { get; set; }
            public int GeometryRtlCellsRepaired { get; set; }
            public int GeometryRtlCellsStillUnsafe { get; set; }
            public int GeometryTablesSkippedRepairedRtl { get; set; }
            public int GeometryTablesSkippedUnsafeText { get; set; }
            public int GeometryTablesSkippedBadSizing { get; set; }
            public string GeometryTableWidthMode { get; set; } = "";
            public string GeometryTableCellWidthMode { get; set; } = "";
            public string GeometryTableFontSize { get; set; } = "";
            public string GeometryUnsafeCellSamples { get; set; } = "";
            public string GeometryRtlCellRepairSamples { get; set; } = "";
            public string GeometryTableMaterializationRejectReasons { get; set; } = "";
            public string GeometryCandidateTopScores { get; set; } = "";
            public string GeometryCandidateRejectReasons { get; set; } = "";
            public string GeometrySkipReason { get; set; } = "LowConfidence";

            public int Item1 { get { return RemovedRepeatedLines; } }
            public int Item2 { get { return RemovedPageNumbers; } }
            public int Item3 { get { return RtlParagraphs; } }
            public int Item4 { get { return LtrParagraphs; } }
            public int Item5 { get { return TablesDetected; } }
            public int Item6 { get { return TableRows; } }
            public int Item7 { get { return TableColumns; } }
        }

        private static Task<DirectTextWordSaveResult> SaveDirectSelectableTextWordAsync(
            string text,
            string savePath,
            bool documentRtl,
            bool preservePageBreaks,
            NativePdfLayoutResult nativeLayout,
            bool enableExperimentalTableReconstruction,
            CancellationToken ct)
        {
            return Task.Run(() =>
            {
                if (string.IsNullOrWhiteSpace(savePath))
                    throw new ArgumentException("Output DOCX path is required.", nameof(savePath));
                if (!HasMeaningfulText(text))
                    throw new InvalidOperationException("Native RTL text extraction failed quality validation.");

                bool IsPageMarker(string line)
                {
                    return (line ?? "").Trim().StartsWith("--- Page ", StringComparison.OrdinalIgnoreCase);
                }

                bool IsNearBoundary(int contentIndex, int contentCount)
                {
                    if (contentCount <= 0 || contentIndex < 0)
                        return false;
                    return contentIndex < 2 || contentIndex >= contentCount - 2;
                }

                int CountBoundaryTokens(string line)
                {
                    int count = 0;
                    bool inToken = false;
                    foreach (char c in (line ?? "").Trim())
                    {
                        if (char.IsWhiteSpace(c))
                        {
                            inToken = false;
                            continue;
                        }

                        if (!inToken)
                        {
                            count++;
                            inToken = true;
                        }
                    }
                    return count;
                }

                string NormalizeBoundaryLine(string line)
                {
                    var sb = new System.Text.StringBuilder();
                    bool pendingSpace = false;
                    foreach (char c in (line ?? "").Trim())
                    {
                        if (char.IsWhiteSpace(c))
                        {
                            pendingSpace = true;
                            continue;
                        }

                        if (pendingSpace && sb.Length > 0)
                            sb.Append(' ');
                        sb.Append(c);
                        pendingSpace = false;
                    }
                    return sb.ToString();
                }

                int DigitValue(char c)
                {
                    if (c >= '0' && c <= '9') return c - '0';
                    if (c >= '\u06F0' && c <= '\u06F9') return c - '\u06F0';
                    if (c >= '\u0660' && c <= '\u0669') return c - '\u0660';
                    return -1;
                }

                bool TryParseStandalonePageNumber(string line, out int pageNumber)
                {
                    pageNumber = 0;
                    string trimmed = (line ?? "").Trim();
                    if (trimmed.Length == 0 || trimmed.Length > 6)
                        return false;

                    foreach (char c in trimmed)
                    {
                        int digit = DigitValue(c);
                        if (digit < 0)
                            return false;
                        pageNumber = (pageNumber * 10) + digit;
                    }

                    return pageNumber > 0;
                }

                bool IsShortBoundaryCandidate(string line)
                {
                    string trimmed = (line ?? "").Trim();
                    int ignored;
                    return trimmed.Length > 0 &&
                           trimmed.Length <= 80 &&
                           CountBoundaryTokens(trimmed) <= 12 &&
                           trimmed.Any(char.IsLetterOrDigit) &&
                           !TryParseStandalonePageNumber(trimmed, out ignored);
                }

                bool IsArabicScript(char c)
                {
                    return (c >= '\u0600' && c <= '\u06FF') ||
                           (c >= '\u0750' && c <= '\u077F') ||
                           (c >= '\u08A0' && c <= '\u08FF') ||
                           (c >= '\uFB50' && c <= '\uFDFF') ||
                           (c >= '\uFE70' && c <= '\uFEFF');
                }

                bool IsLatinScript(char c)
                {
                    return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z');
                }

                bool ShouldUseRtlParagraph(string line)
                {
                    int arabicScript = 0;
                    int latinScript = 0;
                    foreach (char c in line ?? "")
                    {
                        if (IsArabicScript(c))
                            arabicScript++;
                        else if (IsLatinScript(c))
                            latinScript++;
                    }

                    if (arabicScript == 0)
                        return false;

                    int scriptCharacters = arabicScript + latinScript;
                    if (scriptCharacters <= 0)
                        return false;

                    return (double)arabicScript / scriptCharacters >= 0.20;
                }

                var tableRtlRepair = new NativeRtlTextRepairService();
                var tableTextQuality = new NativeTextQualityValidator();
                const int GeometryTableFontHalfPoints = 18;
                const int MinimumGeometryCellWidthTwips = 720;

                double MedianValue(IList<double> values, double fallback)
                {
                    if (values == null || values.Count == 0)
                        return fallback;
                    var ordered = values.OrderBy(x => x).ToList();
                    int mid = ordered.Count / 2;
                    return ordered.Count % 2 == 1
                        ? ordered[mid]
                        : (ordered[mid - 1] + ordered[mid]) / 2.0;
                }

                string NormalizeExperimentalTableLine(string line)
                {
                    return NormalizeBoundaryLine(line);
                }

                int CountWords(string textValue)
                {
                    int count = 0;
                    bool inWord = false;
                    foreach (char c in textValue ?? "")
                    {
                        if (char.IsWhiteSpace(c))
                        {
                            inWord = false;
                            continue;
                        }

                        if (!inWord)
                        {
                            count++;
                            inWord = true;
                        }
                    }

                    return count;
                }

                bool IsLongProseLine(string textValue)
                {
                    string trimmed = (textValue ?? "").Trim();
                    if (trimmed.Length == 0)
                        return false;
                    return trimmed.Length > 90 || CountWords(trimmed) > 14;
                }

                ExperimentalGeometryCell BuildLineGeometryCell(TextLineModel line)
                {
                    return new ExperimentalGeometryCell
                    {
                        Text = line.Text ?? "",
                        RawText = line.Runs == null
                            ? line.Text ?? ""
                            : string.Join(" ", line.Runs.Select(r => string.IsNullOrEmpty(r.RawText) ? r.Text : r.RawText).Where(t => !string.IsNullOrWhiteSpace(t))),
                        X = line.X,
                        Y = line.Y,
                        Width = Math.Max(1, line.Width),
                        Height = Math.Max(1, line.Height)
                    };
                }

                ExperimentalGeometryCell BuildRunGroupGeometryCell(IList<TextRunModel> runs, IList<TextRunModel> sourceRuns)
                {
                    var ordered = runs.OrderBy(r => r.X).ToList();
                    double left = ordered.Min(r => r.X);
                    double top = ordered.Max(r => r.Y + r.Height);
                    double right = ordered.Max(r => r.X + r.Width);
                    double bottom = ordered.Min(r => r.Y);
                    var grouped = new HashSet<TextRunModel>(runs);
                    return new ExperimentalGeometryCell
                    {
                        Text = string.Join(" ", (sourceRuns ?? runs).Where(r => grouped.Contains(r)).Select(r => r.Text ?? "").Where(t => !string.IsNullOrWhiteSpace(t))),
                        RawText = string.Join(" ", ordered.Select(r => string.IsNullOrEmpty(r.RawText) ? r.Text : r.RawText).Where(t => !string.IsNullOrWhiteSpace(t))),
                        X = left,
                        Y = bottom,
                        Width = Math.Max(1, right - left),
                        Height = Math.Max(1, top - bottom)
                    };
                }

                IList<ExperimentalGeometryCell> BuildLineGeometryCells(TextLineModel line)
                {
                    var cells = new List<ExperimentalGeometryCell>();
                    if (line == null || string.IsNullOrWhiteSpace(line.Text))
                        return cells;

                    var sourceRuns = line.Runs == null
                        ? new List<TextRunModel>()
                        : line.Runs.Where(r => r != null && !string.IsNullOrWhiteSpace(r.Text)).ToList();
                    var runs = sourceRuns.OrderBy(r => r.X).ToList();
                    if (runs.Count < 2)
                    {
                        cells.Add(BuildLineGeometryCell(line));
                        return cells;
                    }

                    var gaps = new List<double>();
                    for (int i = 1; i < runs.Count; i++)
                        gaps.Add(runs[i].X - (runs[i - 1].X + runs[i - 1].Width));

                    double medianGap = MedianValue(gaps.Where(g => g > 0).ToList(), 0);
                    double medianRunWidth = MedianValue(runs.Select(r => Math.Max(1, r.Width)).ToList(), 20);
                    double gapThreshold = Math.Max(18.0, Math.Max(medianRunWidth * 0.75, medianGap * 3.0));
                    var groups = new List<List<TextRunModel>>();
                    var current = new List<TextRunModel> { runs[0] };
                    for (int i = 1; i < runs.Count; i++)
                    {
                        double gap = runs[i].X - (runs[i - 1].X + runs[i - 1].Width);
                        if (gap > gapThreshold)
                        {
                            groups.Add(current);
                            current = new List<TextRunModel>();
                        }

                        current.Add(runs[i]);
                    }
                    groups.Add(current);

                    if (groups.Count < 2)
                    {
                        cells.Add(BuildLineGeometryCell(line));
                        return cells;
                    }

                    foreach (var group in groups)
                        cells.Add(BuildRunGroupGeometryCell(group, sourceRuns));
                    return cells;
                }

                IList<ExperimentalGeometryCell> CollectPageGeometryCells(PageModel page, out int meaningfulLineCount)
                {
                    var cells = new List<ExperimentalGeometryCell>();
                    meaningfulLineCount = 0;
                    if (page == null || page.Blocks == null)
                        return cells;

                    foreach (var block in page.Blocks)
                    {
                        if (block == null || block.Lines == null)
                            continue;

                        foreach (var line in block.Lines)
                        {
                            if (line != null && !string.IsNullOrWhiteSpace(line.Text))
                                meaningfulLineCount++;
                            foreach (var cell in BuildLineGeometryCells(line))
                            {
                                if (!string.IsNullOrWhiteSpace(cell.Text))
                                    cells.Add(cell);
                            }
                        }
                    }

                    return cells;
                }

                IList<List<ExperimentalGeometryCell>> GroupGeometryRows(IList<ExperimentalGeometryCell> cells)
                {
                    var rowGroups = new List<List<ExperimentalGeometryCell>>();
                    if (cells == null || cells.Count == 0)
                        return rowGroups;

                    double medianHeight = MedianValue(cells.Select(c => c.Height).Where(h => h > 0).ToList(), 12);
                    double yTolerance = Math.Max(3.0, medianHeight * 0.70);
                    foreach (var cell in cells.OrderByDescending(c => c.Y + c.Height / 2.0).ThenBy(c => c.X))
                    {
                        double center = cell.Y + cell.Height / 2.0;
                        var row = rowGroups.FirstOrDefault(g => Math.Abs(g.Average(c => c.Y + c.Height / 2.0) - center) <= yTolerance);
                        if (row == null)
                        {
                            row = new List<ExperimentalGeometryCell>();
                            rowGroups.Add(row);
                        }

                        row.Add(cell);
                    }

                    return rowGroups
                        .Select(g => g.OrderBy(c => c.X).ToList())
                        .Where(g => g.Count >= 2)
                        .OrderByDescending(g => g.Average(c => c.Y + c.Height / 2.0))
                        .ToList();
                }

                double GeometryColumnTolerance(IList<ExperimentalGeometryCell> cells, double pageWidth)
                {
                    double safePageWidth = pageWidth > 0 ? pageWidth : 612;
                    double medianWidth = MedianValue((cells ?? new List<ExperimentalGeometryCell>()).Select(c => c.Width).Where(w => w > 0).ToList(), safePageWidth * 0.06);
                    return Math.Max(10.0, Math.Max(safePageWidth * 0.035, medianWidth * 0.60));
                }

                List<double> ClusterGeometryColumns(IList<ExperimentalGeometryCell> cells, double pageWidth)
                {
                    var anchors = new List<double>();
                    if (cells == null || cells.Count == 0)
                        return anchors;

                    double xTolerance = GeometryColumnTolerance(cells, pageWidth);
                    foreach (var cell in cells.OrderBy(c => c.X))
                    {
                        double start = cell.X;
                        double center = cell.X + cell.Width / 2.0;
                        int existing = -1;
                        for (int i = 0; i < anchors.Count; i++)
                        {
                            if (Math.Abs(anchors[i] - start) <= xTolerance ||
                                Math.Abs(anchors[i] - center) <= xTolerance)
                            {
                                existing = i;
                                break;
                            }
                        }

                        if (existing < 0)
                            anchors.Add(start);
                        else
                            anchors[existing] = (anchors[existing] + start) / 2.0;
                    }

                    return anchors.OrderBy(x => x).ToList();
                }

                IList<List<ExperimentalGeometryCell>> CopyRowRun(IList<List<ExperimentalGeometryCell>> rows, int startIndex, int count)
                {
                    return rows.Skip(startIndex).Take(count).Select(r => r.ToList()).ToList();
                }

                IList<List<List<ExperimentalGeometryCell>>> SplitCompactRowRuns(IList<List<ExperimentalGeometryCell>> rows, double pageHeight)
                {
                    var runs = new List<List<List<ExperimentalGeometryCell>>>();
                    if (rows == null || rows.Count == 0)
                        return runs;

                    double medianHeight = MedianValue(rows.SelectMany(r => r.Select(c => c.Height)).Where(h => h > 0).ToList(), 12);
                    double safePageHeight = pageHeight > 0 ? pageHeight : 792;
                    double gapThreshold = Math.Max(42.0, Math.Max(medianHeight * 4.5, safePageHeight * 0.055));
                    int start = 0;
                    for (int i = 1; i < rows.Count; i++)
                    {
                        double previousCenter = rows[i - 1].Average(c => c.Y + c.Height / 2.0);
                        double currentCenter = rows[i].Average(c => c.Y + c.Height / 2.0);
                        double gap = Math.Abs(previousCenter - currentCenter);
                        if (gap > gapThreshold)
                        {
                            if (i - start >= 3)
                                runs.Add(CopyRowRun(rows, start, i - start).ToList());
                            start = i;
                        }
                    }

                    if (rows.Count - start >= 3)
                        runs.Add(CopyRowRun(rows, start, rows.Count - start).ToList());

                    return runs;
                }

                double DistanceToColumn(ExperimentalGeometryCell cell, double anchor)
                {
                    if (cell == null)
                        return double.MaxValue;
                    double startDistance = Math.Abs(cell.X - anchor);
                    double centerDistance = Math.Abs((cell.X + cell.Width / 2.0) - anchor);
                    return Math.Min(startDistance, centerDistance);
                }

                int CalculateUsableTableWidthTwips(double pageWidthPoints)
                {
                    double safePageWidth = pageWidthPoints > 0 ? pageWidthPoints : 612;
                    double usablePoints = Math.Max(216, safePageWidth - 144);
                    return Math.Max(4320, (int)Math.Round(usablePoints * 20.0));
                }

                IList<int> NormalizeColumnWidthsTwips(IList<double> columnWidthsPoints, int tableWidthTwips)
                {
                    var widths = new List<int>();
                    if (columnWidthsPoints == null || columnWidthsPoints.Count == 0 || tableWidthTwips <= 0)
                        return widths;

                    var positiveWidths = columnWidthsPoints.Select(w => Math.Max(1.0, w)).ToList();
                    double total = positiveWidths.Sum();
                    int minWidth = Math.Min(MinimumGeometryCellWidthTwips, Math.Max(240, tableWidthTwips / positiveWidths.Count));
                    foreach (double width in positiveWidths)
                        widths.Add(Math.Max(minWidth, (int)Math.Round(width / total * tableWidthTwips)));

                    int sum = widths.Sum();
                    while (sum > tableWidthTwips)
                    {
                        int index = -1;
                        int widest = 0;
                        for (int i = 0; i < widths.Count; i++)
                        {
                            if (widths[i] > minWidth && widths[i] > widest)
                            {
                                widest = widths[i];
                                index = i;
                            }
                        }

                        if (index < 0)
                            break;
                        widths[index]--;
                        sum--;
                    }

                    int addIndex = 0;
                    while (sum < tableWidthTwips && widths.Count > 0)
                    {
                        widths[addIndex % widths.Count]++;
                        addIndex++;
                        sum++;
                    }

                    return widths;
                }

                IList<int> BuildColumnWidthsTwips(IList<double> columnStarts, IList<ExperimentalGeometryCell> cells, int tableWidthTwips)
                {
                    var widthsPoints = new List<double>();
                    if (columnStarts == null || columnStarts.Count == 0)
                        return widthsPoints.Select(w => (int)w).ToList();

                    double localRight = cells == null || cells.Count == 0
                        ? columnStarts.Max() + 60
                        : cells.Max(c => c.X + c.Width);
                    double fallbackWidth = MedianValue((cells ?? new List<ExperimentalGeometryCell>()).Select(c => c.Width).Where(w => w > 0).ToList(), 60);
                    for (int i = 0; i < columnStarts.Count; i++)
                    {
                        double next = i + 1 < columnStarts.Count ? columnStarts[i + 1] : localRight;
                        widthsPoints.Add(Math.Max(24.0, next - columnStarts[i]));
                    }

                    for (int i = 0; i < widthsPoints.Count; i++)
                    {
                        if (widthsPoints[i] <= 24.0)
                            widthsPoints[i] = Math.Max(24.0, fallbackWidth);
                    }

                    return NormalizeColumnWidthsTwips(widthsPoints, tableWidthTwips);
                }

                ExperimentalGeometryTable BuildRejectedGeometryCandidate(int pageIndex, IList<List<ExperimentalGeometryCell>> rowRun, string reason)
                {
                    return new ExperimentalGeometryTable
                    {
                        PageIndex = pageIndex,
                        RowCount = rowRun == null ? 0 : rowRun.Count,
                        RejectReason = reason,
                        ConfidenceScore = 0
                    };
                }

                bool TryBuildCoordinateTable(int pageIndex, IList<List<ExperimentalGeometryCell>> rowRun, double pageWidth, out ExperimentalGeometryTable table)
                {
                    table = null;
                    if (rowRun == null || rowRun.Count < 3)
                    {
                        table = BuildRejectedGeometryCandidate(pageIndex, rowRun, "RowsLessThan3");
                        return false;
                    }

                    var rowGaps = new List<double>();
                    for (int i = 1; i < rowRun.Count; i++)
                    {
                        double previousCenter = rowRun[i - 1].Average(c => c.Y + c.Height / 2.0);
                        double currentCenter = rowRun[i].Average(c => c.Y + c.Height / 2.0);
                        rowGaps.Add(Math.Abs(previousCenter - currentCenter));
                    }

                    double medianHeight = MedianValue(rowRun.SelectMany(r => r.Select(c => c.Height)).Where(h => h > 0).ToList(), 12);
                    double medianGap = MedianValue(rowGaps, medianHeight * 1.7);
                    double safePageWidth = pageWidth > 0 ? pageWidth : 612;
                    double verticalThreshold = Math.Max(56.0, medianHeight * 5.0);

                    var rowTexts = rowRun.Select(r => string.Join(" ", r.Select(c => c.Text ?? "").Where(t => !string.IsNullOrWhiteSpace(t)))).ToList();
                    if (rowTexts.Count(x => IsLongProseLine(x)) * 2 >= rowTexts.Count)
                    {
                        table = BuildRejectedGeometryCandidate(pageIndex, rowRun, "MostlyLongProse");
                        return false;
                    }

                    var allCells = rowRun.SelectMany(r => r).ToList();
                    if (allCells.Count < 6 || allCells.Count(c => IsLongProseLine(c.Text)) * 2 >= allCells.Count)
                    {
                        table = BuildRejectedGeometryCandidate(pageIndex, rowRun, "MostlyLongProse");
                        return false;
                    }

                    double xTolerance = GeometryColumnTolerance(allCells, safePageWidth);
                    int tableWidthTwips = CalculateUsableTableWidthTwips(safePageWidth);
                    var columnAnchors = ClusterGeometryColumns(allCells, safePageWidth);
                    var repeatedColumns = columnAnchors
                        .Select(anchor => new
                        {
                            X = anchor,
                            Count = rowRun.Count(row => row.Any(c => DistanceToColumn(c, anchor) <= xTolerance))
                        })
                        .Where(c => c.Count >= 1)
                        .OrderByDescending(c => c.Count)
                        .ThenBy(c => c.X)
                        .Take(6)
                        .OrderBy(c => c.X)
                        .ToList();
                    var columnWidthsTwips = BuildColumnWidthsTwips(repeatedColumns.Select(c => c.X).ToList(), allCells, tableWidthTwips);
                    if (repeatedColumns.Count < 2 || repeatedColumns.Count > 6)
                    {
                        table = BuildRejectedGeometryCandidate(pageIndex, rowRun, "ColumnsOutside2To6");
                        table.ColumnCount = repeatedColumns.Count;
                        return false;
                    }

                    var rows = new List<List<string>>();
                    var rawRows = new List<List<string>>();
                    var populatedCounts = new List<int>();
                    var alignmentScores = new List<double>();
                    foreach (var row in rowRun)
                    {
                        var values = Enumerable.Repeat("", repeatedColumns.Count).ToList();
                        var rawValues = Enumerable.Repeat("", repeatedColumns.Count).ToList();
                        foreach (var cell in row)
                        {
                            int columnIndex = -1;
                            double bestDistance = double.MaxValue;
                            for (int i = 0; i < repeatedColumns.Count; i++)
                            {
                                double distance = DistanceToColumn(cell, repeatedColumns[i].X);
                                if (distance <= xTolerance && distance < bestDistance)
                                {
                                    columnIndex = i;
                                    bestDistance = distance;
                                }
                            }

                            if (columnIndex < 0)
                                continue;

                            string cellText = (cell.Text ?? "").Trim();
                            string rawCellText = string.IsNullOrWhiteSpace(cell.RawText)
                                ? cellText
                                : cell.RawText.Trim();
                            if (cellText.Length == 0)
                                continue;
                            alignmentScores.Add(1.0 - Math.Min(1.0, bestDistance / Math.Max(1.0, xTolerance)));
                            values[columnIndex] = string.IsNullOrWhiteSpace(values[columnIndex])
                                ? cellText
                                : values[columnIndex] + " " + cellText;
                            rawValues[columnIndex] = string.IsNullOrWhiteSpace(rawValues[columnIndex])
                                ? rawCellText
                                : rawValues[columnIndex] + " " + rawCellText;
                        }

                        int populated = values.Count(v => !string.IsNullOrWhiteSpace(v));
                        populatedCounts.Add(populated);
                        if (populated >= 1)
                        {
                            rows.Add(values);
                            rawRows.Add(rawValues);
                        }
                    }

                    int multiColumnRows = populatedCounts.Count(c => c >= 2);
                    double averageColumnsPerRow = populatedCounts.Count == 0 ? 0 : populatedCounts.Average();
                    double columnAlignmentScore = alignmentScores.Count == 0 ? 0 : alignmentScores.Average();
                    double verticalSpacingScore = rowGaps.Count == 0 ? 0 : (double)rowGaps.Count(g => g <= Math.Max(verticalThreshold, medianGap * 2.4)) / rowGaps.Count;
                    double populatedRowScore = Math.Min(1.0, multiColumnRows / 3.0);
                    double sparseFillScore = repeatedColumns.Count == 0 ? 0 : Math.Min(1.0, averageColumnsPerRow / repeatedColumns.Count);
                    double confidence = (columnAlignmentScore * 0.35) +
                                        (verticalSpacingScore * 0.25) +
                                        (populatedRowScore * 0.25) +
                                        (sparseFillScore * 0.15);

                    table = new ExperimentalGeometryTable
                    {
                        PageIndex = pageIndex,
                        Rows = rows,
                        RawRows = rawRows,
                        UsedTextSequence = rows
                            .SelectMany(r => r)
                            .Select(NormalizeExperimentalTableLine)
                            .Where(t => t.Length > 0)
                            .ToList(),
                        ColumnWidthsTwips = columnWidthsTwips,
                        TableWidthTwips = tableWidthTwips,
                        IsRightToLeft = rows.Any(row => row.Any(cell => ShouldUseRtlParagraph(cell))),
                        ColumnCount = repeatedColumns.Count,
                        RowCount = rowRun.Count,
                        MultiColumnRowCount = multiColumnRows,
                        AverageColumnsPerRow = averageColumnsPerRow,
                        ColumnAlignmentScore = columnAlignmentScore,
                        VerticalSpacingScore = verticalSpacingScore,
                        ConfidenceScore = confidence
                    };

                    if (rows.Count < 3)
                    {
                        table.RejectReason = "RowsLessThan3";
                        return false;
                    }

                    if (multiColumnRows < 3)
                    {
                        table.RejectReason = "NotEnoughMultiColumnRows";
                        return false;
                    }

                    if (table.UsedTextSequence.Count < multiColumnRows * 2)
                    {
                        table.RejectReason = "SparseTextSequence";
                        return false;
                    }

                    if (confidence < 0.35)
                    {
                        table.RejectReason = "ConfidenceBelow0.35";
                        return false;
                    }

                    table.RejectReason = "";
                    return true;
                }

                IList<ExperimentalGeometryTable> DetectCoordinateTables(NativePdfLayoutResult layout, ExperimentalGeometryDiagnostics diagnostics)
                {
                    var tables = new List<ExperimentalGeometryTable>();
                    if (diagnostics == null)
                        diagnostics = new ExperimentalGeometryDiagnostics();
                    if (layout == null || layout.Pages == null)
                    {
                        diagnostics.SkipReason = "NotEnoughXClusters";
                        return tables;
                    }

                    bool sawEnoughXClusters = false;
                    bool sawEnoughMultiColumnRows = false;
                    bool sawEnoughConsecutiveRows = false;
                    for (int pageIndex = 0; pageIndex < layout.Pages.Count; pageIndex++)
                    {
                        var page = layout.Pages[pageIndex];
                        diagnostics.PagesScanned++;
                        int meaningfulLineCount;
                        var cells = CollectPageGeometryCells(page, out meaningfulLineCount);
                        diagnostics.LinesScanned += meaningfulLineCount;
                        if (cells.Count < 6)
                            continue;

                        var xClusters = ClusterGeometryColumns(cells, page == null ? 0 : page.Width);
                        diagnostics.XClusters += xClusters.Count;
                        if (xClusters.Count >= 2)
                            sawEnoughXClusters = true;

                        var rows = GroupGeometryRows(cells);
                        diagnostics.MultiColumnRows += rows.Count;
                        if (rows.Count >= 3)
                            sawEnoughMultiColumnRows = true;
                        if (rows.Count < 3)
                            continue;

                        foreach (var rowRun in SplitCompactRowRuns(rows, page == null ? 0 : page.Height))
                        {
                            if (rowRun.Count >= 3)
                                sawEnoughConsecutiveRows = true;
                            ExperimentalGeometryTable table;
                            diagnostics.CandidateTables++;
                            if (TryBuildCoordinateTable(pageIndex, rowRun, page == null ? 0 : page.Width, out table))
                            {
                                tables.Add(table);
                                diagnostics.AcceptedTables++;
                            }
                            else if (table != null)
                            {
                                diagnostics.RejectedCandidates.Add(table);
                            }
                        }
                    }

                    if (tables.Count == 0)
                    {
                        if (!sawEnoughXClusters)
                            diagnostics.SkipReason = "NotEnoughXClusters";
                        else if (!sawEnoughMultiColumnRows)
                            diagnostics.SkipReason = "NotEnoughMultiColumnRows";
                        else if (!sawEnoughConsecutiveRows)
                            diagnostics.SkipReason = "NotEnoughConsecutiveRows";
                        else
                            diagnostics.SkipReason = "LowConfidence";
                    }
                    else
                    {
                        diagnostics.SkipReason = "";
                    }

                    return tables;
                }

                string FormatCandidateScores(ExperimentalGeometryDiagnostics diagnostics)
                {
                    if (diagnostics == null || diagnostics.RejectedCandidates == null || diagnostics.RejectedCandidates.Count == 0)
                        return "none";

                    return string.Join(",",
                        diagnostics.RejectedCandidates
                            .OrderByDescending(c => c.ConfidenceScore)
                            .Take(5)
                            .Select(c => c.ConfidenceScore.ToString("0.00", System.Globalization.CultureInfo.InvariantCulture)));
                }

                string FormatCandidateRejectReasons(ExperimentalGeometryDiagnostics diagnostics)
                {
                    if (diagnostics == null || diagnostics.RejectedCandidates == null || diagnostics.RejectedCandidates.Count == 0)
                        return "none";

                    return string.Join(",",
                        diagnostics.RejectedCandidates
                            .OrderByDescending(c => c.ConfidenceScore)
                            .Take(5)
                            .Select(c => string.IsNullOrWhiteSpace(c.RejectReason) ? "LowConfidence" : c.RejectReason));
                }

                string FormatMaterializationRejectReasons(IList<string> reasons)
                {
                    if (reasons == null || reasons.Count == 0)
                        return "none";

                    return string.Join(",", reasons.Take(5));
                }

                string ShortUnsafeCellSample(string textValue)
                {
                    string sample = NormalizeExperimentalTableLine(textValue);
                    if (sample.Length <= 40)
                        return sample;
                    return sample.Substring(0, 40);
                }

                string FormatUnsafeCellSamples(IList<string> samples)
                {
                    if (samples == null || samples.Count == 0)
                        return "none";

                    return string.Join(" | ", samples.Take(3));
                }

                string FormatRepairCellSamples(IList<string> samples)
                {
                    if (samples == null || samples.Count == 0)
                        return "none";

                    return string.Join(" | ", samples.Take(3));
                }

                void AddUnsafeCellSample(IList<string> samples, string sample)
                {
                    if (samples == null || samples.Count >= 3 || string.IsNullOrWhiteSpace(sample))
                        return;
                    samples.Add(sample);
                }

                void AddRepairCellSample(IList<string> samples, string rawText, string repairedText)
                {
                    if (samples == null || samples.Count >= 3)
                        return;
                    string rawSample = ShortUnsafeCellSample(rawText);
                    string repairedSample = ShortUnsafeCellSample(repairedText);
                    if (string.IsNullOrWhiteSpace(rawSample) || string.IsNullOrWhiteSpace(repairedSample))
                        return;
                    samples.Add(rawSample + "=>" + repairedSample);
                }

                bool IsUnsafeRtlCellText(string textValue)
                {
                    if (string.IsNullOrWhiteSpace(textValue) || !RtlTextService.ContainsRtl(textValue))
                        return false;

                    if (RtlTextService.ContainsLikelyReversedRtlText(textValue))
                        return true;

                    if (tableTextQuality.IsLikelyVisualOrderLine(textValue))
                        return true;

                    var quality = tableTextQuality.Evaluate(textValue);
                    if (quality != null &&
                        (quality.NeedsRepair || quality.SuspiciousRtlLines > 0 || quality.LikelyReversedTokens > 0))
                        return true;

                    return tableTextQuality
                        .GetTokenScores(textValue)
                        .Any(score => score != null && score.IsRepairCandidate);
                }

                bool HasResidualVisualOrderMarker(string textValue)
                {
                    var markerTokens = NormalizeExperimentalTableLine(textValue)
                        .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                    foreach (string token in markerTokens)
                    {
                        string normalizedToken = NativeTextQualityValidator.NormalizeArabicToken(token);
                        if (string.Equals(normalizedToken, "\u0647\u067E", StringComparison.Ordinal) ||
                            string.Equals(normalizedToken, "\u062E\u0645", StringComparison.Ordinal))
                            return true;
                    }

                    return false;
                }

                bool IsStrictUnsafeRepairedRtlCellText(string textValue)
                {
                    if (string.IsNullOrWhiteSpace(textValue) || !RtlTextService.ContainsRtl(textValue))
                        return false;

                    if (IsUnsafeRtlCellText(textValue))
                        return true;

                    if (HasResidualVisualOrderMarker(textValue))
                        return true;

                    return tableTextQuality
                        .GetTokenScores(textValue)
                        .Any(score => score != null && (score.IsRepairCandidate || score.IsAmbiguousRepairCandidate));
                }

                bool TryGetSafeTableCellText(
                    string rawText,
                    string plainText,
                    out string safeText,
                    out bool checkedRtl,
                    out bool repairedRtl,
                    out bool stillUnsafe,
                    out string unsafeSample)
                {
                    unsafeSample = "";
                    checkedRtl = false;
                    repairedRtl = false;
                    stillUnsafe = false;
                    string rawCellText = RtlTextService.NormalizeExtractedText(rawText ?? "", RtlLanguage.Auto, DigitMode.PreserveOriginal).Trim();
                    safeText = RtlTextService.NormalizeExtractedText(plainText ?? "", RtlLanguage.Auto, DigitMode.PreserveOriginal).Trim();
                    if (safeText.Length == 0)
                        return true;

                    bool rawRtl = RtlTextService.ContainsRtl(rawCellText);
                    bool safeRtl = RtlTextService.ContainsRtl(safeText);
                    checkedRtl = rawRtl || safeRtl;
                    if (checkedRtl)
                    {
                        var repair = tableRtlRepair.RepairText(safeText, true);
                        safeText = RtlTextService.NormalizeExtractedText(repair.Text ?? safeText, RtlLanguage.Auto, DigitMode.PreserveOriginal).Trim();
                    }

                    if (IsStrictUnsafeRepairedRtlCellText(safeText))
                    {
                        stillUnsafe = checkedRtl;
                        unsafeSample = ShortUnsafeCellSample(safeText);
                        return false;
                    }

                    repairedRtl = checkedRtl &&
                                  IsUnsafeRtlCellText(rawCellText) &&
                                  !string.Equals(NormalizeExperimentalTableLine(rawCellText), NormalizeExperimentalTableLine(safeText), StringComparison.Ordinal);
                    return true;
                }

                bool TrySanitizeTableRows(
                    ExperimentalGeometryTable table,
                    out string reason,
                    out string unsafeSample,
                    ref int rtlCellsChecked,
                    ref int rtlCellsRepaired,
                    ref int rtlCellsStillUnsafe,
                    IList<string> repairSamples)
                {
                    reason = "";
                    unsafeSample = "";
                    if (table == null || table.Rows == null)
                        return true;

                    var safeRows = new List<List<string>>();
                    for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
                    {
                        var row = table.Rows[rowIndex];
                        var rawRow = table.RawRows != null && rowIndex < table.RawRows.Count ? table.RawRows[rowIndex] : row;
                        var safeRow = new List<string>();
                        int columnCount = row == null ? 0 : row.Count;
                        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++)
                        {
                            string cell = row[columnIndex];
                            string rawCell = rawRow != null && columnIndex < rawRow.Count ? rawRow[columnIndex] : cell;
                            string safeCell;
                            bool checkedRtl;
                            bool repairedRtl;
                            bool stillUnsafe;
                            if (!TryGetSafeTableCellText(rawCell, cell, out safeCell, out checkedRtl, out repairedRtl, out stillUnsafe, out unsafeSample))
                            {
                                if (stillUnsafe)
                                    rtlCellsStillUnsafe++;
                                reason = "UnsafeRtlCellText";
                                return false;
                            }
                            if (checkedRtl)
                                rtlCellsChecked++;
                            if (repairedRtl)
                            {
                                rtlCellsRepaired++;
                                AddRepairCellSample(repairSamples, rawCell, safeCell);
                                if (documentRtl)
                                {
                                    reason = "RepairedRtlCellText";
                                    unsafeSample = ShortUnsafeCellSample(rawCell);
                                    return false;
                                }
                            }
                            safeRow.Add(safeCell);
                        }
                        safeRows.Add(safeRow);
                    }

                    table.Rows = safeRows;
                    table.UsedTextSequence = safeRows
                        .SelectMany(r => r)
                        .Select(NormalizeExperimentalTableLine)
                        .Where(t => t.Length > 0)
                        .ToList();
                    table.IsRightToLeft = safeRows.Any(row => row.Any(cell => ShouldUseRtlParagraph(cell)));
                    return true;
                }

                bool CanMaterializeTable(
                    ExperimentalGeometryTable table,
                    out string reason,
                    out string unsafeSample,
                    ref int rtlCellsChecked,
                    ref int rtlCellsRepaired,
                    ref int rtlCellsStillUnsafe,
                    IList<string> repairSamples)
                {
                    reason = "";
                    unsafeSample = "";
                    if (table == null)
                    {
                        reason = "NullTable";
                        return false;
                    }

                    if (!TrySanitizeTableRows(table, out reason, out unsafeSample, ref rtlCellsChecked, ref rtlCellsRepaired, ref rtlCellsStillUnsafe, repairSamples))
                        return false;

                    if (table.Rows == null || table.Rows.Count < 3)
                    {
                        reason = "RowsLessThan3";
                        return false;
                    }

                    int columnCount = Math.Max(table.ColumnCount, table.Rows.Count == 0 ? 0 : table.Rows.Max(r => r == null ? 0 : r.Count));
                    if (columnCount < 2)
                    {
                        reason = "ColumnsLessThan2";
                        return false;
                    }

                    if (table.TableWidthTwips <= 0 ||
                        table.ColumnWidthsTwips == null ||
                        table.ColumnWidthsTwips.Count != columnCount ||
                        table.ColumnWidthsTwips.Any(w => w <= 0))
                    {
                        reason = "BadSizing";
                        return false;
                    }

                    int widthSum = table.ColumnWidthsTwips.Sum();
                    if (Math.Abs(widthSum - table.TableWidthTwips) > Math.Max(2, table.ColumnWidthsTwips.Count))
                    {
                        reason = "BadSizing";
                        return false;
                    }

                    if (table.Rows.Count(row => row != null && row.Count(cell => !string.IsNullOrWhiteSpace(cell)) >= 2) < 3)
                    {
                        reason = "NotEnoughMultiColumnRows";
                        return false;
                    }

                    return true;
                }

                Table BuildDirectTextTable(ExperimentalGeometryTable geometryTable, ref int rtlParagraphCount, ref int ltrParagraphCount)
                {
                    var rows = geometryTable == null ? new List<List<string>>() : geometryTable.Rows;
                    int columnCount = Math.Max(geometryTable == null ? 0 : geometryTable.ColumnCount, rows.Count == 0 ? 0 : rows.Max(x => x.Count));
                    var columnWidths = geometryTable == null || geometryTable.ColumnWidthsTwips == null
                        ? new List<int>()
                        : geometryTable.ColumnWidthsTwips.ToList();
                    if (columnWidths.Count != columnCount || columnWidths.Sum() <= 0)
                        columnWidths = NormalizeColumnWidthsTwips(Enumerable.Repeat(1.0, Math.Max(1, columnCount)).ToList(), geometryTable == null ? 9360 : geometryTable.TableWidthTwips).ToList();
                    int tableWidth = geometryTable == null || geometryTable.TableWidthTwips <= 0 ? columnWidths.Sum() : geometryTable.TableWidthTwips;

                    var table = new Table();
                    table.AppendChild(new TableProperties(
                        new TableWidth { Width = tableWidth.ToString(System.Globalization.CultureInfo.InvariantCulture), Type = TableWidthUnitValues.Dxa },
                        geometryTable != null && geometryTable.IsRightToLeft
                            ? new TableJustification { Val = TableRowAlignmentValues.Right }
                            : new TableJustification { Val = TableRowAlignmentValues.Left },
                        new TableBorders(
                            new TopBorder { Val = BorderValues.Single, Size = 4U },
                            new LeftBorder { Val = BorderValues.Single, Size = 4U },
                            new BottomBorder { Val = BorderValues.Single, Size = 4U },
                            new RightBorder { Val = BorderValues.Single, Size = 4U },
                            new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4U },
                            new InsideVerticalBorder { Val = BorderValues.Single, Size = 4U }),
                        new TableLayout { Type = TableLayoutValues.Fixed },
                        new TableCellMarginDefault(
                            new TopMargin { Width = "40", Type = TableWidthUnitValues.Dxa },
                            new TableCellLeftMargin { Width = 60, Type = TableWidthValues.Dxa },
                            new BottomMargin { Width = "40", Type = TableWidthUnitValues.Dxa },
                            new TableCellRightMargin { Width = 60, Type = TableWidthValues.Dxa })));

                    var grid = new TableGrid();
                    for (int i = 0; i < columnCount; i++)
                        grid.Append(new GridColumn { Width = columnWidths[Math.Min(i, columnWidths.Count - 1)].ToString(System.Globalization.CultureInfo.InvariantCulture) });
                    table.Append(grid);

                    foreach (var row in rows)
                    {
                        var tableRow = new TableRow();
                        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++)
                        {
                            string cellText = row != null && columnIndex < row.Count ? row[columnIndex] : "";
                            bool cellRtl = ShouldUseRtlParagraph(cellText);
                            var cell = new TableCell();
                            int cellWidth = columnWidths[Math.Min(columnIndex, columnWidths.Count - 1)];
                            cell.Append(new TableCellProperties(new TableCellWidth
                            {
                                Width = cellWidth.ToString(System.Globalization.CultureInfo.InvariantCulture),
                                Type = TableWidthUnitValues.Dxa
                            }));
                            cell.Append(BuildDirectTextParagraph(cellText, cellRtl, GeometryTableFontHalfPoints.ToString(System.Globalization.CultureInfo.InvariantCulture), "0"));
                            tableRow.Append(cell);
                            if (cellRtl)
                                rtlParagraphCount++;
                            else
                                ltrParagraphCount++;
                        }

                        table.Append(tableRow);
                    }

                    return table;
                }

                void AppendDirectTextParagraph(
                    Body body,
                    string line,
                    ref bool wroteParagraph,
                    ref bool pendingBlankParagraph,
                    ref int rtlParagraphCount,
                    ref int ltrParagraphCount)
                {
                    if (pendingBlankParagraph)
                    {
                        body.Append(BuildDirectTextParagraph("", false));
                        pendingBlankParagraph = false;
                    }

                    bool paragraphRtl = ShouldUseRtlParagraph(line);
                    body.Append(BuildDirectTextParagraph(line, paragraphRtl));
                    if (paragraphRtl)
                        rtlParagraphCount++;
                    else
                        ltrParagraphCount++;
                    wroteParagraph = true;
                }

                bool TryMatchTableAt(IList<string> lines, int startIndex, ExperimentalGeometryTable table, out int nextIndex)
                {
                    nextIndex = startIndex;
                    if (lines == null || table == null || table.UsedTextSequence == null || table.UsedTextSequence.Count == 0)
                        return false;

                    int index = startIndex;
                    foreach (string expected in table.UsedTextSequence)
                    {
                        if (index >= lines.Count)
                            return false;

                        string actual = NormalizeExperimentalTableLine(lines[index]);
                        if (!string.Equals(actual, expected, StringComparison.Ordinal))
                            return false;

                        index++;
                    }

                    nextIndex = index;
                    return true;
                }

                bool IsTableStartLine(string line, ExperimentalGeometryTable table)
                {
                    if (table == null || table.UsedTextSequence == null || table.UsedTextSequence.Count == 0)
                        return false;
                    string actual = NormalizeExperimentalTableLine(line);
                    return actual.Length > 0 &&
                           string.Equals(actual, table.UsedTextSequence.FirstOrDefault(), StringComparison.Ordinal);
                }

                bool TryAppendMaterializedTable(
                    Body body,
                    ExperimentalGeometryTable table,
                    ref bool wroteParagraph,
                    ref bool pendingBlankParagraph,
                    ref int rtlParagraphCount,
                    ref int ltrParagraphCount,
                    ref int tableCount,
                    ref int totalTableRows,
                    ref int tableColumnCount,
                    ref int materializationFailed,
                    IList<string> materializationRejectReasons,
                    IList<string> unsafeCellSampleLog,
                    ref int rtlCellsChecked,
                    ref int rtlCellsRepaired,
                    ref int rtlCellsStillUnsafe,
                    IList<string> repairSamples)
                {
                    string reason;
                    string unsafeSample;
                    if (!CanMaterializeTable(table, out reason, out unsafeSample, ref rtlCellsChecked, ref rtlCellsRepaired, ref rtlCellsStillUnsafe, repairSamples))
                    {
                        materializationFailed++;
                        if (materializationRejectReasons != null)
                            materializationRejectReasons.Add(reason);
                        if (string.Equals(reason, "UnsafeRtlCellText", StringComparison.Ordinal))
                            AddUnsafeCellSample(unsafeCellSampleLog, unsafeSample);
                        return false;
                    }

                    try
                    {
                        if (pendingBlankParagraph)
                        {
                            body.Append(BuildDirectTextParagraph("", false));
                            pendingBlankParagraph = false;
                        }

                        body.Append(BuildDirectTextTable(table, ref rtlParagraphCount, ref ltrParagraphCount));
                        tableCount++;
                        totalTableRows += table.Rows.Count;
                        tableColumnCount = Math.Max(tableColumnCount, Math.Max(table.ColumnCount, table.Rows.Max(row => row == null ? 0 : row.Count)));
                        wroteParagraph = true;
                        return true;
                    }
                    catch
                    {
                        materializationFailed++;
                        if (materializationRejectReasons != null)
                            materializationRejectReasons.Add("AppendFailed");
                        return false;
                    }
                }

                void AppendCleanedFallbackLines(
                    Body body,
                    IList<string> lines,
                    IList<ExperimentalGeometryTable> pageTables,
                    ref bool wroteParagraph,
                    ref bool pendingBlankParagraph,
                    ref int rtlParagraphCount,
                    ref int ltrParagraphCount,
                    ref int tableCount,
                    ref int totalTableRows,
                    ref int tableColumnCount,
                    ref int materializationFailed,
                    IList<string> materializationRejectReasons,
                    IList<string> unsafeCellSampleLog,
                    ref int rtlCellsChecked,
                    ref int rtlCellsRepaired,
                    ref int rtlCellsStillUnsafe,
                    IList<string> repairSamples)
                {
                    var remainingTables = pageTables == null
                        ? new List<ExperimentalGeometryTable>()
                        : pageTables.ToList();
                    var looseSkipLines = new Dictionary<string, int>(StringComparer.Ordinal);

                    void AddLooseSkipLines(ExperimentalGeometryTable table)
                    {
                        if (table == null || table.UsedTextSequence == null)
                            return;
                        foreach (string key in table.UsedTextSequence.Where(t => !string.IsNullOrWhiteSpace(t)))
                        {
                            int count;
                            looseSkipLines.TryGetValue(key, out count);
                            looseSkipLines[key] = count + 1;
                        }
                    }

                    bool ConsumeLooseSkipLine(string line)
                    {
                        string key = NormalizeExperimentalTableLine(line);
                        if (key.Length == 0)
                            return false;
                        int count;
                        if (!looseSkipLines.TryGetValue(key, out count) || count <= 0)
                            return false;
                        if (count == 1)
                            looseSkipLines.Remove(key);
                        else
                            looseSkipLines[key] = count - 1;
                        return true;
                    }

                    bool HasTableStartLine(IList<string> sourceLines, ExperimentalGeometryTable table)
                    {
                        return sourceLines != null && sourceLines.Any(line => IsTableStartLine(line, table));
                    }

                    foreach (var table in remainingTables.ToList())
                    {
                        if (HasTableStartLine(lines, table))
                            continue;

                        if (TryAppendMaterializedTable(
                            body,
                            table,
                            ref wroteParagraph,
                            ref pendingBlankParagraph,
                            ref rtlParagraphCount,
                            ref ltrParagraphCount,
                            ref tableCount,
                            ref totalTableRows,
                            ref tableColumnCount,
                            ref materializationFailed,
                            materializationRejectReasons,
                            unsafeCellSampleLog,
                            ref rtlCellsChecked,
                            ref rtlCellsRepaired,
                            ref rtlCellsStillUnsafe,
                            repairSamples))
                            AddLooseSkipLines(table);
                        remainingTables.Remove(table);
                    }

                    int index = 0;
                    while (index < lines.Count)
                    {
                        ct.ThrowIfCancellationRequested();
                        string line = lines[index];
                        if (string.IsNullOrWhiteSpace(line))
                        {
                            pendingBlankParagraph = wroteParagraph;
                            index++;
                            continue;
                        }

                        var block = new List<string>();
                        while (index < lines.Count && !string.IsNullOrWhiteSpace(lines[index]))
                        {
                            block.Add(lines[index]);
                            index++;
                        }

                        int blockIndex = 0;
                        while (blockIndex < block.Count)
                        {
                            if (ConsumeLooseSkipLine(block[blockIndex]))
                            {
                                blockIndex++;
                                continue;
                            }

                            ExperimentalGeometryTable matchedTable = null;
                            int nextBlockIndex = blockIndex;
                            bool exactMatch = false;
                            foreach (var table in remainingTables)
                            {
                                if (TryMatchTableAt(block, blockIndex, table, out nextBlockIndex))
                                {
                                    matchedTable = table;
                                    exactMatch = true;
                                    break;
                                }

                                if (IsTableStartLine(block[blockIndex], table))
                                {
                                    matchedTable = table;
                                    break;
                                }
                            }

                            if (matchedTable != null)
                            {
                                remainingTables.Remove(matchedTable);
                                if (TryAppendMaterializedTable(
                                    body,
                                    matchedTable,
                                    ref wroteParagraph,
                                    ref pendingBlankParagraph,
                                    ref rtlParagraphCount,
                                    ref ltrParagraphCount,
                                    ref tableCount,
                                    ref totalTableRows,
                                    ref tableColumnCount,
                                    ref materializationFailed,
                                    materializationRejectReasons,
                                    unsafeCellSampleLog,
                                    ref rtlCellsChecked,
                                    ref rtlCellsRepaired,
                                    ref rtlCellsStillUnsafe,
                                    repairSamples))
                                {
                                    if (exactMatch)
                                        blockIndex = nextBlockIndex;
                                    else
                                    {
                                        AddLooseSkipLines(matchedTable);
                                        ConsumeLooseSkipLine(block[blockIndex]);
                                        blockIndex++;
                                    }
                                    continue;
                                }
                            }

                            AppendDirectTextParagraph(
                                body,
                                block[blockIndex],
                                ref wroteParagraph,
                                ref pendingBlankParagraph,
                                ref rtlParagraphCount,
                                ref ltrParagraphCount);
                            blockIndex++;
                        }
                    }
                }

                Dictionary<int, int> BuildContentOrdinals(IList<string> lines, out int contentCount)
                {
                    var ordinals = new Dictionary<int, int>();
                    contentCount = 0;
                    for (int i = 0; i < lines.Count; i++)
                    {
                        if (string.IsNullOrWhiteSpace(lines[i]))
                            continue;
                        ordinals[i] = contentCount;
                        contentCount++;
                    }
                    return ordinals;
                }

                string normalized = (text ?? "").Replace("\r\n", "\n").Replace('\r', '\n');
                var pages = new List<List<string>>();
                var currentPage = new List<string>();
                bool sawPageMarker = false;
                foreach (string rawLine in normalized.Split('\n'))
                {
                    string line = (rawLine ?? "").TrimEnd();
                    if (IsPageMarker(line))
                    {
                        if (sawPageMarker || currentPage.Any(x => !string.IsNullOrWhiteSpace(x)))
                            pages.Add(currentPage);
                        currentPage = new List<string>();
                        sawPageMarker = true;
                        continue;
                    }

                    currentPage.Add(line);
                }

                if (sawPageMarker || currentPage.Count > 0)
                    pages.Add(currentPage);
                if (pages.Count == 0)
                    pages.Add(new List<string>());

                var repeatedBoundaryLines = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                if (pages.Count >= 3)
                {
                    var repeatedCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                    foreach (var page in pages)
                    {
                        int contentCount;
                        var ordinals = BuildContentOrdinals(page, out contentCount);
                        var seenOnPage = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        foreach (var item in ordinals)
                        {
                            string trimmed = page[item.Key].Trim();
                            if (!IsNearBoundary(item.Value, contentCount) || !IsShortBoundaryCandidate(trimmed))
                                continue;

                            string key = NormalizeBoundaryLine(trimmed);
                            if (key.Length == 0 || !seenOnPage.Add(key))
                                continue;

                            int count;
                            repeatedCounts.TryGetValue(key, out count);
                            repeatedCounts[key] = count + 1;
                        }
                    }

                    int repeatedThreshold = Math.Max(3, (pages.Count + 1) / 2);
                    foreach (var item in repeatedCounts)
                    {
                        if (item.Value >= repeatedThreshold)
                            repeatedBoundaryLines.Add(item.Key);
                    }
                }

                int removedRepeatedLines = 0;
                int removedPageNumbers = 0;
                int rtlParagraphs = 0;
                int ltrParagraphs = 0;
                int tablesDetected = 0;
                int tableRowsWritten = 0;
                int tableColumnsWritten = 0;
                int tableMaterializationFailed = 0;
                int geometryRtlCellsChecked = 0;
                int geometryRtlCellsRepaired = 0;
                int geometryRtlCellsStillUnsafe = 0;
                var tableMaterializationRejectReasons = new List<string>();
                var unsafeCellSamples = new List<string>();
                var repairCellSamples = new List<string>();
                var experimentalTablesByPage = new Dictionary<int, List<ExperimentalGeometryTable>>();
                var geometryDiagnostics = new ExperimentalGeometryDiagnostics();
                if (enableExperimentalTableReconstruction)
                {
                    foreach (var table in DetectCoordinateTables(nativeLayout, geometryDiagnostics))
                    {
                        List<ExperimentalGeometryTable> pageTables;
                        if (!experimentalTablesByPage.TryGetValue(table.PageIndex, out pageTables))
                        {
                            pageTables = new List<ExperimentalGeometryTable>();
                            experimentalTablesByPage[table.PageIndex] = pageTables;
                        }

                        pageTables.Add(table);
                    }
                }

                using (var document = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document))
                {
                    var main = document.AddMainDocumentPart();
                    main.Document = new Document(new Body());
                    var body = main.Document.Body;
                    bool wroteParagraph = false;
                    bool pendingBlankParagraph = false;

                    for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++)
                    {
                        var page = pages[pageIndex];
                        int contentCount;
                        var ordinals = BuildContentOrdinals(page, out contentCount);
                        if (preservePageBreaks && pageIndex > 0 && wroteParagraph)
                            body.Append(new Paragraph(new Run(new Break { Type = BreakValues.Page })));

                        var cleanedLines = new List<string>();
                        for (int lineIndex = 0; lineIndex < page.Count; lineIndex++)
                        {
                            ct.ThrowIfCancellationRequested();
                            string line = page[lineIndex];
                            string trimmed = line.Trim();
                            int contentIndex;
                            bool hasContentIndex = ordinals.TryGetValue(lineIndex, out contentIndex);
                            bool nearBoundary = hasContentIndex && IsNearBoundary(contentIndex, contentCount);

                            if (preservePageBreaks && nearBoundary)
                            {
                                int pageNumber;
                                if (TryParseStandalonePageNumber(trimmed, out pageNumber) && pageNumber <= pages.Count + 1)
                                {
                                    removedPageNumbers++;
                                    continue;
                                }
                            }

                            if (nearBoundary &&
                                IsShortBoundaryCandidate(trimmed) &&
                                repeatedBoundaryLines.Contains(NormalizeBoundaryLine(trimmed)))
                            {
                                removedRepeatedLines++;
                                continue;
                            }

                            cleanedLines.Add(line);
                        }

                        List<ExperimentalGeometryTable> pageTables;
                        experimentalTablesByPage.TryGetValue(pageIndex, out pageTables);
                        AppendCleanedFallbackLines(
                            body,
                            cleanedLines,
                            pageTables,
                            ref wroteParagraph,
                            ref pendingBlankParagraph,
                            ref rtlParagraphs,
                            ref ltrParagraphs,
                            ref tablesDetected,
                            ref tableRowsWritten,
                            ref tableColumnsWritten,
                            ref tableMaterializationFailed,
                            tableMaterializationRejectReasons,
                            unsafeCellSamples,
                            ref geometryRtlCellsChecked,
                            ref geometryRtlCellsRepaired,
                            ref geometryRtlCellsStillUnsafe,
                            repairCellSamples);
                        pendingBlankParagraph = false;
                    }

                    if (enableExperimentalTableReconstruction)
                    {
                        foreach (var extraPage in experimentalTablesByPage.Where(item => item.Key >= pages.Count).OrderBy(item => item.Key))
                        {
                            if (preservePageBreaks && wroteParagraph)
                                body.Append(new Paragraph(new Run(new Break { Type = BreakValues.Page })));

                            AppendCleanedFallbackLines(
                                body,
                                new List<string>(),
                                extraPage.Value,
                                ref wroteParagraph,
                                ref pendingBlankParagraph,
                                ref rtlParagraphs,
                                ref ltrParagraphs,
                                ref tablesDetected,
                                ref tableRowsWritten,
                                ref tableColumnsWritten,
                                ref tableMaterializationFailed,
                                tableMaterializationRejectReasons,
                                unsafeCellSamples,
                                ref geometryRtlCellsChecked,
                                ref geometryRtlCellsRepaired,
                                ref geometryRtlCellsStillUnsafe,
                                repairCellSamples);
                            pendingBlankParagraph = false;
                        }
                    }

                    if (!wroteParagraph)
                        body.Append(BuildDirectTextParagraph("", false));

                    main.Document.Save();
                }
                if (enableExperimentalTableReconstruction && tablesDetected == 0 && string.IsNullOrWhiteSpace(geometryDiagnostics.SkipReason))
                    geometryDiagnostics.SkipReason = "LowConfidence";

                return new DirectTextWordSaveResult
                {
                    RemovedRepeatedLines = removedRepeatedLines,
                    RemovedPageNumbers = removedPageNumbers,
                    RtlParagraphs = rtlParagraphs,
                    LtrParagraphs = ltrParagraphs,
                    TablesDetected = tablesDetected,
                    TableRows = tableRowsWritten,
                    TableColumns = tableColumnsWritten,
                    GeometryPagesScanned = geometryDiagnostics.PagesScanned,
                    GeometryLinesScanned = geometryDiagnostics.LinesScanned,
                    GeometryXClusters = geometryDiagnostics.XClusters,
                    GeometryMultiColumnRows = geometryDiagnostics.MultiColumnRows,
                    GeometryCandidateTables = geometryDiagnostics.CandidateTables,
                    GeometryAcceptedTables = geometryDiagnostics.AcceptedTables,
                    GeometryWrittenTables = tablesDetected,
                    GeometryTableMaterializationFailed = tableMaterializationFailed,
                    GeometryRtlCellsChecked = geometryRtlCellsChecked,
                    GeometryRtlCellsRepaired = geometryRtlCellsRepaired,
                    GeometryRtlCellsStillUnsafe = geometryRtlCellsStillUnsafe,
                    GeometryTablesSkippedRepairedRtl = tableMaterializationRejectReasons.Count(reason => string.Equals(reason, "RepairedRtlCellText", StringComparison.Ordinal)),
                    GeometryTablesSkippedUnsafeText = tableMaterializationRejectReasons.Count(reason => string.Equals(reason, "UnsafeRtlCellText", StringComparison.Ordinal)),
                    GeometryTablesSkippedBadSizing = tableMaterializationRejectReasons.Count(reason => string.Equals(reason, "BadSizing", StringComparison.Ordinal)),
                    GeometryTableWidthMode = enableExperimentalTableReconstruction ? "FixedPageWidth" : "",
                    GeometryTableCellWidthMode = enableExperimentalTableReconstruction ? "FromLocalGeometry" : "",
                    GeometryTableFontSize = enableExperimentalTableReconstruction ? "9pt" : "",
                    GeometryUnsafeCellSamples = enableExperimentalTableReconstruction ? FormatUnsafeCellSamples(unsafeCellSamples) : "",
                    GeometryRtlCellRepairSamples = enableExperimentalTableReconstruction ? FormatRepairCellSamples(repairCellSamples) : "",
                    GeometryTableMaterializationRejectReasons = FormatMaterializationRejectReasons(tableMaterializationRejectReasons),
                    GeometryCandidateTopScores = FormatCandidateScores(geometryDiagnostics),
                    GeometryCandidateRejectReasons = FormatCandidateRejectReasons(geometryDiagnostics),
                    GeometrySkipReason = string.IsNullOrWhiteSpace(geometryDiagnostics.SkipReason) ? "LowConfidence" : geometryDiagnostics.SkipReason
                };
            }, ct);
        }

        private static Paragraph BuildDirectTextParagraph(string text, bool rtl)
        {
            return BuildDirectTextParagraph(text, rtl, "22", "80");
        }

        private static Paragraph BuildDirectTextParagraph(string text, bool rtl, string fontHalfPoints, string spacingAfter)
        {
            var paragraph = new Paragraph();
            var paragraphProperties = new ParagraphProperties();
            if (rtl)
                paragraphProperties.Append(new BiDi());
            paragraphProperties.Append(new SpacingBetweenLines
            {
                Before = "0",
                After = string.IsNullOrWhiteSpace(spacingAfter) ? "80" : spacingAfter,
                Line = "240",
                LineRule = LineSpacingRuleValues.Auto
            });
            if (rtl)
            {
                paragraphProperties.Append(new Justification { Val = JustificationValues.Right });
                paragraphProperties.Append(new ParagraphMarkRunProperties(new RightToLeftText()));
            }
            else
            {
                paragraphProperties.Append(new Justification { Val = JustificationValues.Left });
            }
            paragraph.ParagraphProperties = paragraphProperties;

            var runProperties = new RunProperties();
            string size = string.IsNullOrWhiteSpace(fontHalfPoints) ? "22" : fontHalfPoints;
            runProperties.Append(new RunFonts { Ascii = "Calibri", HighAnsi = "Calibri", ComplexScript = "Arial" });
            runProperties.Append(new FontSize { Val = size });
            runProperties.Append(new FontSizeComplexScript { Val = size });
            if (rtl)
                runProperties.Append(new RightToLeftText());

            var run = new Run();
            run.RunProperties = runProperties;
            run.Append(new Text(text ?? "") { Space = SpaceProcessingModeValues.Preserve });
            paragraph.Append(run);
            return paragraph;
        }

        private static void ValidateDocx(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
                throw new IOException("Word export failed because no DOCX file was created.");

            var info = new FileInfo(path);
            if (info.Length == 0)
                throw new IOException("Word export failed because the DOCX file is empty.");

            using (var document = WordprocessingDocument.Open(path, false))
            {
                if (document.MainDocumentPart == null || document.MainDocumentPart.Document == null)
                    throw new IOException("Word export failed because the DOCX document body is missing.");

                var validator = new OpenXmlValidator();
                var firstErrors = validator.Validate(document).Take(5).ToList();
                if (firstErrors.Count > 0)
                {
                    string details = string.Join("; ", firstErrors.Select(x => x.Description));
                    throw new IOException("Word export produced an invalid DOCX file: " + details);
                }
            }
        }

        private static void TryDeleteFile(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return;
            try
            {
                if (File.Exists(path))
                    File.Delete(path);
            }
            catch (Exception ex)
            {
                LoggingService.Warning("Could not delete temporary file: " + ex.Message);
            }
        }

        private static void CleanupLayoutTemp(ConversionResult result)
        {
            if (result == null || result.PaddleLayout == null || string.IsNullOrWhiteSpace(result.PaddleLayout.TempDirectory))
                return;

            string dir = result.PaddleLayout.TempDirectory;
            try
            {
                if (Directory.Exists(dir) && dir.StartsWith(Path.GetTempPath(), StringComparison.OrdinalIgnoreCase))
                    Directory.Delete(dir, true);
                result.PaddleLayout = null;
            }
            catch (Exception ex)
            {
                LoggingService.Warning("Could not clean PaddleOCR temporary files: " + ex.Message);
            }
        }

        private void EnsureWritableFolder(string folder)
        {
            if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder))
                throw new IOException("The selected output folder does not exist.");

            string probe = Path.Combine(folder, ".pdf_to_word_write_test_" + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                File.WriteAllText(probe, "test");
            }
            catch (Exception ex)
            {
                throw new IOException("The selected output folder is not writable.", ex);
            }
            finally
            {
                try { if (File.Exists(probe)) File.Delete(probe); }
                catch (Exception ex) { LoggingService.Warning("Could not remove write-test file: " + ex.Message); }
            }
        }

        private void ShowFriendlyError(string title, Exception ex, string statusPrefix)
        {
            LoggingService.Error(title, ex);
            string message = FriendlyErrorMessage(ex);
            Stat(statusPrefix + ": " + message, true);
            if (!SuppressErrorDialogs)
                MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Error);
        }

        public string GetFriendlyErrorMessageForTest(Exception ex)
        {
            return FriendlyErrorMessage(ex);
        }

        private string FriendlyErrorMessage(Exception ex)
        {
            if (ex == null) return "An unexpected error occurred.";
            string message = ex.Message ?? "";
            Exception root = GetRootException(ex);
            string rootMessage = root == null ? "" : (root.Message ?? "");
            string lower = (message + " " + rootMessage).ToLowerInvariant();

            if (lower.Contains("native layout") ||
                lower.Contains("native pdf layout") ||
                lower.Contains("native rtl text extraction") ||
                lower.Contains("quality validation") ||
                lower.Contains("pdfpig"))
                return string.IsNullOrWhiteSpace(message) ? "Native layout extraction failed." : message;

            if (ex is OcrException)
            {
                if (lower.Contains("pus.traineddata"))
                    return "Pashto OCR data is missing. Please install pus.traineddata in the tessdata folder.";
                if (lower.Contains("fas.traineddata"))
                    return "Dari/Persian OCR data is missing. Please install fas.traineddata in the tessdata folder.";
                if (lower.Contains("eng.traineddata"))
                    return "English OCR data is missing. Please install eng.traineddata in the tessdata folder.";
                return message;
            }

            if (ex is PdfProcessingException || lower.Contains("encrypted") || lower.Contains("damaged"))
                return "Could not read this PDF. It may be encrypted or damaged.";

            if (lower.Contains("open or locked") ||
                lower.Contains("being used by another process") ||
                lower.Contains("process cannot access"))
                return "Output file is open or locked. Close it and try again.";

            if (lower.Contains("not writable") || lower.Contains("access") || lower.Contains("permission"))
                return "The selected output folder is not writable.";

            if (lower.Contains("word") || lower.Contains("openxml") || lower.Contains("docx"))
                return "Word export failed. Please choose another output folder and try again.";

            return string.IsNullOrWhiteSpace(message) ? "An unexpected error occurred." : message;
        }

        private void SaveSettings()
        {
            if (_settings == null) return;
            _settings.LastOutputFolder = OutputFolder;
            _settings.DefaultDocumentLanguage = SelectedDocumentLanguage;
            _settings.DefaultOcrLanguage = SelectedDocumentLanguage;
            _settings.AutoDetectLanguage = AutoDetect;
            _settings.UseSmartDetection = SmartDetect;
            _settings.TesseractDataPath = TessPath;
            _settings.RenderDpi = SelectedDpi;
            _settings.ForceRtl = false;
            _settings.PreservePageBreaks = PreservePageBreaks;
            _settings.StrictRtlValidation = StrictRtlValidation;
            _settings.EnableExperimentalTableReconstruction = EnableExperimentalTableReconstruction;
            _settings.DigitMode = SelectedDigitMode;
            _settings.DefaultConversionProfile = "AutoDetect";
            _settings.DefaultConversionMode = SelectedMode == null ? ConversionMode.AutoSmart.ToString() : SelectedMode.Mode.ToString();
            _settings.ThemeMode = SelectedThemeMode;
            try { AppSettingsManager.Save(_settings); }
            catch (Exception ex) { LoggingService.Warning("Config save error: " + ex.Message); }
        }

        private void ApplySelectedTheme()
        {
            ThemeMode mode;
            if (!Enum.TryParse(SelectedThemeMode, true, out mode))
                mode = ThemeMode.Light;
            ThemeService.ApplyTheme(mode, "#2563EB", false);
        }

        private ConversionProfileOption BuildAutoProfile()
        {
            return new ConversionProfileOption { Mode = ConversionProfileMode.AutoDetect, Name = "Auto Detect", Description = "Choose the safest available workflow for the PDF." };
        }

        private ConversionMode ResolveConversionMode()
        {
            if (SelectedMode != null)
                return SelectedMode.Mode;
            return ConversionMode.AutoSmart;
        }

        private bool ShouldShowDpiControls()
        {
            var mode = ResolveConversionMode();
            if (mode == ConversionMode.OcrScannedPdf ||
                mode == ConversionMode.DariPashtoOcrEditable ||
                mode == ConversionMode.LocalAiPaddleOcrLayout)
                return true;

            if (mode == ConversionMode.AutoSmart)
                return HasFile && !SourceHasSelectableTextHint;

            return false;
        }

        private ConversionProfileOption FindProfile(string name)
        {
            if (string.IsNullOrWhiteSpace(name) || ConversionProfiles == null) return null;
            string normalized = NormalizeSettingKey(name);
            return ConversionProfiles.FirstOrDefault(x =>
                string.Equals(x.Mode.ToString(), name, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(NormalizeSettingKey(x.Name), normalized, StringComparison.OrdinalIgnoreCase));
        }

        private ConversionModeOption FindMode(string name)
        {
            if (string.IsNullOrWhiteSpace(name) || ConversionModes == null) return null;
            return ConversionModes.FirstOrDefault(x =>
                string.Equals(x.Name, name, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(x.Mode.ToString(), name, StringComparison.OrdinalIgnoreCase));
        }

        private static string NormalizeSettingKey(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return "";
            return new string(value.Where(char.IsLetterOrDigit).ToArray()).ToLowerInvariant();
        }

        private static string NormLang(string value)
        {
            return OcrLanguageMapper.NormalizeDisplayLanguage(value);
        }

        private static string NormalizeVisibleDocumentLanguage(string value)
        {
            string normalized = OcrLanguageMapper.NormalizeDisplayLanguage(value);
            if (normalized == OcrLanguageMapper.Arabic || normalized == OcrLanguageMapper.ArabicEnglish)
                return OcrLanguageMapper.PersianDariPashtoEnglish;
            return normalized;
        }

        private void UpdateDocumentLanguageSelection()
        {
            foreach (var option in DocumentLanguages)
                option.IsSelected = string.Equals(option.Name, SelectedDocumentLanguage, StringComparison.OrdinalIgnoreCase);
        }

        private bool IsAutoDetectDocumentLanguage()
        {
            return string.Equals(
                NormalizeVisibleDocumentLanguage(SelectedDocumentLanguage),
                OcrLanguageMapper.AutoDetect,
                StringComparison.OrdinalIgnoreCase);
        }

        private bool LooksLikeRtlLanguageSelection()
        {
            string language = NormalizeVisibleDocumentLanguage(SelectedDocumentLanguage);
            return language != OcrLanguageMapper.AutoDetect && language != OcrLanguageMapper.English;
        }

        private bool IsRtlRequestedOrDetected(string text)
        {
            return LooksLikeRtlLanguageSelection() || IsArabicText(text);
        }

        private static bool IsArabicText(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            foreach (char c in text)
            {
                if ((c >= '\u0600' && c <= '\u06FF') ||
                    (c >= '\u0750' && c <= '\u077F') ||
                    (c >= '\u0870' && c <= '\u089F') ||
                    (c >= '\u08A0' && c <= '\u08FF') ||
                    (c >= '\uFB50' && c <= '\uFDFF') ||
                    (c >= '\uFE70' && c <= '\uFEFF'))
                    return true;
            }
            return false;
        }

        private void Stat(string message, bool isError)
        {
            StatusMessage = message;
            IsStatusError = isError;
            LoggingService.Info(message);
        }

        private IProgress<int> Prog(string label)
        {
            return new Progress<int>(v => { Progress = v; StatusMessage = label + " " + v + "%"; });
        }

        private IProgress<int> Prog2(string label, int offset)
        {
            return new Progress<int>(v => { Progress = Math.Min(100, offset + v / 2.0); StatusMessage = label + " " + v + "%"; });
        }

        private static bool TryInt(object value, out int number)
        {
            if (value is int) { number = (int)value; return true; }
            return int.TryParse(Convert.ToString(value), out number);
        }

        private static ImageSource BmpToSource(Bitmap bmp)
        {
            using (var ms = new MemoryStream())
            {
                bmp.Save(ms, ImageFormat.Png);
                ms.Position = 0;
                var img = new BitmapImage();
                img.BeginInit();
                img.CacheOption = BitmapCacheOption.OnLoad;
                img.StreamSource = ms;
                img.EndInit();
                img.Freeze();
                return img;
            }
        }
    }
}
