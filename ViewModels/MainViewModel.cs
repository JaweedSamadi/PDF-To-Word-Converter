using Microsoft.Win32;
using PdfToWordConverter.Core.Exceptions;
using PdfToWordConverter.Helpers;
using PdfToWordConverter.Models;
using PdfToWordConverter.Services;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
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
        private AppSettings _settings;
        private CancellationTokenSource _cts;
        private CancellationTokenSource _previewCts;
        private CancellationTokenSource _renderWindowCts;
        private ConversionResult _lastResult;
        private IList<OcrPageResult> _lastOcrPages = new List<OcrPageResult>();
        private int _requestedRenderCenter;
        private bool _renderWindowLoopRunning;
        private bool _suppressPageRenderRequests;

        public event Action<int> ScrollToPageRequested;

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

        private int _curPage = 1;
        public int CurrentPage
        {
            get { return _curPage; }
            set
            {
                if (SetProperty(ref _curPage, value))
                {
                    OnPropertyChanged("PageInfo");
                    if (!_suppressPageRenderRequests && HasFile && TotalPages > 0)
                    {
                        EnsurePreviewWindowAround(value);
                        _ = RenderPageWindowAsync(value);
                    }
                }
            }
        }

        private int _totPages;
        public int TotalPages { get { return _totPages; } set { if (SetProperty(ref _totPages, value)) OnPropertyChanged("PageInfo"); } }

        public string PageInfo { get { return TotalPages > 0 ? "Page " + CurrentPage + " / " + TotalPages : "No preview"; } }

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

        private string _pdfInfo = "No file loaded";
        public string PdfInfo { get { return _pdfInfo; } set { SetProperty(ref _pdfInfo, value); } }

        private string _selLang = "Dari + Pashto + English";
        public string SelectedLanguage { get { return _selLang; } set { if (SetProperty(ref _selLang, value)) SaveSettings(); } }

        public ObservableCollection<string> Languages { get; } = new ObservableCollection<string>
        {
            "Auto Detect",
            "Dari / Persian",
            "Pashto",
            "Dari + Pashto",
            "Dari + Pashto + English",
            "English"
        };

        public ObservableCollection<int> DpiOptions { get; } = new ObservableCollection<int> { 200, 300, 400 };
        private int _selectedDpi = 300;
        public int SelectedDpi { get { return _selectedDpi; } set { if (SetProperty(ref _selectedDpi, value < 200 ? 300 : value)) SaveSettings(); } }

        public ObservableCollection<string> DigitModes { get; } = new ObservableCollection<string>
        {
            "Preserve digits",
            "Convert to English digits",
            "Convert to Persian digits"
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
                if (SetProperty(ref _selProfile, value))
                {
                    SyncInternalModeFromProfile();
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

        private MergePdfItem _selMerge;
        public MergePdfItem SelectedMerge { get { return _selMerge; } set { SetProperty(ref _selMerge, value); } }

        public ICommand BrowseFileCommand { get; }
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
        public ICommand SplitEveryCommand { get; }
        public ICommand SelectAllPagesCommand { get; }
        public ICommand ClearPagesCommand { get; }
        public ICommand InvertPagesCommand { get; }
        public ICommand AddMergeCommand { get; }
        public ICommand RemoveMergeCommand { get; }
        public ICommand MoveUpMergeCommand { get; }
        public ICommand MoveDownMergeCommand { get; }
        public ICommand MergeCommand { get; }

        public MainViewModel()
        {
            _settings = AppSettingsManager.Load();
            _tessPath = _settings.TesseractDataPath;
            _ocr = new OcrService(_tessPath);
            _selLang = string.IsNullOrWhiteSpace(_settings.DefaultOcrLanguage) ? "Dari + Pashto + English" : NormLang(_settings.DefaultOcrLanguage);
            _autoDetect = false;
            _smartDetect = true;
            _outFolder = _settings.LastOutputFolder;
            _selectedDpi = DpiOptions.Contains(_settings.RenderDpi) ? _settings.RenderDpi : 300;
            _forceRtl = _settings.ForceRtl;
            _preservePageBreaks = _settings.PreservePageBreaks;
            _selectedDigitMode = string.IsNullOrWhiteSpace(_settings.DigitMode) ? "Preserve digits" : _settings.DigitMode;
            _selectedThemeMode = string.IsNullOrWhiteSpace(_settings.ThemeMode) ? "Light" : _settings.ThemeMode;

            ConversionProfiles = new ObservableCollection<ConversionProfileOption>
            {
                new ConversionProfileOption { Mode = ConversionProfileMode.AutoDetect, Name = "Auto Detect", Description = "Choose the safest available workflow for the PDF." },
                new ConversionProfileOption { Mode = ConversionProfileMode.English, Name = "English", Description = "Use the existing English text and layout path when possible." },
                new ConversionProfileOption { Mode = ConversionProfileMode.Dari, Name = "Dari", Description = "Use editable OCR with Dari, Pashto, and English recognition." },
                new ConversionProfileOption { Mode = ConversionProfileMode.Pashto, Name = "Pashto", Description = "Use editable OCR with Dari, Pashto, and English recognition." }
            };
            _selProfile = FindProfile(_settings.DefaultConversionProfile) ?? ConversionProfiles[0];

            ConversionModes = new ObservableCollection<ConversionModeOption>
            {
                new ConversionModeOption { Mode = ConversionMode.DariPashtoOcrEditable, Name = "Dari/Pashto Editable OCR", Badge = "Recommended", Description = "Editable Word text using Tesseract fas+pus+eng. Best thesis mode." },
                new ConversionModeOption { Mode = ConversionMode.PreserveLayout, Name = "Direct Text Extraction", Badge = "Fast", Description = "For selectable English or simple PDFs. Avoid for corrupted Dari/Pashto text." },
                new ConversionModeOption { Mode = ConversionMode.ImagesOnly, Name = "Exact PDF Layout", Badge = "Visual fallback", Description = "Best visual match by inserting each PDF page as an image. Text is not editable." },
                new ConversionModeOption { Mode = ConversionMode.OcrScannedPdf, Name = "OCR Text Only", Badge = "Editable", Description = "Fast editable OCR text, less layout recovery." },
                new ConversionModeOption { Mode = ConversionMode.AutoSmart, Name = "Smart Convert", Badge = "Automatic", Description = "Automatically chooses a method. Dari/Pashto OCR is safer for RTL books." }
            };
            _selMode = FindMode(ResolveConversionMode().ToString()) ?? ConversionModes[0];

            BrowseFileCommand = new RelayCommand(_ => BrowseFile(), _ => !IsBusy);
            DropFileCommand = new RelayCommand(p => { var s = p as string; if (!string.IsNullOrWhiteSpace(s)) LoadFile(s); });
            PreviewCommand = new RelayCommand(async _ => await LoadReaderAsync(), _ => HasFile && !IsBusy);
            PrevPageCommand = new RelayCommand(_ => GoToPage(CurrentPage - 1), _ => HasFile && CurrentPage > 1);
            NextPageCommand = new RelayCommand(_ => GoToPage(CurrentPage + 1), _ => HasFile && CurrentPage < TotalPages);
            ZoomInCommand = new RelayCommand(_ => Zoom = Math.Min(3.0, Zoom + 0.15), _ => ReaderPages.Count > 0);
            ZoomOutCommand = new RelayCommand(_ => Zoom = Math.Max(0.2, Zoom - 0.15), _ => ReaderPages.Count > 0);
            FitPageCommand = new RelayCommand(p => FitWidth(p));
            SelectPageCommand = new RelayCommand(p => { int pg; if (TryInt(p, out pg)) GoToPage(pg); }, _ => HasFile);
            ConvertCommand = new RelayCommand(async _ => await ConvertAsync(), _ => HasFile && !IsBusy);
            SaveWordCommand = new RelayCommand(async _ => await SaveWordAsync(), _ => HasFile && !IsBusy);
            SavePdfCommand = new RelayCommand(async _ => await SavePdfCopyAsync(), _ => HasFile && !IsBusy);
            SavePdfCopyCommand = SavePdfCommand;
            CancelCommand = new RelayCommand(_ => CancelActiveWork());
            BrowseOutputCommand = new RelayCommand(_ => BrowseOutput());
            OpenOutputCommand = new RelayCommand(_ => OpenOutput(), _ => !string.IsNullOrEmpty(OutputFolder) && Directory.Exists(OutputFolder));
            SplitRangeCommand = new RelayCommand(async _ => await SplitRangeAsync(), _ => HasFile && !IsBusy);
            SplitEveryCommand = new RelayCommand(async _ => await SplitEveryAsync(), _ => HasFile && !IsBusy);
            SelectAllPagesCommand = new RelayCommand(_ => SetAllPageSelections(true), _ => PageThumbs.Count > 0);
            ClearPagesCommand = new RelayCommand(_ => SetAllPageSelections(false), _ => PageThumbs.Count > 0);
            InvertPagesCommand = new RelayCommand(_ => InvertPageSelections(), _ => PageThumbs.Count > 0);
            AddMergeCommand = new RelayCommand(async _ => await AddMergeFilesAsync());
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
            PageThumbs.Clear();
            ExtractedText = "";
            HasResult = false;
            _lastResult = null;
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
                CurrentPage = 1;
                PageRange = TotalPages > 0 ? "1-" + TotalPages : "1-1";
                PdfInfo = TotalPages + " page(s) - " + (info.Item2 ? "selectable text found" : "image-based PDF detected");
                Stat("Ready - " + PdfInfo, false);

                EnsureReaderPlaceholders();
                GoToPage(1);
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
                GoToPage(1);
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
                GoToPage(1);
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
                        PageThumbs.Add(existing);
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
            PageThumbs.Clear();
            for (int i = 1; i <= total; i++)
                PageThumbs.Add(new PdfPageThumbnail { PageNumber = i, ThumbnailStatus = "Waiting..." });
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

        private void GoToPage(int page)
        {
            if (page < 1) page = 1;
            if (TotalPages > 0 && page > TotalPages) page = TotalPages;
            EnsurePreviewWindowAround(page);
            EnsurePageModel(page);
            CurrentPage = page;
            foreach (var thumb in PageThumbs)
                thumb.IsCurrentPage = thumb.PageNumber == page;
            ScrollToPageRequested?.Invoke(page);
            CommandManager.InvalidateRequerySuggested();
        }

        private void FitWidth(object value)
        {
            double avail = 760;
            if (value is double) avail = (double)value;
            Zoom = Math.Max(0.2, Math.Min(3.0, (avail - 60) / 830.0));
        }

        private async Task ConvertAsync()
        {
            _cts = new CancellationTokenSource();
            IsBusy = true;
            Progress = 0;
            HasResult = false;
            ExtractedText = "";
            ConversionLog = "";
            OcrConfidenceText = "OCR confidence: not run";
            LowConfidencePageCount = 0;
            _lastOcrPages = new List<OcrPageResult>();
            var sw = Stopwatch.StartNew();

            try
            {
                bool hasTxt = _pdf.HasSelectableText(SelectedFilePath);
                var mode = ResolveConversionMode();
                string text = "";
                PaddleOcrLayoutResult layout = null;

                if (mode == ConversionMode.DariPashtoOcrEditable || mode == ConversionMode.OcrScannedPdf)
                {
                    Stat("Creating editable Dari/Pashto text with OCR...", false);
                    text = await OcrPagesAsync(mode == ConversionMode.DariPashtoOcrEditable);
                }
                else if (mode == ConversionMode.AutoSmart)
                {
                    // For RTL thesis/books, selectable text extraction is often visually ordered and corrupt.
                    // Prefer OCR for Dari/Pashto so the DOCX is editable and readable.
                    if (IsDariPashtoSelected())
                        text = await OcrPagesAsync(true);
                    else
                    {
                        var smartResult = await RunLayoutOcrWithFallbackAsync(hasTxt);
                        text = smartResult.Item1;
                        layout = smartResult.Item2;
                    }
                }
                else if (mode == ConversionMode.PreserveLayout)
                {
                    var editableResult = await RunLayoutOcrWithFallbackAsync(hasTxt);
                    text = editableResult.Item1;
                    layout = editableResult.Item2;
                }
                else if (mode == ConversionMode.HybridVisualEditableText)
                {
                    Stat("Preserve Original Layout: preparing visual reconstruction...", false);
                    text = hasTxt
                        ? await _pdf.ExtractTextDirectlyAsync(SelectedFilePath, Prog("Extracting"), _cts.Token)
                        : await OcrPagesAsync(mode == ConversionMode.DariPashtoOcrEditable);
                }
                else if (mode == ConversionMode.ImagesOnly)
                {
                    Stat("Exact PDF Layout selected. No OCR is needed before saving Word.", false);
                    text = "";
                }
                else
                {
                    text = hasTxt
                        ? await _pdf.ExtractTextDirectlyAsync(SelectedFilePath, Prog("Extracting"), _cts.Token)
                        : await OcrPagesAsync(false);
                }

                bool rtl = IsRtlRequestedOrDetected(text);
                IsRtl = rtl;
                _lastResult = new ConversionResult
                {
                    ExtractedText = text,
                    PageCount = _pdf.GetPageCount(SelectedFilePath),
                    OcrLanguage = mode == ConversionMode.DariPashtoOcrEditable ? "fas+pus+eng" : TessLang(),
                    IsRtl = rtl,
                    SourceFilePath = SelectedFilePath,
                    Duration = sw.Elapsed,
                    Mode = mode,
                    SourceHasSelectableText = hasTxt,
                    PaddleLayout = layout,
                    OcrPages = _lastOcrPages.ToList(),
                    AverageOcrConfidence = CalculateAverageConfidence(_lastOcrPages),
                    LowConfidencePageCount = _lastOcrPages.Count(x => x.Confidence > 0 && x.Confidence < 55)
                };
                ExtractedText = text;
                HasResult = true;
                Progress = 100;
                Stat(mode == ConversionMode.ImagesOnly ? "Ready - click Save Word to create exact visual layout." : "Done - click Save Word or Save PDF.", false);
            }
            catch (OperationCanceledException) { Stat("Cancelled.", false); Progress = 0; }
            catch (PdfProcessingException ex) { ShowFriendlyError("PDF Error", ex, "Conversion failed"); }
            catch (OcrException ex) { ShowFriendlyError("OCR Error", ex, "Conversion failed"); }
            catch (Exception ex) { ShowFriendlyError("Error", ex, "Conversion failed"); }
            finally { IsBusy = false; }
        }

        private async Task<Tuple<string, PaddleOcrLayoutResult>> RunLayoutOcrWithFallbackAsync(bool hasTxt)
        {
            try
            {
                Stat("Analyzing document layout...", false);
                var layout = await _paddle.AnalyzeLayoutAsync(SelectedFilePath, PaddleLang(), Prog("Analyzing"), _cts.Token);
                return Tuple.Create(layout.Text, layout);
            }
            catch (Exception ex)
            {
                LoggingService.Warning("Layout analysis fallback: " + ex.Message);
                Stat("Reading document text...", false);
                string text = hasTxt
                    ? await _pdf.ExtractTextDirectlyAsync(SelectedFilePath, Prog("Extracting"), _cts.Token)
                    : await OcrPagesAsync();
                return Tuple.Create<string, PaddleOcrLayoutResult>(text, null);
            }
        }

        private bool IsDariPashtoSelected()
        {
            string lang = SelectedLanguage ?? "";
            return lang.IndexOf("Dari", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   lang.IndexOf("Persian", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   lang.IndexOf("Pashto", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   lang.IndexOf("fas", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   lang.IndexOf("pus", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private async Task<string> OcrPagesAsync(bool forceDariPashto = false)
        {
            Stat("Reading scanned pages...", false);
            string lang = forceDariPashto ? "fas+pus+eng" : TessLang();
            _ocr.ValidateTessdataLanguages(lang);

            int dpi = Math.Max(200, Math.Min(400, SelectedDpi));
            var pages = await _pdf.RenderPagesToImagesAsync(SelectedFilePath, dpi, Prog("Rendering"), _cts.Token);
            try
            {
                var results = await _ocr.ExtractPageResultsAsync(pages, lang, false, Prog2("Reading", 50), new Progress<string>(AppendLog), _cts.Token);
                _lastOcrPages = results;
                UpdateOcrSummary(results);
                return BuildOcrText(results);
            }
            finally
            {
                foreach (var b in pages) b.Dispose();
            }
        }

        private string BuildOcrText(IList<OcrPageResult> results)
        {
            var sb = new System.Text.StringBuilder();
            if (results == null) return "";
            foreach (var page in results.OrderBy(x => x.PageNumber))
            {
                sb.AppendLine("--- Page " + page.PageNumber + " ---");
                string pageText = RtlTextService.FixCommonOcrMistakes(page.Text ?? "", RtlLanguage.Auto);
                pageText = RtlTextService.NormalizeDigits(pageText, SelectedDigitModeValue());
                sb.AppendLine(pageText.Trim());
                sb.AppendLine();
            }
            return sb.ToString();
        }

        private DigitMode SelectedDigitModeValue()
        {
            string mode = (SelectedDigitMode ?? "").ToLowerInvariant();
            if (mode.Contains("english")) return DigitMode.English;
            if (mode.Contains("persian")) return DigitMode.Persian;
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

        private void AppendLog(string message)
        {
            if (string.IsNullOrWhiteSpace(message)) return;
            ConversionLog = (ConversionLog ?? "") + "[" + DateTime.Now.ToString("HH:mm:ss") + "] " + message + Environment.NewLine;
            StatusMessage = message;
            LoggingService.Info(message);
        }

        private async Task SaveWordAsync()
        {
            string savePath = PickSave("Word document (*.docx)|*.docx", Path.GetFileNameWithoutExtension(SelectedFilePath) + ".docx");
            if (string.IsNullOrEmpty(savePath)) return;

            _cts = new CancellationTokenSource();
            IsBusy = true;
            Progress = 0;
            try
            {
                EnsureWritableFolder(Path.GetDirectoryName(savePath));
                var mode = ResolveConversionMode();
                if (_lastResult == null || _lastResult.Mode != mode)
                    await ConvertAsync();

                bool rtl = (_lastResult != null && _lastResult.IsRtl) || IsRtlRequestedOrDetected(ExtractedText);

                if (mode == ConversionMode.DariPashtoOcrEditable || mode == ConversionMode.OcrScannedPdf)
                {
                    Stat("Writing editable Dari/Pashto Word document...", false);
                    await _export.SaveAsWordAsync(_lastResult == null ? ExtractedText : _lastResult.ExtractedText, savePath, true, _cts.Token);
                }
                else if (mode == ConversionMode.ImagesOnly)
                {
                    Stat("Writing exact visual Word layout...", false);
                    var pages = await _pdf.RenderPagesToImagesAsync(SelectedFilePath, 200, Prog("Rendering"), _cts.Token);
                    try { await _export.SaveHybridWordAsync(pages, "", savePath, false, Prog("Writing"), _cts.Token); }
                    finally { foreach (var b in pages) b.Dispose(); }
                }
                else if (mode == ConversionMode.HybridVisualEditableText)
                {
                    Stat("Writing layout-preserved Word document...", false);
                    var pages = await _pdf.RenderPagesToImagesAsync(SelectedFilePath, 150, Prog("Rendering"), _cts.Token);
                    try { await _export.SaveHybridWordAsync(pages, _lastResult == null ? "" : _lastResult.ExtractedText, savePath, rtl, Prog("Writing"), _cts.Token); }
                    finally { foreach (var b in pages) b.Dispose(); }
                }
                else if (_lastResult != null && _lastResult.PaddleLayout != null && _lastResult.PaddleLayout.HasLayoutBlocks)
                {
                    Stat("Writing editable Word document...", false);
                    await _export.SavePaddleLayoutWordAsync(_lastResult.PaddleLayout, savePath, rtl, Prog("Writing"), _cts.Token);
                }
                else if (_lastResult != null && !_lastResult.SourceHasSelectableText)
                {
                    Stat("Writing editable OCR text Word document...", false);
                    await _export.SaveAsWordAsync(_lastResult.ExtractedText, savePath, rtl, _cts.Token);
                }
                else
                {
                    Stat("Writing editable Word document...", false);
                    await _export.SaveRealWordAsync(SelectedFilePath, savePath, rtl, Prog("Converting"), _cts.Token);
                }

                Finish(savePath);
            }
            catch (OperationCanceledException) { Stat("Cancelled.", false); }
            catch (Exception ex) { ShowFriendlyError("Save Word", ex, "Save failed"); }
            finally { IsBusy = false; }
        }

        private async Task SavePdfCopyAsync()
        {
            string savePath = PickSave("PDF file (*.pdf)|*.pdf", Path.GetFileNameWithoutExtension(SelectedFilePath) + "_copy.pdf");
            if (string.IsNullOrEmpty(savePath)) return;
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
            finally { IsBusy = false; }
        }

        private async Task SplitRangeAsync()
        {
            string savePath = PickSave("PDF file (*.pdf)|*.pdf", Path.GetFileNameWithoutExtension(SelectedFilePath) + "_pages.pdf");
            if (string.IsNullOrEmpty(savePath)) return;
            _cts = new CancellationTokenSource();
            IsBusy = true;
            try
            {
                EnsureWritableFolder(Path.GetDirectoryName(savePath));
                var pages = PdfToolkitService.ParsePageSelection(PageRange, Math.Max(1, TotalPages));
                await _toolkit.SplitByRangeAsync(SelectedFilePath, savePath, pages, _cts.Token);
                Finish(savePath);
            }
            catch (Exception ex) { ShowFriendlyError("Split PDF", ex, "Split failed"); }
            finally { IsBusy = false; }
        }

        private void SetAllPageSelections(bool selected)
        {
            foreach (var thumb in PageThumbs)
                thumb.IsSelected = selected;
            UpdatePageRangeFromSelection();
        }

        private void InvertPageSelections()
        {
            foreach (var thumb in PageThumbs)
                thumb.IsSelected = !thumb.IsSelected;
            UpdatePageRangeFromSelection();
        }

        private void UpdatePageRangeFromSelection()
        {
            var selected = PageThumbs.Where(x => x.IsSelected).Select(x => x.PageNumber).OrderBy(x => x).ToList();
            PageRange = selected.Count == 0 ? "" : CompressPageRange(selected);
            Stat(selected.Count + " page(s) selected.", false);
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

        private async Task SplitEveryAsync()
        {
            if (string.IsNullOrEmpty(OutputFolder)) BrowseOutput();
            if (string.IsNullOrEmpty(OutputFolder)) return;
            _cts = new CancellationTokenSource();
            IsBusy = true;
            try
            {
                EnsureWritableFolder(OutputFolder);
                await _toolkit.SplitEveryNPagesAsync(SelectedFilePath, OutputFolder, Math.Max(1, SplitEveryN), Prog("Splitting"), _cts.Token);
                Stat("Saved split files to: " + OutputFolder, false);
            }
            catch (Exception ex) { ShowFriendlyError("Split PDF", ex, "Split failed"); }
            finally { IsBusy = false; }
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
                try
                {
                    item.Thumbnail = await RenderPageImageSourceWithGateAsync(file, 1, 72, CancellationToken.None);
                }
                catch { }
            }
            CommandManager.InvalidateRequerySuggested();
        }

        private void RemoveMerge(object parameter)
        {
            var item = parameter as MergePdfItem ?? SelectedMerge;
            if (item == null) return;
            MergeFiles.Remove(item);
            SelectedMerge = MergeFiles.FirstOrDefault();
        }

        private void MoveMerge(int delta)
        {
            if (SelectedMerge == null) return;
            int index = MergeFiles.IndexOf(SelectedMerge);
            int next = index + delta;
            if (index < 0 || next < 0 || next >= MergeFiles.Count) return;
            MergeFiles.Move(index, next);
        }

        private async Task MergeAsync()
        {
            string savePath = PickSave("PDF file (*.pdf)|*.pdf", "merged.pdf");
            if (string.IsNullOrEmpty(savePath)) return;
            _cts = new CancellationTokenSource();
            IsBusy = true;
            try
            {
                EnsureWritableFolder(Path.GetDirectoryName(savePath));
                await _toolkit.MergeAsync(MergeFiles.Select(x => x.FilePath), savePath, Prog("Merging"), _cts.Token);
                Finish(savePath);
            }
            catch (Exception ex) { ShowFriendlyError("Merge PDFs", ex, "Merge failed"); }
            finally { IsBusy = false; }
        }

        private void CancelActiveWork()
        {
            try { if (_cts != null) _cts.Cancel(); } catch { }
            try { if (_previewCts != null) _previewCts.Cancel(); } catch { }
            try { if (_renderWindowCts != null) _renderWindowCts.Cancel(); } catch { }
            if (HasFile) Stat("Loading cancelled.", false);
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
            if (MessageBox.Show("Saved successfully.\nOpen containing folder?\n\n" + path, "Saved", MessageBoxButton.YesNo, MessageBoxImage.Information) == MessageBoxResult.Yes)
                Process.Start("explorer.exe", "/select,\"" + path + "\"");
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
                try { if (File.Exists(probe)) File.Delete(probe); } catch { }
            }
        }

        private void ShowFriendlyError(string title, Exception ex, string statusPrefix)
        {
            LoggingService.Error(title, ex);
            string message = FriendlyErrorMessage(ex);
            Stat(statusPrefix + ": " + message, true);
            MessageBox.Show(message, title, MessageBoxButton.OK, MessageBoxImage.Error);
        }

        private string FriendlyErrorMessage(Exception ex)
        {
            if (ex == null) return "An unexpected error occurred.";
            string message = ex.Message ?? "";
            string lower = message.ToLowerInvariant();

            if (ex is OcrException || lower.Contains("traineddata"))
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

            if (lower.Contains("not writable") || lower.Contains("access") || lower.Contains("permission"))
                return "The selected output folder is not writable.";

            if (lower.Contains("ocr"))
                return "OCR failed on some pages. Try 300 or 400 DPI and check the selected OCR language.";

            if (lower.Contains("word") || lower.Contains("openxml") || lower.Contains("docx"))
                return "Word export failed. Please choose another output folder and try again.";

            return string.IsNullOrWhiteSpace(message) ? "An unexpected error occurred." : message;
        }

        private void SaveSettings()
        {
            if (_settings == null) return;
            _settings.LastOutputFolder = OutputFolder;
            _settings.DefaultOcrLanguage = SelectedLanguage;
            _settings.AutoDetectLanguage = true;
            _settings.UseSmartDetection = true;
            _settings.TesseractDataPath = TessPath;
            _settings.RenderDpi = SelectedDpi;
            _settings.ForceRtl = ForceRtl;
            _settings.PreservePageBreaks = PreservePageBreaks;
            _settings.DigitMode = SelectedDigitMode;
            _settings.DefaultConversionProfile = SelectedConversionProfile == null ? "AutoDetect" : SelectedConversionProfile.Mode.ToString();
            _settings.DefaultConversionMode = ResolveConversionMode().ToString();
            _settings.ThemeMode = SelectedThemeMode;
            AppSettingsManager.Save(_settings);
        }

        private void ApplySelectedTheme()
        {
            ThemeMode mode;
            if (!Enum.TryParse(SelectedThemeMode, true, out mode))
                mode = ThemeMode.Light;
            ThemeService.ApplyTheme(mode, "#2563EB", false);
        }

        private string TessLang()
        {
            var profile = SelectedConversionProfile == null ? ConversionProfileMode.AutoDetect : SelectedConversionProfile.Mode;
            if (profile == ConversionProfileMode.English) return "eng";
            if (profile == ConversionProfileMode.Dari || profile == ConversionProfileMode.Pashto) return "fas+pus+eng";

            string lang = (SelectedLanguage ?? "").Trim().ToLowerInvariant();
            if (lang.Contains("english") && !lang.Contains("dari") && !lang.Contains("pashto") && !lang.Contains("persian")) return "eng";
            if (lang.Contains("pashto") && !(lang.Contains("dari") || lang.Contains("persian") || lang.Contains("english"))) return "pus";
            if ((lang.Contains("dari") || lang.Contains("persian")) && !lang.Contains("pashto") && !lang.Contains("english")) return "fas";
            if ((lang.Contains("dari") || lang.Contains("persian")) && lang.Contains("pashto") && !lang.Contains("english")) return "fas+pus";
            return "fas+pus+eng";
        }

        private string PaddleLang()
        {
            return "en";
        }

        private ConversionMode ResolveConversionMode()
        {
            var profile = SelectedConversionProfile == null ? ConversionProfileMode.AutoDetect : SelectedConversionProfile.Mode;
            if (profile == ConversionProfileMode.English) return ConversionMode.PreserveLayout;
            if (profile == ConversionProfileMode.Dari || profile == ConversionProfileMode.Pashto) return ConversionMode.DariPashtoOcrEditable;
            return ConversionMode.AutoSmart;
        }

        private void SyncInternalModeFromProfile()
        {
            if (ConversionModes == null) return;
            var mode = ResolveConversionMode();
            _selMode = FindMode(mode.ToString()) ?? _selMode;
            OnPropertyChanged("SelectedMode");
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
            if (string.IsNullOrWhiteSpace(value)) return "Dari + Pashto + English";
            string v = value.ToLowerInvariant();
            if (v.Contains("auto")) return "Auto Detect";
            if (v.Contains("english") || v == "eng") return "English";
            if ((v.Contains("dari") || v.Contains("persian") || v.Contains("fas")) && v.Contains("pashto") && v.Contains("english")) return "Dari + Pashto + English";
            if ((v.Contains("dari") || v.Contains("persian") || v.Contains("fas")) && v.Contains("pashto")) return "Dari + Pashto";
            if (v.Contains("pashto") || v.Contains("pus")) return "Pashto";
            if (v.Contains("dari") || v.Contains("persian") || v.Contains("fas")) return "Dari / Persian";
            return "English";
        }

        private bool LooksLikeRtlLanguageSelection()
        {
            string lang = (SelectedLanguage ?? string.Empty).ToLowerInvariant();
            return lang.Contains("dari") || lang.Contains("pashto") || lang.Contains("fa") || lang.Contains("fas");
        }

        private bool IsRtlRequestedOrDetected(string text)
        {
            return ForceRtl || LooksLikeRtlLanguageSelection() || IsArabicText(text);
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
