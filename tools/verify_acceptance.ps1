param(
    [switch]$SkipBuild
)

$ErrorActionPreference = "Stop"

$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoRoot = Split-Path -Parent $scriptRoot

function Get-RepoPath {
    param([string]$RelativePath)
    return Join-Path $repoRoot $RelativePath
}

function Assert-Contains {
    param(
        [string]$RelativePath,
        [string]$Pattern,
        [string]$Name,
        [switch]$Regex
    )

    $path = Get-RepoPath $RelativePath
    if (-not (Test-Path $path)) {
        throw "Missing file for ${Name}: $RelativePath"
    }

    $match = if ($Regex) {
        Select-String -Path $path -Pattern $Pattern -Quiet
    }
    else {
        Select-String -Path $path -Pattern $Pattern -SimpleMatch -Quiet
    }

    if (-not $match) {
        throw "Failed check: $Name. Pattern not found in ${RelativePath}: $Pattern"
    }

    Write-Host "[OK] $Name"
}

function Assert-NotContains {
    param(
        [string[]]$RelativePaths,
        [string]$Pattern,
        [string]$Name,
        [switch]$Regex
    )

    foreach ($relativePath in $RelativePaths) {
        $path = Get-RepoPath $relativePath
        if (-not (Test-Path $path)) {
            throw "Missing file for ${Name}: $relativePath"
        }

        $match = if ($Regex) {
            Select-String -Path $path -Pattern $Pattern -Quiet
        }
        else {
            Select-String -Path $path -Pattern $Pattern -SimpleMatch -Quiet
        }

        if ($match) {
            throw "Failed check: $Name. Pattern should not appear in ${relativePath}: $Pattern"
        }
    }

    Write-Host "[OK] $Name"
}

Write-Host "PDF To Word Converter acceptance verification"
Write-Host "Repository: $repoRoot"

if (-not $SkipBuild) {
    Write-Host ""
    Write-Host "Building solution..."
    $solutionPath = Get-RepoPath "PdfToWordConverter.sln"
    & dotnet build $solutionPath --no-restore
    if ($LASTEXITCODE -ne 0) {
        throw "dotnet build failed with exit code $LASTEXITCODE"
    }

    Write-Host "[OK] .NET Framework 4.8 solution builds"
}

Write-Host ""
Write-Host "Checking Dari/Pashto editable OCR requirements..."

Assert-Contains "Models\Models.cs" "DariPashtoOcrEditable" "Dari/Pashto editable OCR mode exists"
Assert-Contains "ViewModels\MainViewModel.cs" "Dari/Pashto Editable OCR" "Dari/Pashto editable OCR mode is shown in the UI"
Assert-Contains "ViewModels\MainViewModel.cs" "FindMode(_settings.DefaultConversionMode) ?? ConversionModes[0]" "Dari/Pashto editable OCR is the default fallback mode"
Assert-Contains "ViewModels\MainViewModel.cs" "`"fas+pus+eng`"" "main OCR path uses fas+pus+eng"
Assert-Contains "Models\Models.cs" "RenderDpi          { get; set; } = 300" "OCR render DPI defaults to 300"
Assert-Contains "ViewModels\MainViewModel.cs" "DpiOptions" "OCR DPI options are exposed"
Assert-Contains "Services\OcrService.cs" "public string Language { get; set; } = `"fas+pus+eng`";" "OcrService default language is fas+pus+eng"
Assert-Contains "Services\OcrService.cs" "ValidateTessdataLanguages" "Tesseract traineddata validation exists"
Assert-Contains "Services\OcrService.cs" "fas.traineddata and pus.traineddata" "missing fas/pus traineddata error is clear"
Assert-Contains "Services\OcrService.cs" "--- Page " "OCR emits page markers"
Assert-Contains "Models\Models.cs" "public class OcrPageResult" "OCR page result model exists"
Assert-Contains "Services\OcrService.cs" "GetMeanConfidence" "OCR confidence is read from Tesseract"
Assert-Contains "ViewModels\MainViewModel.cs" "LowConfidencePageCount" "low-confidence page count is surfaced"

Assert-Contains "Services\ExportService.cs" "new BiDi()" "DOCX bidi paragraphs are used"
Assert-Contains "Services\ExportService.cs" "RightToLeftText" "DOCX RTL run/paragraph properties are used"
Assert-Contains "Services\ExportService.cs" "JustificationValues.Right" "DOCX right alignment is used for RTL text"
Assert-Contains "Services\ExportService.cs" "BreakValues.Page" "DOCX page breaks are preserved"
Assert-NotContains @("Services\ExportService.cs") "Array.Reverse" "no whole-line or whole-paragraph manual reversal remains"
Assert-NotContains @("Services\ExportService.cs") "ConvertVisualToLogicalRtl" "old unsafe RTL reversal hook is removed"
Assert-NotContains @("Services\ExportService.cs") "ReverseRtlLines" "old per-line reversal hook is removed"

Assert-Contains "ViewModels\MainViewModel.cs" "EnsureReaderPlaceholders" "reader creates placeholders for pages"
Assert-Contains "ViewModels\MainViewModel.cs" "EnsureThumbnailPlaceholders" "thumbnails create placeholders for pages"
Assert-Contains "ViewModels\MainViewModel.cs" "Never remove ReaderPages items" "reader placeholders are not trimmed"
Assert-Contains "ViewModels\MainViewModel.cs" "MaxRenderedPageCache" "rendered page bitmap cache is limited separately"
Assert-Contains "ViewModels\MainViewModel.cs" "MaxThumbnailCache" "thumbnail bitmap cache is limited separately"
Assert-NotContains @("ViewModels\MainViewModel.cs") "InitialThumbnailCount" "InitialThumbnailCount does not limit page count"
Assert-Contains "Services\PdfToolkitService.cs" "`"all`"" "split range accepts all pages"

Assert-Contains "Views\MainWindow.xaml" "PDF To Word Studio" "professional app name is used"
Assert-Contains "Views\MainWindow.xaml" "Dari, Pashto and English PDF Conversion Toolkit" "professional app subtitle is used"
Assert-Contains "Views\MainWindow.xaml" "KeyBinding Key=`"O`"" "Ctrl+O shortcut exists"
Assert-Contains "Views\MainWindow.xaml" "KeyBinding Key=`"E`"" "Ctrl+E shortcut exists"
Assert-Contains "Views\MainWindow.xaml" "KeyBinding Key=`"S`"" "Ctrl+S shortcut exists"
Assert-Contains "Views\MainWindow.xaml" "KeyBinding Key=`"Escape`"" "Esc cancel shortcut exists"
Assert-Contains "ViewModels\MainViewModel.cs" "Exact PDF Layout" "exact visual fallback mode is shown"
Assert-Contains "ViewModels\MainViewModel.cs" "Exact PDF Layout selected. No OCR is needed" "exact visual fallback skips OCR"
Assert-Contains "Services\ExportService.cs" "FlattenOnWhite" "exact visual page images are flattened on white"
Assert-Contains "Services\AppSettingsManager.cs" "DefaultConversionMode" "default conversion mode is persisted"
Assert-Contains "Services\AppSettingsManager.cs" "DigitMode" "digit mode is persisted"
Assert-Contains "Services\AppSettingsManager.cs" "ForceRtl" "force RTL setting is persisted"
Assert-Contains "Services\AppSettingsManager.cs" "PreservePageBreaks" "page break setting is persisted"
Assert-Contains "App.xaml.cs" "ThemeService.ApplyTheme" "saved theme is applied safely"
Assert-NotContains @("ViewModels\MainViewModel.cs") "MessageBox.Show(ex.Message" "raw exception messages are not shown directly"

Assert-NotContains @("Services\OcrService.cs", "ViewModels\MainViewModel.cs") "\bara\b" "main OCR path does not use ara" -Regex
Assert-NotContains @("Services\OcrService.cs", "ViewModels\MainViewModel.cs") "ara\.traineddata" "main OCR validation does not require ara.traineddata" -Regex

Write-Host ""
Write-Host "Static verification passed."
Write-Host "Manual PDF/DOCX acceptance cases are listed in docs\TESTING_ACCEPTANCE.md."
