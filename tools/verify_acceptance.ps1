param(
    [switch]$SkipBuild,
    [switch]$SkipFocusedTests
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
    if (-not (Test-Path -LiteralPath $path)) {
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
        if (-not (Test-Path -LiteralPath $path)) {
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

Write-Host "PDF To Word Studio acceptance verification"
Write-Host "Repository: $repoRoot"

if (-not $SkipBuild) {
    Write-Host ""
    Write-Host "Building solution..."
    $solutionPath = Get-RepoPath "PdfToWordConverter.sln"
    & dotnet build $solutionPath
    if ($LASTEXITCODE -ne 0) {
        throw "dotnet build failed with exit code $LASTEXITCODE"
    }
    Write-Host "[OK] solution builds"
}

if (-not $SkipFocusedTests) {
    Write-Host ""
    Write-Host "Running focused tests..."
    $testProject = Get-RepoPath "Tests\PdfToWordConverter.Tests\PdfToWordConverter.Tests.csproj"
    & dotnet run --project $testProject --no-build
    if ($LASTEXITCODE -ne 0) {
        throw "focused tests failed with exit code $LASTEXITCODE"
    }
    Write-Host "[OK] focused tests passed"
}

Write-Host ""
Write-Host "Checking static readiness markers..."

Assert-Contains "PdfToWordConverter.csproj" "<PlatformTarget>x64</PlatformTarget>" "x64 platform target is explicit"
Assert-Contains "PdfToWordConverter.csproj" "<Prefer32Bit>false</Prefer32Bit>" "Prefer32Bit is disabled"
Assert-Contains "PdfToWordConverter.csproj" "Compile Remove=`"Tests\**\*.cs`"" "app project excludes nested test sources"

Assert-Contains "ViewModels\MainViewModel.cs" "Smart Editable" "Smart Editable mode exists"
Assert-Contains "ViewModels\MainViewModel.cs" "Editable Text" "Editable Text mode exists"
Assert-Contains "ViewModels\MainViewModel.cs" "OCR Editable" "OCR Editable mode exists"
Assert-Contains "ViewModels\MainViewModel.cs" "Visual Reference" "Visual Reference mode exists"
Assert-Contains "Models\Models.cs" "Arabic" "Arabic profile exists"

Assert-Contains "Services\OcrLanguageMapper.cs" "GetTesseractLanguage" "Tesseract language mapper exists"
Assert-Contains "Services\OcrLanguageMapper.cs" "ara+eng" "Arabic OCR mapping exists"
Assert-Contains "Services\OcrLanguageMapper.cs" "fas+pus+eng" "Dari/Persian/Pashto OCR mapping exists"
Assert-Contains "Services\OcrService.cs" "ValidateTessdataLanguages" "OCR traineddata validation exists"
Assert-Contains "Services\OcrService.cs" "new TesseractEngine(_tessDataPath, lang" "OCR reuses one Tesseract engine per PDF job"

Assert-Contains "ViewModels\MainViewModel.cs" "OpenXmlValidator" "DOCX validation is available through save pipeline"
Assert-Contains "Services\ExportService.cs" "SaveHybridPdfWordAsync" "reference-plus-text DOCX export streams PDF pages"
Assert-Contains "Services\ExportService.cs" "SaveVisualPdfWordAsync" "visual reference DOCX export streams PDF pages"
Assert-Contains "Services\ExportService.cs" "new BiDi()" "DOCX bidi paragraphs are used"
Assert-Contains "Services\ExportService.cs" "RightToLeftText" "DOCX RTL run properties are used"
Assert-Contains "ViewModels\MainViewModel.cs" "ValidateDocx(tempPath)" "Word save validates temp DOCX before replacing final output"
Assert-Contains "ViewModels\MainViewModel.cs" "ReplaceOutputFile(tempPath, savePath)" "Word save replaces output atomically"
Assert-Contains "ViewModels\MainViewModel.cs" "EnsureNoLikelyReversedRtlText" "conversion stops likely reversed RTL text"
Assert-Contains "ViewModels\MainViewModel.cs" "SaveHybridPdfWordAsync" "UI uses streaming reference-plus-text export"
Assert-Contains "ViewModels\MainViewModel.cs" "ApplyProfileDefaults" "profile defaults drive language/RTL selection"
Assert-Contains "ViewModels\MainViewModel.cs" "SelectedMode.Mode" "selected conversion mode is used"

Assert-Contains "Services\PaddleOcrLayoutService.cs" "TempDirectory" "Paddle temp directory is tracked"
Assert-Contains "tools\paddleocr_layout.py" "_should_ocr_page" "Paddle mixed-page OCR heuristic exists"
Assert-Contains "tools\paddleocr_layout.py" "_HONORIFIC_SYMBOL_MAP.pop(ord(`"<`"), None)" "unsafe global less-than mapping is disabled"

Assert-Contains "Services\AppSettingsManager.cs" "LocalApplicationData" "settings/logs use per-user LocalAppData"
Assert-Contains "App.xaml.cs" "DispatcherUnhandledException" "dispatcher exception handler is registered"
Assert-Contains "App.xaml.cs" "TaskScheduler.UnobservedTaskException" "task exception handler is registered"
Assert-Contains "tools\evaluate_quality.ps1" "Likely reversed RTL lines" "comparison quality evaluator reports reversed RTL lines"

Assert-NotContains @(
    "Services\RtlTextService.cs",
    "Services\PdfService.cs",
    "Services\ExportService.cs",
    "tools\paddleocr_layout.py"
) "Array\.Reverse|ConvertVisualToLogical|ReverseVisual|_reverse_rtl_runs|\[::-1\]" "no manual RTL text reversal operations remain" -Regex

Assert-NotContains @(
    "Services\RtlTextService.cs",
    "Services\OcrService.cs",
    "Services\ExportService.cs",
    "ViewModels\MainViewModel.cs",
    "tools\paddleocr_layout.py"
) "Ø|Ù|Û|Ú|â|ï|�" "no common mojibake markers remain" -Regex

Write-Host ""
Write-Host "Acceptance verification passed."
Write-Host "Manual PDF/DOCX acceptance cases are listed in docs\TESTING_ACCEPTANCE.md."
