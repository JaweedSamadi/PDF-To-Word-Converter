param(
    [Parameter(Mandatory = $true)]
    [string]$OriginalPdf,

    [Parameter(Mandatory = $true)]
    [string]$MicrosoftWordDocx,

    [Parameter(Mandatory = $true)]
    [string]$AppDocx,

    [string]$Terms = "AI,OCR,PDF,Word,Machine Learning",

    [string]$OutputReport = ""
)

$ErrorActionPreference = "Stop"

function Assert-File {
    param([string]$Path, [string]$Name)
    if (-not (Test-Path -LiteralPath $Path)) {
        throw "$Name was not found: $Path"
    }
}

function Read-DocxText {
    param([string]$Path)

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead((Resolve-Path -LiteralPath $Path).Path)
    try {
        $entry = $zip.GetEntry("word/document.xml")
        if ($null -eq $entry) { throw "DOCX has no word/document.xml: $Path" }
        $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        try {
            $xml = $reader.ReadToEnd()
        }
        finally {
            $reader.Dispose()
        }
    }
    finally {
        $zip.Dispose()
    }

    $xml = $xml -replace "</w:p>", "`n"
    $xml = $xml -replace "</w:tab>", "`t"
    $xml = $xml -replace "<[^>]+>", ""
    return [System.Net.WebUtility]::HtmlDecode($xml)
}

function Is-RtlDominant {
    param([string]$Text)
    $rtl = ([regex]::Matches($Text, "[\u0590-\u08FF\uFB50-\uFEFF]")).Count
    $ltr = ([regex]::Matches($Text, "[A-Za-z]")).Count
    return $rtl -gt 0 -and ($rtl -ge $ltr -or $ltr -le ($rtl * 2))
}

function Get-Metrics {
    param([string]$Text, [string[]]$TermList)

    $lines = $Text -split "\r\n|\n|\r" | ForEach-Object { $_.Trim() } | Where-Object { $_.Length -gt 0 }
    $rtlLines = @($lines | Where-Object { Is-RtlDominant $_ })
    $badFragments = @("شزومآ", "یعونصم", "شوه", "تیمها", "یسراف", "یراد", "وتشپ", "ناتسناغفا")
    $reversedLines = @($rtlLines | Where-Object {
        $line = $_
        ($badFragments | Where-Object { $line.Contains($_) }).Count -gt 0
    })
    $unreadableLines = @($lines | Where-Object {
        $line = $_
        if ($line.Length -lt 4) { return $false }
        $letters = ([regex]::Matches($line, "[\p{L}]")).Count
        $bad = ([regex]::Matches($line, "[\uFFFD□�]")).Count
        return $letters -eq 0 -or $bad -gt 0
    })

    $termHits = @{}
    foreach ($term in $TermList) {
        $trimmed = $term.Trim()
        if ($trimmed.Length -eq 0) { continue }
        $termHits[$trimmed] = ([regex]::Matches($Text, [regex]::Escape($trimmed), "IgnoreCase")).Count
    }

    $readableRtl = [Math]::Max(0, $rtlLines.Count - $reversedLines.Count - $unreadableLines.Count)
    $readability = if ($rtlLines.Count -eq 0) { 100 } else { [Math]::Round(($readableRtl * 100.0) / $rtlLines.Count, 1) }

    return [pscustomobject]@{
        TotalLines = $lines.Count
        RtlLines = $rtlLines.Count
        ReversedRtlLines = $reversedLines.Count
        UnreadableLines = $unreadableLines.Count
        ParagraphReadabilityPercent = $readability
        TermHits = $termHits
    }
}

function Format-TermHits {
    param($TermHits)
    if ($TermHits.Count -eq 0) { return "_No terms configured._" }
    return ($TermHits.GetEnumerator() | Sort-Object Name | ForEach-Object { "- $($_.Name): $($_.Value)" }) -join "`n"
}

Assert-File $OriginalPdf "Original PDF"
Assert-File $MicrosoftWordDocx "Microsoft Word DOCX"
Assert-File $AppDocx "App DOCX"

$termList = $Terms -split ","
$wordText = Read-DocxText $MicrosoftWordDocx
$appText = Read-DocxText $AppDocx
$wordMetrics = Get-Metrics $wordText $termList
$appMetrics = Get-Metrics $appText $termList

$report = @"
# PDF To Word RTL Quality Comparison

Original PDF: `$OriginalPdf`
Microsoft Word DOCX: `$MicrosoftWordDocx`
App DOCX: `$AppDocx`

## Summary

| Metric | Microsoft Word | This App |
|---|---:|---:|
| Total non-empty lines | $($wordMetrics.TotalLines) | $($appMetrics.TotalLines) |
| RTL-dominant lines | $($wordMetrics.RtlLines) | $($appMetrics.RtlLines) |
| Likely reversed RTL lines | $($wordMetrics.ReversedRtlLines) | $($appMetrics.ReversedRtlLines) |
| Unreadable lines | $($wordMetrics.UnreadableLines) | $($appMetrics.UnreadableLines) |
| RTL paragraph readability | $($wordMetrics.ParagraphReadabilityPercent)% | $($appMetrics.ParagraphReadabilityPercent)% |

## English Term Preservation

### Microsoft Word
$(Format-TermHits $wordMetrics.TermHits)

### This App
$(Format-TermHits $appMetrics.TermHits)

## Interpretation

- Lower reversed RTL line count is better.
- Lower unreadable line count is better.
- Higher English term hit count is better when the terms exist in the original PDF.
- This report does not measure pixel-perfect visual layout. It is focused on readable editable RTL text.
"@

if ([string]::IsNullOrWhiteSpace($OutputReport)) {
    Write-Output $report
}
else {
    $report | Set-Content -LiteralPath $OutputReport -Encoding UTF8
    Write-Host "Quality report written to $OutputReport"
}
