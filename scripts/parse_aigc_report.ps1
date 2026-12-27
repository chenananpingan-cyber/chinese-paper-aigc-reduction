<#
.SYNOPSIS
    Parse PaperYY or VIP (维普) AIGC detection report (.zip / folder / .html).
.DESCRIPTION
    Auto-detects PaperYY or VIP report format, extracts overall risk score,
    exports chunk-level parts.txt ([high]/[medium]/[low]/[unchecked]), prints
    section-level HIGH distribution heatmap, and computes Chinese bigram
    log-odds between HIGH and LOW chunks to guide targeted rewriting.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\parse_aigc_report.ps1 -ReportPath ".\report.zip" -OutDir ".\parsed"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$ReportPath,

    [string]$OutDir = "",

    [ValidateSet("auto", "paperyy", "vip")]
    [string]$Engine = "auto",

    [int]$TopBigrams = 20
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path -LiteralPath $ReportPath)) {
    Write-Error "ReportPath not found: $ReportPath"
    exit 1
}

$resolvedInput = (Resolve-Path -LiteralPath $ReportPath).Path
if ([string]::IsNullOrWhiteSpace($OutDir)) {
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($resolvedInput)
    $parentDir = Split-Path -Parent $resolvedInput
    $OutDir = Join-Path $parentDir ($baseName + "_parsed")
}
if (-not (Test-Path -LiteralPath $OutDir)) {
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
}

$workDir = $resolvedInput
$isTempExtract = $false
if ((Test-Path -LiteralPath $resolvedInput -PathType Leaf) -and $resolvedInput.ToLower().EndsWith(".zip")) {
    $workDir = Join-Path $OutDir "_extracted"
    if (Test-Path -LiteralPath $workDir) { Remove-Item -Recurse -Force -LiteralPath $workDir }
    [System.IO.Compression.ZipFile]::ExtractToDirectory($resolvedInput, $workDir)
    $isTempExtract = $true
}

# Locate candidate HTML files
$htmlFiles = @()
if (Test-Path -LiteralPath $workDir -PathType Leaf) {
    $htmlFiles = @(Get-Item -LiteralPath $workDir)
} else {
    $htmlFiles = @(Get-ChildItem -LiteralPath $workDir -Recurse -File -Filter "*.html" | Sort-Object Length -Descending)
}
if ($htmlFiles.Count -eq 0) {
    Write-Error "No .html report file found under: $workDir"
    exit 1
}

# Detect engine and target HTML
$detectedEngine = $Engine
$targetHtml = $null
$htmlContent = ""

foreach ($hf in $htmlFiles) {
    $txt = [System.IO.File]::ReadAllText($hf.FullName, [Text.Encoding]::UTF8)
    if (($detectedEngine -eq "auto" -or $detectedEngine -eq "paperyy") -and $txt.Contains('{"title":') -and $txt.Contains('"paragraphs":')) {
        $detectedEngine = "paperyy"
        $targetHtml = $hf
        $htmlContent = $txt
        break
    }
    if (($detectedEngine -eq "auto" -or $detectedEngine -eq "vip") -and ($txt -match '维普AIGC|AIGC检测风险值|AIGC风险测评')) {
        $detectedEngine = "vip"
        $targetHtml = $hf
        $htmlContent = $txt
        break
    }
}

if (-not $targetHtml) {
    Write-Error "Unable to recognize PaperYY or VIP AIGC report structure in HTML files under: $workDir"
    exit 1
}

Write-Output ("ENGINE_DETECTED: {0} | HTML: {1}" -f $detectedEngine.ToUpper(), $targetHtml.Name)

function Write-BigramLogOdds {
    param([string[]]$HighTexts, [string[]]$LowTexts, [int]$TopN)

    function Get-BgMap([string[]]$arr) {
        $map = @{}
        $tot = 0
        foreach ($s in $arr) {
            $chars = @([regex]::Matches($s, '[\u4e00-\u9fff]') | ForEach-Object { $_.Value })
            for ($i = 0; $i -lt ($chars.Count - 1); $i++) {
                $bg = $chars[$i] + $chars[$i + 1]
                if ($map.ContainsKey($bg)) { $map[$bg]++ } else { $map[$bg] = 1 }
                $tot++
            }
        }
        return @{ Map = $map; Total = $tot }
    }

    $bHi = Get-BgMap $HighTexts
    $bLo = Get-BgMap $LowTexts
    if ($bHi.Total -lt 50 -or $bLo.Total -lt 50) {
        Write-Output "BIGRAM_STATS: Insufficient HIGH or LOW Chinese text for log-odds comparison."
        return
    }

    Write-Output "`n=== TOP BIGRAMS ENRICHED IN HIGH (vs LOW) ==="
    $hiRows = foreach ($k in $bHi.Map.Keys) {
        if ($bHi.Map[$k] -ge 3) {
            $hRate = ($bHi.Map[$k] + 0.5) / ($bHi.Total + 100.0)
            $lCnt = if ($bLo.Map.ContainsKey($k)) { $bLo.Map[$k] } else { 0 }
            $lRate = ($lCnt + 0.5) / ($bLo.Total + 100.0)
            [PSCustomObject]@{ Bigram = $k; High = $bHi.Map[$k]; Low = $lCnt; Ratio = [Math]::Round($hRate / $lRate, 2) }
        }
    }
    $hiRows | Sort-Object Ratio -Descending | Select-Object -First $TopN | Format-Table -AutoSize

    Write-Output "=== TOP BIGRAMS ENRICHED IN LOW (vs HIGH) ==="
    $loRows = foreach ($k in $bLo.Map.Keys) {
        if ($bLo.Map[$k] -ge 4) {
            $lRate = ($bLo.Map[$k] + 0.5) / ($bLo.Total + 100.0)
            $hCnt = if ($bHi.Map.ContainsKey($k)) { $bHi.Map[$k] } else { 0 }
            $hRate = ($hCnt + 0.5) / ($bHi.Total + 100.0)
            [PSCustomObject]@{ Bigram = $k; Low = $bLo.Map[$k]; High = $hCnt; Ratio = [Math]::Round($lRate / $hRate, 2) }
        }
    }
    $loRows | Sort-Object Ratio -Descending | Select-Object -First $TopN | Format-Table -AutoSize
}

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

if ($detectedEngine -eq "paperyy") {
    $idx = $htmlContent.IndexOf('{"title":')
    $end = $htmlContent.IndexOf('</script>', $idx)
    if ($idx -lt 0 -or $end -le $idx) {
        Write-Error "Failed to locate JSON block inside PaperYY HTML."
        exit 1
    }
    $jsonStr = $htmlContent.Substring($idx, $end - $idx).Trim().TrimEnd(';')
    $jsonOut = Join-Path $OutDir "report.json"
    [System.IO.File]::WriteAllText($jsonOut, $jsonStr, $utf8NoBom)

    $obj = $jsonStr | ConvertFrom-Json
    $estScore = [Math]::Round([double]$obj.high + 0.25 * [double]$obj.medium, 2)
    Write-Output "=== PAPERYY SUMMARY ==="
    Write-Output ("Score={0}% (FormulaEst={1}%) | High={2}% | Medium={3}% | Low={4}% | Unchecked={5}% | WordCount={6}" -f $obj.score, $estScore, $obj.high, $obj.medium, $obj.low, $obj.unchecked, $obj.wordCount)

    $sb = New-Object System.Text.StringBuilder
    $cHigh = 0; $cMed = 0; $cLow = 0; $cUnc = 0
    $highTexts = New-Object System.Collections.Generic.List[string]
    $lowTexts  = New-Object System.Collections.Generic.List[string]
    $sectionMap = [ordered]@{}
    $curSection = "0_前置与摘要"
    $sectionMap[$curSection] = 0

    $pIdx = 0
    foreach ($p in $obj.paragraphs) {
        $pIdx++
        $parts = if ($p.parts) { $p.parts } else { @($p) }
        foreach ($pt in $parts) {
            $lvl = if ($pt.level) { $pt.level } elseif ($pt.type) { $pt.type } else { "unchecked" }
            $txt = ($pt.text -replace '\r?\n', ' ').Trim()

            # Track section headings automatically for generic papers
            if ($lvl -eq "unchecked" -and $txt.Length -le 50 -and $txt -match '^(\d+(\.\d+)*\s+[\u4e00-\u9fff]|参考文献|致谢|附录)') {
                $curSection = $txt
                if (-not $sectionMap.Contains($curSection)) { $sectionMap[$curSection] = 0 }
            }

            $line = ("P{0:D3} [{1,-10}] len={2,4} | {3}" -f $pIdx, $lvl, $txt.Length, $txt)
            [void]$sb.AppendLine($line)
            switch ($lvl) {
                "high" {
                    $cHigh++
                    $highTexts.Add($txt)
                    $sectionMap[$curSection] += $txt.Length
                }
                "medium" { $cMed++ }
                "low" {
                    $cLow++
                    if (([regex]::Matches($txt, '[\u4e00-\u9fff]')).Count -ge 25) { $lowTexts.Add($txt) }
                }
                default { $cUnc++ }
            }
        }
    }

    $partsOut = Join-Path $OutDir "parts.txt"
    [System.IO.File]::WriteAllText($partsOut, $sb.ToString(), $utf8NoBom)

    Write-Output ("CHUNK_COUNTS: HIGH={0} | MED={1} | LOW={2} | UNCHECKED={3}" -f $cHigh, $cMed, $cLow, $cUnc)
    Write-Output "`n=== HIGH RISK DISTRIBUTION BY SECTION ==="
    $totHighChars = ($sectionMap.Values | Measure-Object -Sum).Sum
    foreach ($k in $sectionMap.Keys) {
        if ($sectionMap[$k] -gt 0) {
            $pct = if ([double]$obj.wordCount -gt 0) { [Math]::Round($sectionMap[$k] * 100.0 / [double]$obj.wordCount, 2) } else { 0 }
            Write-Output ("  {0,-36} : {1,5} chars (~{2:F2}% of doc)" -f $k, $sectionMap[$k], $pct)
        }
    }
    Write-Output ("  TOTAL_HIGH_CHARS = {0}" -f $totHighChars)

    Write-BigramLogOdds -HighTexts $highTexts.ToArray() -LowTexts $lowTexts.ToArray() -TopN $TopBigrams
    Write-Output ("`nOUTPUT_FILES: parts={0} | json={1}" -f $partsOut, $jsonOut)
}
elseif ($detectedEngine -eq "vip") {
    Write-Output "=== VIP (维普 r729) SUMMARY ==="
    $scoreMatch = [regex]::Match($htmlContent, 'r729-score-center[^>]*><b>([\d\.]+)<span')
    $vipScore = if ($scoreMatch.Success) { $scoreMatch.Groups[1].Value + "%" } else { "Unknown" }

    $plain = [regex]::Replace($htmlContent, '<script[^>]*>.*?</script>', '', 'Singleline')
    $plain = [regex]::Replace($plain, '<style[^>]*>.*?</style>', '', 'Singleline')
    $plain = [regex]::Replace($plain, '<[^>]+>', "`n")
    $plain = [regex]::Replace($plain, '\s*\r?\n\s*', "`n")
    $summaryLines = @($plain -split "`n" | Where-Object { $_ -match '(系统共形成|风险较高的章节|整体判定为|中度风险|轻度风险|高风险)' } | Select-Object -Unique | Select-Object -First 8)
    Write-Output ("VIP_RISK_SCORE: {0}" -f $vipScore)
    $summaryLines | ForEach-Object { Write-Output ("  " + $_) }

    # Parse R729_SPANS JSON object
    $spanMeta = @{}
    $mSpans = [regex]::Match($htmlContent, 'var\s+R729_SPANS\s*=\s*(\{[\s\S]*?\})\s*;')
    if ($mSpans.Success) {
        $spanJson = $mSpans.Groups[1].Value
        [System.IO.File]::WriteAllText((Join-Path $OutDir "vip_spans.json"), $spanJson, $utf8NoBom)
        try {
            $parsedObj = $spanJson | ConvertFrom-Json
            foreach ($prop in $parsedObj.PSObject.Properties) {
                $spanMeta[$prop.Name] = $prop.Value
            }
        } catch {
            Write-Warning "Failed to parse R729_SPANS JSON directly; continuing with HTML spans."
        }
    }

    # Extract span texts linked via data-span-id="<id>"
    $spanTagMatches = [regex]::Matches($htmlContent, '<span[^>]*data-span-id="([a-f0-9]+)"[^>]*>([\s\S]*?)</span>')
    $sb = New-Object System.Text.StringBuilder
    $highTexts = New-Object System.Collections.Generic.List[string]
    $lowTexts  = New-Object System.Collections.Generic.List[string]
    $secMap    = [ordered]@{}
    $intvMap   = @{}
    $cHigh = 0; $cMed = 0; $cLow = 0
    $idx = 0

    foreach ($sm in $spanTagMatches) {
        $sid = $sm.Groups[1].Value
        $innerHtml = $sm.Groups[2].Value
        $txt = [System.Net.WebUtility]::HtmlDecode(([regex]::Replace($innerHtml, '<[^>]+>', '') -replace '\s+', ' ')).Trim()
        if ($txt.Length -lt 10) { continue }
        $idx++

        $lvl = "low"
        $secTitle = "未分组"
        $intvLbl  = ""
        if ($spanMeta.ContainsKey($sid)) {
            $meta = $spanMeta[$sid]
            if ($meta.section_title) { $secTitle = [string]$meta.section_title }
            if ($meta.ai_intervention_label) { $intvLbl = [string]$meta.ai_intervention_label }
            $fr = if ($null -ne $meta.final_risk) { [double]$meta.final_risk } else { 0.0 }
            $cat = if ($meta.category) { [string]$meta.category } else { "" }
            if ($cat -eq "ai" -or $fr -ge 0.50) { $lvl = "high" }
            elseif ($cat -eq "mixed" -or $fr -ge 0.30) { $lvl = "medium" }
            else { $lvl = "low" }
        }

        [void]$sb.AppendLine(("P{0:D3} [{1,-10}] len={2,4} | {3}" -f $idx, $lvl, $txt.Length, $txt))
        switch ($lvl) {
            "high" {
                $cHigh++
                $highTexts.Add($txt)
                if (-not $secMap.Contains($secTitle)) { $secMap[$secTitle] = 0 }
                $secMap[$secTitle] += $txt.Length
                if (-not [string]::IsNullOrWhiteSpace($intvLbl)) {
                    if ($intvMap.ContainsKey($intvLbl)) { $intvMap[$intvLbl]++ } else { $intvMap[$intvLbl] = 1 }
                }
            }
            "medium" { $cMed++ }
            default  { $cLow++; $lowTexts.Add($txt) }
        }
    }

    $vipSummaryOut = Join-Path $OutDir "vip_summary.txt"
    [System.IO.File]::WriteAllText($vipSummaryOut, (("VIP_RISK_SCORE: $vipScore`r`n") + ($summaryLines -join "`r`n")), $utf8NoBom)
    $partsOut = Join-Path $OutDir "parts.txt"
    [System.IO.File]::WriteAllText($partsOut, $sb.ToString(), $utf8NoBom)

    Write-Output ("VIP_SPANS: Total={0} | HIGH={1} | MED={2} | LOW={3}" -f $idx, $cHigh, $cMed, $cLow)
    if ($secMap.Count -gt 0) {
        Write-Output "`n=== VIP HIGH RISK DISTRIBUTION BY SECTION ==="
        foreach ($k in $secMap.Keys) {
            Write-Output ("  {0,-36} : {1,5} chars" -f $k, $secMap[$k])
        }
    }
    if ($intvMap.Count -gt 0) {
        Write-Output "`n=== VIP HIGH INTERVENTION TYPES ==="
        $intvMap.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object {
            Write-Output ("  {0,-20} : {1} spans" -f $_.Key, $_.Value)
        }
    }
    Write-BigramLogOdds -HighTexts $highTexts.ToArray() -LowTexts $lowTexts.ToArray() -TopN $TopBigrams
    Write-Output ("`nOUTPUT_FILES: parts={0} | summary={1}" -f $partsOut, $vipSummaryOut)
}
