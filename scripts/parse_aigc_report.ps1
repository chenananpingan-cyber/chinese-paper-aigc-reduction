<#
.SYNOPSIS
    Parse PaperYY, VIP (维普 r729), or CNKI (知网) AIGC report (.zip / folder / .html / .txt) with cross-round diffing.
.DESCRIPTION
    Auto-detects PaperYY, VIP r729, or CNKI report format, extracts overall risk score,
    exports chunk-level parts.txt ([high]/[medium]/[low]/[unchecked]), prints section
    HIGH distribution heatmap, computes Chinese bigram log-odds between HIGH and LOW
    chunks, and optionally compares against a previous round's parts.txt (-PrevPartsPath)
    to tag STUBBORN_PERSISTENT, NEW_HIGH, and FIXED_GREEN fragments.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\parse_aigc_report.ps1 `
      -ReportPath ".\report_r2.zip" -OutDir ".\parsed_r2" -PrevPartsPath ".\parsed_r1\parts.txt"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$ReportPath,

    [string]$OutDir = "",

    [ValidateSet("auto", "paperyy", "vip", "cnki")]
    [string]$Engine = "auto",

    [string]$PrevPartsPath = "",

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
if ((Test-Path -LiteralPath $resolvedInput -PathType Leaf) -and $resolvedInput.ToLower().EndsWith(".zip")) {
    $workDir = Join-Path $OutDir "_extracted"
    if (Test-Path -LiteralPath $workDir) { Remove-Item -Recurse -Force -LiteralPath $workDir }
    [System.IO.Compression.ZipFile]::ExtractToDirectory($resolvedInput, $workDir)
}

# Locate candidate HTML or TXT report files
$candFiles = @()
if (Test-Path -LiteralPath $workDir -PathType Leaf) {
    $candFiles = @(Get-Item -LiteralPath $workDir)
} else {
    $candFiles = @(Get-ChildItem -LiteralPath $workDir -Recurse -File | Where-Object { $_.Extension -in ".html", ".htm", ".txt" } | Sort-Object Length -Descending)
}
if ($candFiles.Count -eq 0) {
    Write-Error "No .html/.txt report file found under: $workDir"
    exit 1
}

$detectedEngine = $Engine
$targetFile = $null
$rawContent = ""

foreach ($cf in $candFiles) {
    $txt = [System.IO.File]::ReadAllText($cf.FullName, [Text.Encoding]::UTF8)
    if (($detectedEngine -eq "auto" -or $detectedEngine -eq "paperyy") -and $txt.Contains('{"title":') -and $txt.Contains('"paragraphs":')) {
        $detectedEngine = "paperyy"; $targetFile = $cf; $rawContent = $txt; break
    }
    if (($detectedEngine -eq "auto" -or $detectedEngine -eq "vip") -and ($txt -match '维普AIGC|AIGC检测风险值|R729_SPANS')) {
        $detectedEngine = "vip"; $targetFile = $cf; $rawContent = $txt; break
    }
    if (($detectedEngine -eq "auto" -or $detectedEngine -eq "cnki") -and ($txt -match '知网|CNKI|AI特征显著|疑似AI生成')) {
        $detectedEngine = "cnki"; $targetFile = $cf; $rawContent = $txt; break
    }
}

if (-not $targetFile) {
    Write-Error "Unable to recognize PaperYY, VIP, or CNKI AIGC report structure under: $workDir"
    exit 1
}

Write-Output ("ENGINE_DETECTED: {0} | FILE: {1}" -f $detectedEngine.ToUpper(), $targetFile.Name)
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

function Write-BigramLogOdds {
    param([string[]]$HighTexts, [string[]]$LowTexts, [int]$TopN)
    function Get-BgMap([string[]]$arr) {
        $map = @{}; $tot = 0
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
    $bHi = Get-BgMap $HighTexts; $bLo = Get-BgMap $LowTexts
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

function Run-CrossRoundDiff {
    param([string]$CurrentPartsPath, [string]$PreviousPartsPath, [string]$OutputDir)
    if ([string]::IsNullOrWhiteSpace($PreviousPartsPath) -or (-not (Test-Path -LiteralPath $PreviousPartsPath))) { return }

    function Get-Sig([string]$t) {
        $cjk = ([regex]::Matches($t, '[\u4e00-\u9fff]') | ForEach-Object { $_.Value }) -join ''
        if ($cjk.Length -ge 16) { return $cjk.Substring(0, 16) }
        return $cjk
    }

    $prevHighSigs = New-Object System.Collections.Generic.HashSet[string]
    $prevHighList = New-Object System.Collections.Generic.List[string]
    foreach ($l in (Get-Content -LiteralPath $PreviousPartsPath -Encoding UTF8)) {
        if ($l -match '^P\d+\s+\[high\s*\]\s+len=\s*\d+\s+\|\s+(.*)$') {
            $txt = $Matches[1].Trim()
            $sig = Get-Sig $txt
            if ($sig.Length -ge 8) { [void]$prevHighSigs.Add($sig); $prevHighList.Add($txt) }
        }
    }

    $stubborn = New-Object System.Collections.Generic.List[string]
    $newHigh  = New-Object System.Collections.Generic.List[string]
    $curHighSigs = New-Object System.Collections.Generic.HashSet[string]

    foreach ($l in (Get-Content -LiteralPath $CurrentPartsPath -Encoding UTF8)) {
        if ($l -match '^(P\d+)\s+\[high\s*\]\s+len=\s*(\d+)\s+\|\s+(.*)$') {
            $txt = $Matches[3].Trim()
            $sig = Get-Sig $txt
            if ($sig.Length -ge 8) { [void]$curHighSigs.Add($sig) }
            $isPersist = $false
            if ($sig.Length -ge 8 -and $prevHighSigs.Contains($sig)) {
                $isPersist = $true
            } else {
                # Secondary check: share any 12-char CJK window with previous HIGH chunks
                $cjk = ([regex]::Matches($txt, '[\u4e00-\u9fff]') | ForEach-Object { $_.Value }) -join ''
                if ($cjk.Length -ge 24) {
                    $mid = $cjk.Substring([Math]::Floor($cjk.Length / 3), 12)
                    foreach ($pt in $prevHighList) {
                        $pc = ([regex]::Matches($pt, '[\u4e00-\u9fff]') | ForEach-Object { $_.Value }) -join ''
                        if ($pc.Contains($mid)) { $isPersist = $true; break }
                    }
                }
            }
            if ($isPersist) { $stubborn.Add("[STUBBORN] " + $l) }
            else { $newHigh.Add("[NEW_HIGH] " + $l) }
        }
    }

    $fixedCnt = 0
    foreach ($ps in $prevHighSigs) {
        if (-not $curHighSigs.Contains($ps)) { $fixedCnt++ }
    }

    $stubOut = Join-Path $OutputDir "stubborn_parts.txt"
    [System.IO.File]::WriteAllText($stubOut, (($stubborn + $newHigh) -join "`r`n"), $utf8NoBom)
    Write-Output "`n=== CROSS-ROUND DIFF (vs Previous Report) ==="
    Write-Output ("STUBBORN_PERSISTENT={0} | NEW_HIGH={1} | FIXED_OR_CHANGED={2} | Out={3}" -f $stubborn.Count, $newHigh.Count, $fixedCnt, $stubOut)
}

$partsOut = Join-Path $OutDir "parts.txt"

if ($detectedEngine -eq "paperyy") {
    $idx = $rawContent.IndexOf('{"title":')
    $end = $rawContent.IndexOf('</script>', $idx)
    if ($idx -lt 0 -or $end -le $idx) { Write-Error "Failed to locate JSON block inside PaperYY HTML."; exit 1 }
    $jsonStr = $rawContent.Substring($idx, $end - $idx).Trim().TrimEnd(';')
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
            if ($lvl -eq "unchecked" -and $txt.Length -le 50 -and $txt -match '^(\d+(\.\d+)*\s+[\u4e00-\u9fff]|参考文献|致谢|附录)') {
                $curSection = $txt
                if (-not $sectionMap.Contains($curSection)) { $sectionMap[$curSection] = 0 }
            }
            [void]$sb.AppendLine(("P{0:D3} [{1,-10}] len={2,4} | {3}" -f $pIdx, $lvl, $txt.Length, $txt))
            switch ($lvl) {
                "high"   { $cHigh++; $highTexts.Add($txt); $sectionMap[$curSection] += $txt.Length }
                "medium" { $cMed++ }
                "low"    { $cLow++; if (([regex]::Matches($txt, '[\u4e00-\u9fff]')).Count -ge 25) { $lowTexts.Add($txt) } }
                default  { $cUnc++ }
            }
        }
    }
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
    Run-CrossRoundDiff -CurrentPartsPath $partsOut -PreviousPartsPath $PrevPartsPath -OutputDir $OutDir
    Write-Output ("`nOUTPUT_FILES: parts={0} | json={1}" -f $partsOut, $jsonOut)
}
elseif ($detectedEngine -eq "vip") {
    Write-Output "=== VIP (维普 r729) SUMMARY ==="
    $scoreMatch = [regex]::Match($rawContent, 'r729-score-center[^>]*><b>([\d\.]+)<span')
    $vipScore = if ($scoreMatch.Success) { $scoreMatch.Groups[1].Value + "%" } else { "Unknown" }

    $plain = [regex]::Replace($rawContent, '<script[^>]*>.*?</script>', '', 'Singleline')
    $plain = [regex]::Replace($plain, '<style[^>]*>.*?</style>', '', 'Singleline')
    $plain = [regex]::Replace($plain, '<[^>]+>', "`n")
    $plain = [regex]::Replace($plain, '\s*\r?\n\s*', "`n")
    $summaryLines = @($plain -split "`n" | Where-Object { $_ -match '(系统共形成|风险较高的章节|整体判定为|中度风险|轻度风险|高风险)' } | Select-Object -Unique | Select-Object -First 8)
    Write-Output ("VIP_RISK_SCORE: {0}" -f $vipScore)
    $summaryLines | ForEach-Object { Write-Output ("  " + $_) }

    $spanMeta = @{}
    $mSpans = [regex]::Match($rawContent, 'var\s+R729_SPANS\s*=\s*(\{[\s\S]*?\})\s*;')
    if ($mSpans.Success) {
        $spanJson = $mSpans.Groups[1].Value
        [System.IO.File]::WriteAllText((Join-Path $OutDir "vip_spans.json"), $spanJson, $utf8NoBom)
        try {
            $parsedObj = $spanJson | ConvertFrom-Json
            foreach ($prop in $parsedObj.PSObject.Properties) { $spanMeta[$prop.Name] = $prop.Value }
        } catch { Write-Warning "Failed to parse R729_SPANS JSON directly." }
    }

    $spanTagMatches = [regex]::Matches($rawContent, '<span[^>]*data-span-id="([a-f0-9]+)"[^>]*>([\s\S]*?)</span>')
    $sb = New-Object System.Text.StringBuilder
    $highTexts = New-Object System.Collections.Generic.List[string]
    $lowTexts  = New-Object System.Collections.Generic.List[string]
    $secMap = [ordered]@{}; $intvMap = @{}
    $cHigh = 0; $cMed = 0; $cLow = 0; $idx = 0

    foreach ($sm in $spanTagMatches) {
        $sid = $sm.Groups[1].Value
        $txt = [System.Net.WebUtility]::HtmlDecode(([regex]::Replace($sm.Groups[2].Value, '<[^>]+>', '') -replace '\s+', ' ')).Trim()
        if ($txt.Length -lt 10) { continue }
        $idx++
        $lvl = "low"; $secTitle = "未分组"; $intvLbl = ""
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
                $cHigh++; $highTexts.Add($txt)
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
    [System.IO.File]::WriteAllText($partsOut, $sb.ToString(), $utf8NoBom)

    Write-Output ("VIP_SPANS: Total={0} | HIGH={1} | MED={2} | LOW={3}" -f $idx, $cHigh, $cMed, $cLow)
    if ($secMap.Count -gt 0) {
        Write-Output "`n=== VIP HIGH RISK DISTRIBUTION BY SECTION ==="
        foreach ($k in $secMap.Keys) { Write-Output ("  {0,-36} : {1,5} chars" -f $k, $secMap[$k]) }
    }
    if ($intvMap.Count -gt 0) {
        Write-Output "`n=== VIP HIGH INTERVENTION TYPES ==="
        $intvMap.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { Write-Output ("  {0,-20} : {1} spans" -f $_.Key, $_.Value) }
    }
    Write-BigramLogOdds -HighTexts $highTexts.ToArray() -LowTexts $lowTexts.ToArray() -TopN $TopBigrams
    Run-CrossRoundDiff -CurrentPartsPath $partsOut -PreviousPartsPath $PrevPartsPath -OutputDir $OutDir
    Write-Output ("`nOUTPUT_FILES: parts={0} | summary={1}" -f $partsOut, $vipSummaryOut)
}
elseif ($detectedEngine -eq "cnki") {
    Write-Output "=== CNKI (知网) SUMMARY ==="
    $plain = [regex]::Replace($rawContent, '<script[^>]*>.*?</script>', '', 'Singleline')
    $plain = [regex]::Replace($plain, '<style[^>]*>.*?</style>', '', 'Singleline')
    $plain = [regex]::Replace($plain, '<[^>]+>', "`n")
    $plain = [System.Net.WebUtility]::HtmlDecode($plain)
    $lines = @($plain -split '\r?\n' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" })

    $sb = New-Object System.Text.StringBuilder
    $curLvl = "low"
    $cHigh = 0; $cMed = 0; $cLow = 0; $idx = 0
    foreach ($ln in $lines) {
        if ($ln.Length -lt 40) {
            if ($ln -match '高度疑似|AI特征显著|重度疑似') { $curLvl = "high"; continue }
            if ($ln -match '中度疑似|轻度疑似|疑似AI') { $curLvl = "medium"; continue }
            if ($ln -match '未见明显|安全区间|非AI') { $curLvl = "low"; continue }
        }
        if ($ln.Length -ge 40 -and ([regex]::Matches($ln, '[\u4e00-\u9fff]')).Count -ge 20) {
            $idx++
            [void]$sb.AppendLine(("P{0:D3} [{1,-10}] len={2,4} | {3}" -f $idx, $curLvl, $ln.Length, $ln))
            switch ($curLvl) { "high" { $cHigh++ } "medium" { $cMed++ } default { $cLow++ } }
        }
    }
    [System.IO.File]::WriteAllText($partsOut, $sb.ToString(), $utf8NoBom)
    Write-Output ("CNKI_SEGMENTS: Total={0} | HIGH={1} | MED={2} | LOW={3}" -f $idx, $cHigh, $cMed, $cLow)
    Run-CrossRoundDiff -CurrentPartsPath $partsOut -PreviousPartsPath $PrevPartsPath -OutputDir $OutDir
    Write-Output ("OUTPUT_FILES: parts={0}" -f $partsOut)
}
