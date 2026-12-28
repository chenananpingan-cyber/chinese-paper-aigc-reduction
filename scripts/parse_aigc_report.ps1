<#
.SYNOPSIS
    Parse PaperYY, VIP (维普 r729), or CNKI (知网) AIGC report (.zip / folder / .html / .txt) with cross-round diffing (v2.3.0).
.DESCRIPTION
    Auto-detects PaperYY, VIP r729, or CNKI report format, guards against Zip-Slip path traversal,
    uses balanced-brace JSON extraction for PaperYY and VIP R729_SPANS/R729_IMAGES, accurately
    extracts VIP r729 analysis text (without popover legend noise), merges multi-paragraph spans
    sharing the same data-span-id, applies strict final_risk > 0.50 / > 0.30 tiering, extracts
    official chapter tables & AI image checks, prints Chinese bigram log-odds, and compares against
    a previous round's parts.txt (-PrevPartsPath) using exact prefix + 4-gram fuzzy overlap (>= 0.25).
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
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path -LiteralPath $ReportPath)) {
    Write-Error "ReportPath not found: $ReportPath"
    exit 1
}

function Expand-ZipSafe {
    param([string]$ZipPath, [string]$DestDir)
    New-Item -ItemType Directory -Path $DestDir -Force | Out-Null
    $destFull = [System.IO.Path]::GetFullPath($DestDir)
    if (-not $destFull.EndsWith([System.IO.Path]::DirectorySeparatorChar)) {
        $destFull = $destFull + [System.IO.Path]::DirectorySeparatorChar
    }
    $zp = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)
    try {
        foreach ($ent in $zp.Entries) {
            $norm = $ent.FullName.Replace('\', '/')
            if ($norm.StartsWith('/') -or ($norm -split '/' | Where-Object { $_ -eq '..' }).Count -gt 0) {
                throw "Unsafe ZIP entry path detected (Zip-Slip): $($ent.FullName)"
            }
            $target = [System.IO.Path]::GetFullPath((Join-Path $DestDir $norm))
            if (-not $target.StartsWith($destFull, [System.StringComparison]::OrdinalIgnoreCase)) {
                throw "Unsafe ZIP entry escapes target directory: $($ent.FullName)"
            }
            if ($norm.EndsWith('/')) {
                New-Item -ItemType Directory -Path $target -Force | Out-Null
            } else {
                $pDir = Split-Path -Parent $target
                if (-not [string]::IsNullOrWhiteSpace($pDir) -and (-not (Test-Path -LiteralPath $pDir))) {
                    New-Item -ItemType Directory -Path $pDir -Force | Out-Null
                }
                [System.IO.Compression.ZipFileExtensions]::ExtractToFile($ent, $target, $true)
            }
        }
    } finally {
        $zp.Dispose()
    }
}

function Extract-BalancedJsonObject {
    param([string]$Source, [int]$StartIdx)
    $depth = 0
    $inStr = $false
    $esc = $false
    for ($i = $StartIdx; $i -lt $Source.Length; $i++) {
        $ch = $Source[$i]
        if ($inStr) {
            if ($esc) { $esc = $false }
            elseif ($ch -eq '\') { $esc = $true }
            elseif ($ch -eq '"') { $inStr = $false }
        } else {
            if ($ch -eq '"') { $inStr = $true }
            elseif ($ch -eq '{') { $depth++ }
            elseif ($ch -eq '}') {
                $depth--
                if ($depth -eq 0) {
                    return $Source.Substring($StartIdx, $i - $StartIdx + 1)
                }
            }
        }
    }
    return $null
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
    try {
        Expand-ZipSafe -ZipPath $resolvedInput -DestDir $workDir
    } catch {
        Write-Error $_.Exception.Message
        exit 1
    }
}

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

function Get-Cjk4Grams {
    param([string]$cjk)
    $hs = New-Object System.Collections.Generic.HashSet[string]
    if ($cjk.Length -ge 4) {
        for ($i = 0; $i -le ($cjk.Length - 4); $i++) { [void]$hs.Add($cjk.Substring($i, 4)) }
    }
    return ,$hs
}

function Test-ChunkSimilar {
    param([string]$cjkA, $gA, [string]$cjkB, $gB)
    if ($cjkA.Length -ge 8 -and $cjkB.Length -ge 8) {
        $pA = if ($cjkA.Length -ge 16) { $cjkA.Substring(0, 16) } else { $cjkA }
        $pB = if ($cjkB.Length -ge 16) { $cjkB.Substring(0, 16) } else { $cjkB }
        if ($pA -eq $pB) { return $true }
    }
    $denom = [Math]::Min($gA.Count, $gB.Count)
    if ($denom -ge 8) {
        $overlap = 0
        foreach ($g in $gA) { if ($gB.Contains($g)) { $overlap++ } }
        if (($overlap / [double]$denom) -ge 0.25) { return $true }
    }
    return $false
}

function Run-CrossRoundDiff {
    param([string]$CurrentPartsPath, [string]$PreviousPartsPath, [string]$OutputDir)
    if ([string]::IsNullOrWhiteSpace($PreviousPartsPath) -or (-not (Test-Path -LiteralPath $PreviousPartsPath))) { return }

    $prevItems = New-Object System.Collections.Generic.List[object]
    foreach ($l in (Get-Content -LiteralPath $PreviousPartsPath -Encoding UTF8)) {
        if ($l -match '^P\d+\s+\[high\s*\]\s+len=\s*\d+\s+\|\s+(.*)$') {
            $cjk = ([regex]::Matches($Matches[1].Trim(), '[\u4e00-\u9fff]') | ForEach-Object { $_.Value }) -join ''
            if ($cjk.Length -ge 8) {
                $prevItems.Add([PSCustomObject]@{ Cjk = $cjk; Grams = (Get-Cjk4Grams $cjk) })
            }
        }
    }

    $stubborn = New-Object System.Collections.Generic.List[string]
    $newHigh  = New-Object System.Collections.Generic.List[string]
    $matchedPrev = New-Object System.Collections.Generic.HashSet[int]

    foreach ($l in (Get-Content -LiteralPath $CurrentPartsPath -Encoding UTF8)) {
        if ($l -match '^(P\d+)\s+\[high\s*\]\s+len=\s*(\d+)\s+\|\s+(.*)$') {
            $cjk = ([regex]::Matches($Matches[3].Trim(), '[\u4e00-\u9fff]') | ForEach-Object { $_.Value }) -join ''
            $grams = Get-Cjk4Grams $cjk
            $isPersist = $false
            for ($pi = 0; $pi -lt $prevItems.Count; $pi++) {
                if (Test-ChunkSimilar $cjk $grams $prevItems[$pi].Cjk $prevItems[$pi].Grams) {
                    $isPersist = $true
                    [void]$matchedPrev.Add($pi)
                }
            }
            if ($isPersist) { $stubborn.Add("[STUBBORN] " + $l) }
            else { $newHigh.Add("[NEW_HIGH] " + $l) }
        }
    }

    $fixedCnt = $prevItems.Count - $matchedPrev.Count
    $stubOut = Join-Path $OutputDir "stubborn_parts.txt"
    [System.IO.File]::WriteAllText($stubOut, (($stubborn + $newHigh) -join "`r`n"), $utf8NoBom)
    Write-Output "`n=== CROSS-ROUND DIFF (vs Previous Report) ==="
    Write-Output ("STUBBORN_PERSISTENT={0} | NEW_HIGH={1} | FIXED_OR_CHANGED={2} | Out={3}" -f $stubborn.Count, $newHigh.Count, $fixedCnt, $stubOut)
}

$partsOut = Join-Path $OutDir "parts.txt"

if ($detectedEngine -eq "paperyy") {
    $idx = $rawContent.IndexOf('{"title":')
    if ($idx -lt 0) { Write-Error "Failed to locate JSON block inside PaperYY HTML."; exit 1 }
    $jsonStr = Extract-BalancedJsonObject -Source $rawContent -StartIdx $idx
    if ([string]::IsNullOrWhiteSpace($jsonStr)) { Write-Error "Failed to extract balanced JSON object inside PaperYY HTML."; exit 1 }
    $jsonOut = Join-Path $OutDir "report.json"
    [System.IO.File]::WriteAllText($jsonOut, $jsonStr, $utf8NoBom)

    $obj = ConvertFrom-Json -InputObject $jsonStr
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
    Write-Output ("VIP_RISK_SCORE: {0}" -f $vipScore)

    $discMatch = [regex]::Match($rawContent, 'aria-label="([^"]*AI\s*使用说明[^"]*)"')
    $aiDisclosure = if ($discMatch.Success) { [System.Net.WebUtility]::HtmlDecode($discMatch.Groups[1].Value).Trim() } else { "N/A" }
    Write-Output ("VIP_AI_DISCLOSURE: {0}" -f $aiDisclosure)

    $summaryLines = New-Object System.Collections.Generic.List[string]
    $mAna = [regex]::Match($rawContent, '<div[^>]*class="[^"]*r729-analysis-text[^"]*"[^>]*>([\s\S]*?)</div>')
    if ($mAna.Success) {
        $anaTxt = [System.Net.WebUtility]::HtmlDecode(([regex]::Replace($mAna.Groups[1].Value, '<[^>]+>', '') -replace '\s+', ' ')).Trim()
        if (-not [string]::IsNullOrWhiteSpace($anaTxt)) { $summaryLines.Add($anaTxt) }
    }
    if ($summaryLines.Count -eq 0) {
        $cleaned = [regex]::Replace($rawContent, '<script[^>]*>.*?</script>', '', 'Singleline')
        $cleaned = [regex]::Replace($cleaned, '<style[^>]*>.*?</style>', '', 'Singleline')
        $cleaned = [regex]::Replace($cleaned, '<div[^>]*class="[^"]*r729-grade-popover[^"]*"[\s\S]*?</p>\s*</div>\s*</div>', '')
        $cleaned = [regex]::Replace($cleaned, '</(?:p|div|li|tr|h[1-6])>|<br\s*/?>', "`n", 'IgnoreCase')
        $plain = [System.Net.WebUtility]::HtmlDecode([regex]::Replace($cleaned, '<[^>]+>', ''))
        $seenS = New-Object System.Collections.Generic.HashSet[string]
        foreach ($rawLn in ($plain -split "`n")) {
            $ln = ($rawLn -replace '\s+', ' ').Trim()
            if ([string]::IsNullOrWhiteSpace($ln) -or $seenS.Contains($ln)) { continue }
            if ($ln -match '全文等级按AI风险值区间展示|存在较明显且集中的高风险特征，需重点核验') { continue }
            if ($ln -match '(?:系统共形成|风险较高的章节|整体判定为|低风险|中度风险|轻度风险|高风险)') {
                [void]$seenS.Add($ln)
                $summaryLines.Add($ln)
                if ($summaryLines.Count -ge 6) { break }
            }
        }
    }
    foreach ($sl in $summaryLines) { Write-Output ("  " + $sl) }

    # Official chapter distribution table (<section id="r729-chapters">)
    $chapterRows = New-Object System.Collections.Generic.List[object]
    $mChap = [regex]::Match($rawContent, '<section[^>]*id="r729-chapters"[^>]*>([\s\S]*?)</section>')
    if ($mChap.Success) {
        $mTbody = [regex]::Match($mChap.Groups[1].Value, '<tbody>([\s\S]*?)</tbody>')
        $tbodyHtml = if ($mTbody.Success) { $mTbody.Groups[1].Value } else { $mChap.Groups[1].Value }
        foreach ($trM in [regex]::Matches($tbodyHtml, '<tr([^>]*)>([\s\S]*?)</tr>')) {
            $trAttrs = $trM.Groups[1].Value
            $trBody  = $trM.Groups[2].Value
            $isChild = $trAttrs.Contains('data-r729-child=')
            $mCt = [regex]::Match($trBody, 'data-r729-chapter-title[^>]*>([\s\S]*?)</span>')
            $numMs = [regex]::Matches($trBody, '<td[^>]*class="[^"]*r729-chapter-num[^"]*"[^>]*>\s*(\d+)\s*</td>')
            $mRt = [regex]::Match($trBody, 'class="[^"]*r729-risk-line[^"]*"[\s\S]*?<b>([\d\.]+%)</b>')
            if ($mCt.Success -and $numMs.Count -ge 2 -and $mRt.Success) {
                $cName = [System.Net.WebUtility]::HtmlDecode([regex]::Replace($mCt.Groups[1].Value, '<[^>]+>', '')).Trim()
                $chapterRows.Add([PSCustomObject]@{
                    IsChild = $isChild
                    Name    = $cName
                    Suspect = [int]$numMs[0].Groups[1].Value
                    Normal  = [int]$numMs[1].Groups[1].Value
                    Ratio   = $mRt.Groups[1].Value
                })
            }
        }
    }

    function Extract-VipJsMap {
        param([string]$VarName)
        $mv = [regex]::Match($rawContent, "var\s+$VarName\s*=\s*")
        if (-not $mv.Success) { return @{ Map = @{}; Raw = $null } }
        $braceIdx = $rawContent.IndexOf('{', $mv.Index + $mv.Length)
        if ($braceIdx -lt 0) { return @{ Map = @{}; Raw = $null } }
        $jsRaw = Extract-BalancedJsonObject -Source $rawContent -StartIdx $braceIdx
        if ([string]::IsNullOrWhiteSpace($jsRaw)) { return @{ Map = @{}; Raw = $null } }
        $resMap = @{}
        try {
            $parsedObj = ConvertFrom-Json -InputObject $jsRaw
            if ($null -ne $parsedObj) {
                foreach ($prop in $parsedObj.PSObject.Properties) { $resMap[$prop.Name] = $prop.Value }
            }
        } catch { Write-Warning "Failed to parse $VarName JSON directly." }
        return @{ Map = $resMap; Raw = $jsRaw }
    }

    $spanExtract = Extract-VipJsMap -VarName "R729_SPANS"
    $spanMeta = $spanExtract.Map
    if ($spanExtract.Raw) {
        [System.IO.File]::WriteAllText((Join-Path $OutDir "vip_spans.json"), $spanExtract.Raw, $utf8NoBom)
    }

    $imgExtract = Extract-VipJsMap -VarName "R729_IMAGES"
    $imgMeta = $imgExtract.Map
    if ($imgMeta.Count -gt 0 -and $imgExtract.Raw) {
        [System.IO.File]::WriteAllText((Join-Path $OutDir "vip_images.json"), $imgExtract.Raw, $utf8NoBom)
    }

    # Merge multi-paragraph <span data-span-id="..."> nodes sharing the same VIP span ID
    $mergedSpans = [ordered]@{}
    foreach ($sm in [regex]::Matches($rawContent, '<span[^>]*data-span-id="([a-f0-9]+)"[^>]*>([\s\S]*?)</span>')) {
        $sid = $sm.Groups[1].Value
        $piece = [System.Net.WebUtility]::HtmlDecode(([regex]::Replace($sm.Groups[2].Value, '<[^>]+>', '') -replace '\s+', ' ')).Trim()
        if ([string]::IsNullOrWhiteSpace($piece)) { continue }
        if (-not $mergedSpans.Contains($sid)) {
            $mergedSpans[$sid] = New-Object System.Collections.Generic.List[string]
        }
        $mergedSpans[$sid].Add($piece)
    }

    $sb = New-Object System.Text.StringBuilder
    $highTexts = New-Object System.Collections.Generic.List[string]
    $lowTexts  = New-Object System.Collections.Generic.List[string]
    $detailLines = New-Object System.Collections.Generic.List[string]
    $secMap = [ordered]@{}; $intvMap = @{}
    $cHigh = 0; $cMed = 0; $cLow = 0; $idx = 0

    foreach ($sid in $mergedSpans.Keys) {
        $txt = ($mergedSpans[$sid] -join ' ').Trim()
        if ($txt.Length -lt 10) { continue }
        $idx++
        $lvl = "low"; $secTitle = "未分组"; $intvLbl = "无"; $roleLbl = "未分类"; $fr = 0.0; $apVal = 0.0
        if ($spanMeta.ContainsKey($sid)) {
            $meta = $spanMeta[$sid]
            if ($meta.section_title) { $secTitle = [string]$meta.section_title }
            if ($meta.ai_intervention_label) { $intvLbl = [string]$meta.ai_intervention_label }
            if ($meta.rhetorical_role_label) { $roleLbl = [string]$meta.rhetorical_role_label }
            if ($null -ne $meta.ai_prob) { $apVal = [double]$meta.ai_prob }
            $cat = if ($meta.category) { [string]$meta.category } else { "" }
            if ($null -ne $meta.final_risk) {
                $fr = [double]$meta.final_risk
                if ($fr -gt 0.50) { $lvl = "high" }
                elseif ($fr -gt 0.30) { $lvl = "medium" }
                else { $lvl = "low" }
            } else {
                if ($cat -eq "ai") { $lvl = "high" }
                elseif ($cat -eq "mixed") { $lvl = "medium" }
                else { $lvl = "low" }
            }
        }
        [void]$sb.AppendLine(("P{0:D3} [{1,-10}] len={2,4} | {3}" -f $idx, $lvl, $txt.Length, $txt))
        if ($lvl -eq "high" -or $lvl -eq "medium") {
            $snip = if ($txt.Length -gt 55) { $txt.Substring(0, 55) + "..." } else { $txt }
            $detailLines.Add(("  P{0:D3} [{1,-6}] risk={2,5:F2}% ai_p={3,5:F2}% | intv={4} | role={5} | sec={6} | len={7} | {8}" -f $idx, $lvl, ($fr * 100.0), ($apVal * 100.0), $intvLbl, $roleLbl, $secTitle, $txt.Length, $snip))
        }
        switch ($lvl) {
            "high" {
                $cHigh++; $highTexts.Add($txt)
                if (-not $secMap.Contains($secTitle)) { $secMap[$secTitle] = 0 }
                $secMap[$secTitle] += $txt.Length
                if (-not [string]::IsNullOrWhiteSpace($intvLbl) -and $intvLbl -ne "无") {
                    if ($intvMap.ContainsKey($intvLbl)) { $intvMap[$intvLbl]++ } else { $intvMap[$intvLbl] = 1 }
                }
            }
            "medium" { $cMed++ }
            default  { $cLow++; $lowTexts.Add($txt) }
        }
    }

    $sumFileLines = New-Object System.Collections.Generic.List[string]
    $sumFileLines.Add("VIP_RISK_SCORE: $vipScore")
    $sumFileLines.Add("VIP_AI_DISCLOSURE: $aiDisclosure")
    foreach ($sl in $summaryLines) { $sumFileLines.Add($sl) }
    if ($chapterRows.Count -gt 0) {
        $sumFileLines.Add("`r`n=== VIP OFFICIAL CHAPTER RISK TABLE ===")
        foreach ($cr in $chapterRows) {
            $pref = if ($cr.IsChild) { "    - " } else { "  " }
            $sumFileLines.Add(("{0}{1,-34} | Suspect={2,2} | Normal={3,2} | Risk={4}" -f $pref, $cr.Name, $cr.Suspect, $cr.Normal, $cr.Ratio))
        }
    }
    if ($detailLines.Count -gt 0) {
        $sumFileLines.Add("`r`n=== VIP HIGH & MEDIUM RISK SPANS DETAIL ===")
        foreach ($dl in $detailLines) { $sumFileLines.Add($dl) }
    }

    $vipSummaryOut = Join-Path $OutDir "vip_summary.txt"
    [System.IO.File]::WriteAllText($vipSummaryOut, ($sumFileLines -join "`r`n") + "`r`n", $utf8NoBom)
    [System.IO.File]::WriteAllText($partsOut, $sb.ToString(), $utf8NoBom)

    Write-Output ("VIP_SPANS: Total={0} (MetaTotal={1}) | HIGH={2} | MED={3} | LOW={4}" -f $idx, $spanMeta.Count, $cHigh, $cMed, $cLow)
    if ($chapterRows.Count -gt 0) {
        Write-Output "`n=== VIP OFFICIAL CHAPTER RISK TABLE ==="
        foreach ($cr in $chapterRows) {
            $pref = if ($cr.IsChild) { "    - " } else { "  " }
            Write-Output ("{0}{1,-34} | Suspect={2,2} | Normal={3,2} | Risk={4}" -f $pref, $cr.Name, $cr.Suspect, $cr.Normal, $cr.Ratio)
        }
    }
    if ($detailLines.Count -gt 0) {
        Write-Output "`n=== VIP HIGH & MEDIUM RISK SPANS DETAIL ==="
        foreach ($dl in $detailLines) { Write-Output $dl }
    }
    if ($secMap.Count -gt 0) {
        Write-Output "`n=== VIP HIGH RISK DISTRIBUTION BY SECTION ==="
        foreach ($k in $secMap.Keys) { Write-Output ("  {0,-36} : {1,5} chars" -f $k, $secMap[$k]) }
    }
    if ($intvMap.Count -gt 0) {
        Write-Output "`n=== VIP HIGH INTERVENTION TYPES ==="
        $intvMap.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { Write-Output ("  {0,-20} : {1} spans" -f $_.Key, $_.Value) }
    }
    if ($imgMeta.Count -gt 0) {
        $flaggedImgs = New-Object System.Collections.Generic.List[string]
        foreach ($iid in $imgMeta.Keys) {
            $im = $imgMeta[$iid]
            if ($null -eq $im) { continue }
            $ilvl = ""
            if ($im.risk_level) { $ilvl = ([string]$im.risk_level).ToLower() }
            elseif ($im.level) { $ilvl = ([string]$im.level).ToLower() }
            elseif ($im.category) { $ilvl = ([string]$im.category).ToLower() }
            $ifr = if ($null -ne $im.final_risk) { [double]$im.final_risk } else { 0.0 }
            if ($ilvl -in @("high", "medium", "ai", "mixed") -or $ifr -gt 0.30) {
                $ilbl = if ($im.label) { [string]$im.label } elseif ($im.caption) { [string]$im.caption } else { "" }
                $flaggedImgs.Add(("  IMG {0} | level={1} | risk={2,5:F2}% | label={3}" -f $iid, $(if ($ilvl) { $ilvl } else { "flagged" }), ($ifr * 100.0), $ilbl))
            }
        }
        Write-Output ("`nVIP_IMAGES: Total={0} | Flagged={1}" -f $imgMeta.Count, $flaggedImgs.Count)
        foreach ($fi in $flaggedImgs) { Write-Output $fi }
    } else {
        Write-Output "`nVIP_IMAGES: Total=0 | Flagged=0"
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

    $mCnki = [regex]::Match($plain, '(?:疑似AI生成全文比例|AIGC检测结果|AI生成内容占比|疑似AIGC全文占比)[^0-9]{0,12}([\d.]+%)')
    $cnkiScore = if ($mCnki.Success) { $mCnki.Groups[1].Value } else { "Unknown" }
    Write-Output ("CNKI_RISK_SCORE: {0}" -f $cnkiScore)

    $lines = @($plain -split '\r?\n' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" })
    $sb = New-Object System.Text.StringBuilder
    $highTexts = New-Object System.Collections.Generic.List[string]
    $lowTexts  = New-Object System.Collections.Generic.List[string]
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
            switch ($curLvl) {
                "high"   { $cHigh++; $highTexts.Add($ln) }
                "medium" { $cMed++ }
                default  { $cLow++; $lowTexts.Add($ln) }
            }
        }
    }
    [System.IO.File]::WriteAllText($partsOut, $sb.ToString(), $utf8NoBom)
    Write-Output ("CNKI_SEGMENTS: Total={0} | HIGH={1} | MED={2} | LOW={3}" -f $idx, $cHigh, $cMed, $cLow)
    Write-BigramLogOdds -HighTexts $highTexts.ToArray() -LowTexts $lowTexts.ToArray() -TopN $TopBigrams
    Run-CrossRoundDiff -CurrentPartsPath $partsOut -PreviousPartsPath $PrevPartsPath -OutputDir $OutDir
    Write-Output ("OUTPUT_FILES: parts={0}" -f $partsOut)
}
