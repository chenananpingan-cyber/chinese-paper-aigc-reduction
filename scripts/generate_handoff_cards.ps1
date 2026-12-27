﻿<#
.SYNOPSIS
    Generate prioritized human-in-the-loop polish cards OR convert completed cards
    back into anchor-verified replacements.json for rewrite_docx_safe.ps1 (v2.2.0).
.DESCRIPTION
    Mode 1 (-PartsPath): Reads parts.txt or stubborn_parts.txt, merges adjacent HIGH
      fragments by paragraph ID (P###), ranks [STUBBORN] blocks first, and exports
      human_polish_cards.md with auto-extracted locked numbers, standard IDs, and citations.
    Mode 2 (-ToJson): Parses completed human_polish_cards.md, checks every locked
      number/standard/citation anchor was preserved by the author, and outputs
      replacements.json directly consumable by rewrite_docx_safe.ps1.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\generate_handoff_cards.ps1 `
      -PartsPath ".\parsed_r2\stubborn_parts.txt" -OutPath ".\human_polish_cards.md" -MaxCards 10
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\generate_handoff_cards.ps1 `
      -ToJson ".\human_polish_cards.md" -OutPath ".\replacements.json" -Strict
#>
[CmdletBinding()]
param(
    [string]$PartsPath = "",

    [string]$ToJson = "",

    [string]$OutPath = "",

    [int]$MaxCards = 10,

    [int]$MinLen = 50,

    [switch]$IncludeMedium,

    [switch]$Strict
)

$ErrorActionPreference = "Stop"
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

function Get-CardAnchors {
    param([string]$Txt)
    $cites = @([regex]::Matches($Txt, '\[\d+(?:[-,]\d+)*\]') | ForEach-Object { $_.Value } | Select-Object -Unique)
    $txtNoCite = $Txt -replace '\[\d+(?:[-,]\d+)*\]', ''
    $nums = @([regex]::Matches($txtNoCite, '[+−-]?\d+(?:\s+\d{3})*(?:\.\d+)?(?:\s*(?:%|℃|kg|t|MPa|kJ|mol|μm|km|d|h|L|m3|m2|Gt|kW·h|g/L|mg/kg))?') | ForEach-Object { $_.Value.Trim() } | Select-Object -Unique)
    $stds = @([regex]::Matches($Txt, 'GB(?:/T)?\s*\d+[—-]\d{4}|ISO\s*\d+:\d{4}') | ForEach-Object { $_.Value } | Select-Object -Unique)
    return @{ Nums = $nums; Stds = $stds; Cites = $cites }
}

if (-not [string]::IsNullOrWhiteSpace($ToJson)) {
    if (-not (Test-Path -LiteralPath $ToJson)) { Write-Error "Cards file not found: $ToJson"; exit 1 }
    $raw = [System.IO.File]::ReadAllText($ToJson, [Text.Encoding]::UTF8)
    $blocks = $raw -split '(?m)^(?=## Card \d+)'

    $reps = New-Object System.Collections.Generic.List[object]
    $skippedEmpty = 0
    $anchorViolations = 0

    foreach ($blk in $blocks) {
        $mHdr = [regex]::Match($blk.Trim(), '^## (Card \d+) \| 原段编号 `?([^`\s|]+)`?')
        if (-not $mHdr.Success) { continue }
        $cardLabel = "{0} ({1})" -f $mHdr.Groups[1].Value, $mHdr.Groups[2].Value

        $mOrig = [regex]::Match($blk, '\*\*原文（需手改）：\*\*\s*\r?\n((?:>.*\r?\n?)+)')
        if (-not $mOrig.Success) { continue }
        $origLines = @($mOrig.Groups[1].Value -split '\r?\n' | ForEach-Object { ($_ -replace '^>\s?', '').Trim() } | Where-Object { $_ -ne "" })
        $origText = ($origLines -join '')

        $mEdit = [regex]::Match($blk, '\*\*你的手改版（在此填写）：\*\*\s*\r?\n([\s\S]*?)(?:\r?\n---|\r?\n\*\*汇总\*\*|$)')
        $newLines = @()
        if ($mEdit.Success) {
            $newLines = @($mEdit.Groups[1].Value -split '\r?\n' | ForEach-Object { ($_ -replace '^>\s?', '').Trim() } | Where-Object { $_ -ne "" -and (-not $_.StartsWith("<!--")) })
        }
        $newText = ($newLines -join '').Trim()

        if ([string]::IsNullOrWhiteSpace($newText) -or $newText -eq $origText) {
            $skippedEmpty++
            continue
        }

        $anch = Get-CardAnchors -Txt $origText
        $missing = New-Object System.Collections.Generic.List[string]
        foreach ($a in ($anch.Cites + $anch.Stds)) {
            if (-not $newText.Contains($a)) { $missing.Add($a) }
        }
        $newCompact = $newText -replace '\s+', ''
        foreach ($n in $anch.Nums) {
            $nCompact = $n -replace '\s+', ''
            if ((-not $newText.Contains($n)) -and (-not $newCompact.Contains($nCompact))) {
                $missing.Add($n)
            }
        }
        if ($missing.Count -gt 0) {
            $anchorViolations++
            Write-Warning ("  ANCHOR_MISSING [{0}]: missing {1}" -f $cardLabel, ($missing -join ', '))
        }

        $sKey = if ($origText.Length -gt 24) { $origText.Substring(0, 24) } else { $origText }
        $reps.Add([PSCustomObject]@{
            card       = $cardLabel
            search_key = $sKey
            old_text   = $origText
            new_text   = $newText
        })
    }

    if ($Strict -and $anchorViolations -gt 0) {
        [Console]::Error.WriteLine(("STRICT_ABORT: {0} card(s) dropped locked anchors; JSON not written." -f $anchorViolations))
        exit 2
    }

    if ([string]::IsNullOrWhiteSpace($OutPath)) { $OutPath = ".\replacements.json" }
    $parentOut = Split-Path -Parent $OutPath
    if (-not [string]::IsNullOrWhiteSpace($parentOut) -and (-not (Test-Path -LiteralPath $parentOut))) {
        New-Item -ItemType Directory -Path $parentOut -Force | Out-Null
    }
    $repArr = $reps.ToArray()
    $jsonOut = if ($repArr.Count -eq 0) { "[]" } elseif ($repArr.Count -eq 1) { "[`r`n" + ($repArr[0] | ConvertTo-Json -Depth 4) + "`r`n]" } else { ConvertTo-Json -InputObject $repArr -Depth 4 }
    [System.IO.File]::WriteAllText($OutPath, $jsonOut, $utf8NoBom)
    Write-Output ("CARDS_TO_JSON_COMPLETE: {0} (Exported={1} | SkippedEmpty={2} | AnchorViolations={3})" -f $OutPath, $reps.Count, $skippedEmpty, $anchorViolations)
    exit 0
}

if ([string]::IsNullOrWhiteSpace($PartsPath)) {
    Write-Error "Provide either -PartsPath <parts.txt> or -ToJson <human_polish_cards.md>."
    exit 1
}
if (-not (Test-Path -LiteralPath $PartsPath)) {
    Write-Error "PartsPath not found: $PartsPath"
    exit 1
}

$lines = Get-Content -LiteralPath $PartsPath -Encoding UTF8
$paraGroups = [ordered]@{}

foreach ($line in $lines) {
    $isStubborn = $false
    $cleanLine = $line
    if ($cleanLine.StartsWith("[STUBBORN] ")) {
        $isStubborn = $true
        $cleanLine = $cleanLine.Substring(11)
    } elseif ($cleanLine.StartsWith("[NEW_HIGH] ")) {
        $cleanLine = $cleanLine.Substring(11)
    }

    if ($cleanLine -match '^(P\d+)\s+\[(high|medium)\s*\]\s+len=\s*(\d+)\s+\|\s+(.*)$') {
        $pidTag = $Matches[1]
        $lvl    = $Matches[2]
        $txt    = $Matches[4].Trim()
        if ($lvl -eq "medium" -and (-not $IncludeMedium)) { continue }

        if (-not $paraGroups.Contains($pidTag)) {
            $paraGroups[$pidTag] = [PSCustomObject]@{
                ParaId     = $pidTag
                Level      = $lvl
                IsStubborn = $isStubborn
                Text       = $txt
            }
        } else {
            $paraGroups[$pidTag].Text = ($paraGroups[$pidTag].Text + $txt)
            if ($lvl -eq "high") { $paraGroups[$pidTag].Level = "high" }
            if ($isStubborn) { $paraGroups[$pidTag].IsStubborn = $true }
        }
    }
}

$cards = @($paraGroups.Values |
    Where-Object { $_.Text.Length -ge $MinLen } |
    Sort-Object @{ Expression = { if ($_.IsStubborn) { 1 } else { 0 } }; Descending = $true }, @{ Expression = { $_.Text.Length }; Descending = $true } |
    Select-Object -First $MaxCards)

$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("# 顽固高风险段人机协同手改卡片（v2.2）")
[void]$sb.AppendLine("")
[void]$sb.AppendLine("> **使用说明**：仅改写下方按权重排序的 Top $($cards.Count) 个高风险片段（已跳过全部低风险绿段，跨轮持续标红的【STUBBORN】段落已置顶）。请先理解语义，再按平时组会口头表述转写为自然平实的书面语；**下方每张卡列出的【锁定数值/标准号】与【锁定引用】必须原样保留**，且勿删去【可能/通常/约】等科学限定词。改完后运行 ``-ToJson`` 即可自动校验锚点并生成 ``replacements.json`` 无损回填。")
[void]$sb.AppendLine("")

$totalChars = 0
$idx = 0
foreach ($c in $cards) {
    $idx++
    $totalChars += $c.Text.Length
    $tagStr = if ($c.IsStubborn) { "HIGH / 跨轮顽固 P0" } else { $c.Level.ToUpper() }
    $anch = Get-CardAnchors -Txt $c.Text
    $nums = $anch.Nums; $stds = $anch.Stds; $cites = $anch.Cites

    [void]$sb.AppendLine(("## Card {0:D2} | 原段编号 ``{1}`` | 优先级 ``{2}`` | 长度 ``{3}`` 字符" -f $idx, $c.ParaId, $tagStr, $c.Text.Length))
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("**原文（需手改）：**")
    [void]$sb.AppendLine("> " + $c.Text)
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("- **锁定数值/指标**：" + $(if ($nums.Count -gt 0) { ($nums | ForEach-Object { '`' + $_ + '`' }) -join '、' } else { "无" }))
    if ($stds.Count -gt 0) {
        [void]$sb.AppendLine("- **锁定标准号**：" + (($stds | ForEach-Object { '`' + $_ + '`' }) -join '、'))
    }
    [void]$sb.AppendLine("- **锁定引用角标**：" + $(if ($cites.Count -gt 0) { ($cites | ForEach-Object { '`' + $_ + '`' }) -join '、' } else { "无" }))
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("**你的手改版（在此填写）：**")
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("---")
    [void]$sb.AppendLine("")
}

[void]$sb.AppendLine(("**汇总**：共抽取 ``{0}`` 张卡片，合计 ``{1}`` 字符。" -f $cards.Count, $totalChars))

if ([string]::IsNullOrWhiteSpace($OutPath)) { $OutPath = ".\human_polish_cards.md" }
$parentOut = Split-Path -Parent $OutPath
if (-not [string]::IsNullOrWhiteSpace($parentOut) -and (-not (Test-Path -LiteralPath $parentOut))) {
    New-Item -ItemType Directory -Path $parentOut -Force | Out-Null
}
[System.IO.File]::WriteAllText($OutPath, $sb.ToString(), $utf8NoBom)
Write-Output ("HANDOFF_CARDS_GENERATED: {0} ({1} cards, {2} chars)" -f $OutPath, $cards.Count, $totalChars)
