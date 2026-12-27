<#
.SYNOPSIS
    Generate prioritized human-in-the-loop polish cards from parse_aigc_report.ps1 output.
.DESCRIPTION
    Reads parts.txt or stubborn_parts.txt, merges adjacent HIGH (and optional MEDIUM)
    fragments belonging to the same paragraph ID (P###), ranks persistent multi-round
    [STUBBORN] blocks first followed by character weight descending, and exports
    human_polish_cards.md with auto-extracted locked numerical anchors, standard IDs,
    and citation markers so the author can paraphrase the top stubborn blocks in ~10 min.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\generate_handoff_cards.ps1 `
      -PartsPath ".\parsed_r2\stubborn_parts.txt" -OutPath ".\human_polish_cards.md" -MaxCards 10
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$PartsPath,

    [string]$OutPath = ".\human_polish_cards.md",

    [int]$MaxCards = 10,

    [int]$MinLen = 50,

    [switch]$IncludeMedium
)

$ErrorActionPreference = "Stop"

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
[void]$sb.AppendLine("# 顽固高风险段人机协同手改卡片（v2.0）")
[void]$sb.AppendLine("")
[void]$sb.AppendLine("> **使用说明**：仅改写下方按权重排序的 Top $($cards.Count) 个高风险片段（已跳过全部低风险绿段，跨轮持续标红的【STUBBORN】段落已置顶）。请先理解语义，再按平时组会口头表述转写为自然平实的书面语；**下方每张卡列出的【锁定数值/标准号】与【锁定引用】必须原样保留**，且勿删去【可能/通常/约】等科学限定词。改完后直接把对应编号发回即可自动回填与零损耗回归校验。")
[void]$sb.AppendLine("")

$totalChars = 0
$idx = 0
foreach ($c in $cards) {
    $idx++
    $totalChars += $c.Text.Length
    $tagStr = if ($c.IsStubborn) { "HIGH / 跨轮顽固 P0" } else { $c.Level.ToUpper() }

    $cites = @([regex]::Matches($c.Text, '\[\d+(?:[-,]\d+)*\]') | ForEach-Object { $_.Value } | Select-Object -Unique)
    $txtNoCite = $c.Text -replace '\[\d+(?:[-,]\d+)*\]', ''
    $nums = @([regex]::Matches($txtNoCite, '[+−-]?\d+(?:\s+\d{3})*(?:\.\d+)?(?:\s*(?:%|℃|kg|t|MPa|kJ|mol|μm|km|d|h|L|m3|m2|Gt|kW·h|g/L|mg/kg))?') | ForEach-Object { $_.Value.Trim() } | Select-Object -Unique)
    $stds = @([regex]::Matches($c.Text, 'GB(?:/T)?\s*\d+[—-]\d{4}|ISO\s*\d+:\d{4}') | ForEach-Object { $_.Value } | Select-Object -Unique)

    [void]$sb.AppendLine(("## Card {0:D2} | 原段编号 `{1}` | 优先级 `{2}` | 长度 `{3}` 字符" -f $idx, $c.ParaId, $tagStr, $c.Text.Length))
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

[void]$sb.AppendLine(("**汇总**：共抽取 `{0}` 张卡片，合计 `{1}` 字符。" -f $cards.Count, $totalChars))

$parentOut = Split-Path -Parent $OutPath
if (-not [string]::IsNullOrWhiteSpace($parentOut) -and (-not (Test-Path -LiteralPath $parentOut))) {
    New-Item -ItemType Directory -Path $parentOut -Force | Out-Null
}
[System.IO.File]::WriteAllText($OutPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
Write-Output ("HANDOFF_CARDS_GENERATED: {0} ({1} cards, {2} chars)" -f $OutPath, $cards.Count, $totalChars)
