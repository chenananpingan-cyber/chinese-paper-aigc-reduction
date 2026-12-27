﻿<#
.SYNOPSIS
    Audit Chinese academic paper AIGC style metrics, empirical AI sentence patterns,
    paragraph-level local risk hotspots, zero-loss + qualifier conservation regression,
    anti-cheat encoding safety, and DOCX hygiene (v2.2.0).
.DESCRIPTION
    Supports .md, .txt, and .docx targets (XML DOM extraction for .docx skipping tables,
    OMML equations, <w:delText>, and <w:instrText>). Evaluates:
      1) Empirical AIGC style scorecard (including ParallelStart & EnAbstractAi) + anti-cheat guard.
      2) Paragraph-level local high-risk hotspot ranking (-TopRisks N).
      3) Optional GB/T 7714 sequential citation audit [1]->[N].
      4) Optional baseline regression (numbers, .docx/Markdown equations & tables, references,
         and epistemic qualifier conservation).
      5) Optional Word OpenXML hygiene audit (rendered body/header/footer color & shading only,
         residual comments, unaccepted track changes, metadata, cheat chars).
      6) Optional JSON output (-JsonOut) and strict exit gate (-Strict).
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\audit_style_and_fidelity.ps1 `
      -TargetPath ".\paper.docx" -BaselinePath ".\paper_baseline.docx" -CheckCitations -TopRisks 5
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$TargetPath,

    [string]$BaselinePath = "",

    [string]$DocxPath = "",

    [switch]$CheckCitations,

    [int]$TopRisks = 5,

    [string]$JsonOut = "",

    [switch]$Strict
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path -LiteralPath $TargetPath)) {
    Write-Error "TargetPath not found: $TargetPath"
    exit 1
}

$W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
$M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
$REF_SPLIT_PAT = '(?m)^(?:#{1,3}\s*)?参考文献[：:]?\s*$'

$LLM_VERBS_PAT     = '(?:阻滞|削弱|瓦解|撑裂|抢占|压低|推高|耗损|归集|折算|标定|避开|剥离|耦合|依托|骤降|回落|持平|逸散|对标|简记|赋能|夯实|倒逼|掣肘|凸显|彰显|打造|深耕|破局)'
$LLM_CONN_PAT      = '(?:针对这一问题|在此基础上|以期为|另一方面|除了[^。]{1,20}之外|不仅[^。]{1,30}而且|不宜[^。]{1,20}而应|相反，|综合计算结果显示|需要注意的是|值得注意的是|不可忽视|不容忽视|总而言之|综上所述|近年来|双刃剑)'
$VIP_PAT           = '(?:为量化|是支撑|严重背离|在厘清|具借鉴价值|却受制于|锐减|拖累明显|攀升至|稳健净减排|物理本质仍是|亟待建立|严守|outperforming|alongside|negligible|delve into|shed light on|underscores|pivotal)'
$SINGLE_FORMAL_PAT = '(?:若|便|以防|还需|折回|省去了|不过，|但在|按(?![照]))'
$FALSE_CONT_PAT    = '(?:并不是[^。]{1,25}而是|并非[^。]{1,25}而是|与其说[^。]{1,20}不如说|看似[^。]{1,18}实则)'
$LEAD_COLON_PAT    = '(?:一句话总结|核心在于|关键在于|原因如下|本质上说|换句话说)[：:]'
$META_NARR_PAT     = '(?:本节将介绍|下面我们将讨论|下文将分析|本文的结构安排如下|如前所述|本章小结|本文只是初步尝试|抛砖引玉|笔者水平有限|敬请指正)'
$COINED_LBL_PAT    = '[\u4e00-\u9fff]{2,4}(?:护栏|底座|中台|抓手|闭环体系|驱动体系|保障机制|认证协议)'
$EN_AI_PAT         = '(?i)\b(?:delve(?:\s+into)?|pivotal|underscores?|tapestry|intricate|testament|foster(?:s|ing)?|holistic|seamless(?:ly)?|realm|outperforming|alongside|negligible|shed\s+light\s+on|it\s+is\s+worth\s+noting|notably|moreover|furthermore|thereby\s+[a-z]+ing)\b'
$CHEAT_PAT         = '[\u200B-\u200D\u2060\u0400-\u04FF]'
$QUAL_PAT          = '(?:可能|或许|也许|通常|一般而言|一般来说|往往|在某些情况下|在一定条件下|在一定程度上|倾向于|左右|大约|约(?=\d))'

function Extract-VisiblePText {
    param([System.Xml.XmlNode]$pNode)
    $sb = New-Object System.Text.StringBuilder
    function Walk-Node([System.Xml.XmlNode]$n) {
        foreach ($ch in $n.ChildNodes) {
            if ($ch.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
            $ln = $ch.LocalName
            if ($ln -in @('del', 'delText', 'instrText', 'oMath', 'oMathPara', 'txbxContent', 'tbl', 'p', 'fallback')) { continue }
            if ($ln -eq 't' -and $ch.NamespaceURI -eq $W_NS) {
                [void]$sb.Append($ch.InnerText)
            } else {
                Walk-Node $ch
            }
        }
    }
    Walk-Node $pNode
    return $sb.ToString()
}

function Load-Manuscript {
    param([string]$Path)
    $ext = [System.IO.Path]::GetExtension($Path).ToLower()
    if ($ext -eq ".docx") {
        $zp = [System.IO.Compression.ZipFile]::OpenRead($Path)
        try {
            $entry = $zp.GetEntry("word/document.xml")
            $sr = New-Object System.IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
            $xmlStr = $sr.ReadToEnd(); $sr.Close()
        } finally { $zp.Dispose() }

        $xd = New-Object System.Xml.XmlDocument
        $xd.PreserveWhitespace = $true
        $xd.LoadXml($xmlStr)
        $nm = New-Object System.Xml.XmlNamespaceManager($xd.NameTable)
        $nm.AddNamespace("w", $W_NS)
        $nm.AddNamespace("m", $M_NS)

        $body = $xd.SelectSingleNode("//w:body", $nm)
        $bodyParas  = New-Object System.Collections.Generic.List[string]
        $citeBlocks = New-Object System.Collections.Generic.List[string]
        $tables     = New-Object System.Collections.Generic.List[string]
        $ommls      = New-Object System.Collections.Generic.List[string]

        function Collect-Omml([System.Xml.XmlNode]$elem) {
            foreach ($om in $elem.SelectNodes(".//m:oMath", $nm)) {
                $sbEq = New-Object System.Text.StringBuilder
                foreach ($mt in $om.SelectNodes(".//m:t", $nm)) { [void]$sbEq.Append($mt.InnerText) }
                $norm = ($sbEq.ToString() -replace '\s+', '')
                if ($norm.Length -gt 0) { $ommls.Add($norm) }
            }
        }

        function Walk-Body([System.Xml.XmlNode]$container) {
            if ($null -eq $container) { return }
            foreach ($ch in $container.ChildNodes) {
                if ($ch.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
                $ln = $ch.LocalName
                if ($ln -eq 'p') {
                    $t = Extract-VisiblePText $ch
                    if (-not [string]::IsNullOrWhiteSpace($t)) {
                        $bodyParas.Add($t)
                        $citeBlocks.Add($t)
                    }
                    Collect-Omml $ch
                } elseif ($ln -eq 'tbl') {
                    $rowList = New-Object System.Collections.Generic.List[string]
                    foreach ($tr in $ch.SelectNodes("./w:tr", $nm)) {
                        $cellList = New-Object System.Collections.Generic.List[string]
                        foreach ($tc in $tr.SelectNodes("./w:tc", $nm)) {
                            $cpList = New-Object System.Collections.Generic.List[string]
                            foreach ($cp in $tc.SelectNodes("./w:p", $nm)) {
                                $ct = (Extract-VisiblePText $cp).Trim()
                                if ($ct.Length -gt 0) { $cpList.Add($ct) }
                            }
                            $cellList.Add(($cpList -join ' '))
                            Collect-Omml $tc
                        }
                        $rowList.Add(($cellList -join ' | '))
                    }
                    $tblStr = ($rowList -join "`n").Trim()
                    $tables.Add($tblStr)
                    if ($tblStr.Length -gt 0) { $citeBlocks.Add($tblStr) }
                } elseif ($ln -in @('sdt', 'sdtContent')) {
                    Walk-Body $ch
                }
            }
        }

        Walk-Body $body
        $joined = ($bodyParas -join "`n")
        return @{ RawText = $joined; ProseText = $joined; CitationText = ($citeBlocks -join "`n"); Tables = $tables.ToArray(); Ommls = $ommls.ToArray(); IsDocx = $true }
    } else {
        $raw = [System.IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8)
        $ommls = @([regex]::Matches($raw, '(?m)^#OMML:.*$') | ForEach-Object { $_.Value.Trim() })
        if ($ommls.Count -eq 0) {
            $ommls = @([regex]::Matches($raw, '(?s)\$\$(.+?)\$\$') | ForEach-Object { ($_.Groups[1].Value -replace '\s+', '') } | Where-Object { $_ -ne "" })
        }
        $tables = @([regex]::Matches($raw, '(?s)#SPAN_TABLE:[^\r\n]+\r?\n(.*?)#END_SPAN_TABLE') | ForEach-Object { $_.Groups[1].Value.Trim() })
        if ($tables.Count -eq 0) {
            $tables = @([regex]::Matches($raw, '(?m)(?:^\|.*\|[ \t]*(?:\r?\n|$)){2,}') | ForEach-Object { $_.Value.Trim() })
        }
        return @{ RawText = $raw; ProseText = $raw; CitationText = $raw; Tables = $tables; Ommls = $ommls; IsDocx = $false }
    }
}

function Get-CleanChineseBody {
    param([string]$RawText)
    $parts = $RawText -split $REF_SPLIT_PAT
    $body = $parts[0]
    $body = $body -replace '(?s)#ABS_EN.*?#END_ABS_EN', ''
    $body = $body -replace '(?s)#SPAN_TABLE:.*?#END_SPAN_TABLE', ''
    $body = $body -replace '(?s)\$\$.*?\$\$', ''
    $body = $body -replace '(?m)^#(TITLE|AUTHOR|AFFIL|KW_|CLC|EN|BODY_START|OMML|SPAN_FIG|COL_FIG|END_).*$', ''
    $body = $body -replace '(?m)^#{1,6}\s+.*$', ''
    $body = $body -replace '(?m)^\|.*\|$', ''
    return $body
}

function Extract-EnglishAbstract {
    param([string]$RawText)
    $m = [regex]::Match($RawText, '(?s)#ABS_EN(.*?)#END_ABS_EN')
    if ($m.Success) { return $m.Groups[1].Value.Trim() }
    $m2 = [regex]::Match($RawText, '(?is)(?:^|\n)(?:#{1,3}\s*)?Abstract[：:\s]*\n(.*?)(?=\n(?:#{1,3}\s*)?(?:Key\s*words?|1[\.\s]|引言|绪论|参考文献|$))')
    if ($m2.Success) { return $m2.Groups[1].Value.Trim() }
    $pre = ($RawText -split $REF_SPLIT_PAT)[0]
    $enParas = New-Object System.Collections.Generic.List[string]
    foreach ($p in ($pre -split '\r?\n+')) {
        if (([regex]::Matches($p, '\b[A-Za-z]{2,}\b')).Count -ge 30 -and ([regex]::Matches($p, '[\u4e00-\u9fff]')).Count -lt 5) {
            $enParas.Add($p.Trim())
        }
    }
    return ($enParas -join "`n")
}

function Get-NumberSet {
    param([string]$RawText)
    $b = Get-CleanChineseBody $RawText
    $b = $b -replace '\^\{\[[^\]]+\]\}', ''
    $b = $b -replace '\[\d+(?:[-,]\d+)*\]', ''
    $b = $b -replace '式\(\d+\)(?:[~-]\(\d+\))?|式\(\d+(?:[~-]\d+)?\)', ''
    $ms = [regex]::Matches($b, '[+−-]?\d+(?:\s+\d{3})*(?:\.\d+)?%?')
    $hs = New-Object System.Collections.Generic.HashSet[string]
    foreach ($m in $ms) { [void]$hs.Add($m.Value) }
    return ,$hs
}

function Detect-ParallelStarts {
    param([string]$BodyText)
    $hits = New-Object System.Collections.Generic.List[string]
    foreach ($para in ($BodyText -split '\r?\n+')) {
        $sents = @($para -split '[。！？]' | ForEach-Object { $_.Trim() } | Where-Object { ([regex]::Matches($_, '[\u4e00-\u9fff]')).Count -ge 10 })
        if ($sents.Count -lt 3) { continue }
        $stems = New-Object System.Collections.Generic.List[string]
        foreach ($s in $sents) {
            $m = [regex]::Match($s, '^([\u4e00-\u9fff]{2,3})(?:[A-Z]?\d+[为是采用]|[\u4e00-\u9fff])')
            if ($m.Success) { $stems.Add($m.Groups[1].Value) } else { $stems.Add("") }
        }
        $runLen = 1
        for ($i = 1; $i -lt $stems.Count; $i++) {
            if ($stems[$i] -ne "" -and $stems[$i] -eq $stems[$i - 1]) {
                $runLen++
                if ($runLen -eq 3) { $hits.Add(($stems[$i] + "...(x3+)")) }
            } else { $runLen = 1 }
        }
    }
    return $hits.ToArray()
}

function Score-Paragraphs {
    param([string]$BodyText, [int]$TopN)
    if ($TopN -le 0) { return @() }
    $scored = New-Object System.Collections.Generic.List[object]
    $pIdx = 0
    foreach ($para in ($BodyText -split '\r?\n+')) {
        $p = $para.Trim()
        $cjk = ([regex]::Matches($p, '[\u4e00-\u9fff]')).Count
        if ($cjk -lt 30) { continue }
        $pIdx++
        $reasons = New-Object System.Collections.Generic.List[string]
        $sc = 0

        $lv = @([regex]::Matches($p, $LLM_VERBS_PAT) | ForEach-Object { $_.Value })
        if ($lv.Count -gt 0) { $sc += 3 * $lv.Count; $reasons.Add("LlmVerbs($($lv.Count):" + (($lv | Select-Object -Unique | Select-Object -First 3) -join ',') + ")") }
        $vp = @([regex]::Matches($p, $VIP_PAT) | ForEach-Object { $_.Value })
        if ($vp.Count -gt 0) { $sc += 3 * $vp.Count; $reasons.Add("VipR729($($vp.Count):" + (($vp | Select-Object -Unique | Select-Object -First 3) -join ',') + ")") }
        $lc = @([regex]::Matches($p, $LEAD_COLON_PAT) | ForEach-Object { $_.Value })
        if ($lc.Count -gt 0) { $sc += 3 * $lc.Count; $reasons.Add("LeadColon($($lc.Count))") }
        $mn = @([regex]::Matches($p, $META_NARR_PAT) | ForEach-Object { $_.Value })
        if ($mn.Count -gt 0) { $sc += 3 * $mn.Count; $reasons.Add("MetaNarr($($mn.Count))") }
        $cl = @([regex]::Matches($p, $COINED_LBL_PAT) | ForEach-Object { $_.Value })
        if ($cl.Count -gt 0) { $sc += 3 * $cl.Count; $reasons.Add("CoinedLabel($($cl.Count))") }
        $cn = @([regex]::Matches($p, $LLM_CONN_PAT) | ForEach-Object { $_.Value })
        if ($cn.Count -gt 0) { $sc += 2 * $cn.Count; $reasons.Add("LlmConn($($cn.Count):" + (($cn | Select-Object -Unique | Select-Object -First 2) -join ',') + ")") }
        $fc = @([regex]::Matches($p, $FALSE_CONT_PAT) | ForEach-Object { $_.Value })
        if ($fc.Count -gt 0) { $sc += 2 * $fc.Count; $reasons.Add("FalseContrast($($fc.Count))") }
        $ps = @(Detect-ParallelStarts $p)
        if ($ps.Count -gt 0) { $sc += 2 * $ps.Count; $reasons.Add("ParallelStart($($ps.Count))") }

        $pPar = ([regex]::Matches($p, '[（(]')).Count * 1000.0 / $cjk
        if ($pPar -gt 15.0) { $sc += 2; $reasons.Add(("Parens={0:F1}/1k" -f $pPar)) }
        $pDe = ([regex]::Matches($p, '的')).Count * 1000.0 / $cjk
        if ($cjk -ge 80 -and $pDe -lt 20.0) { $sc += 2; $reasons.Add(("LowDe={0:F1}/1k" -f $pDe)) }
        $sf = @([regex]::Matches($p, $SINGLE_FORMAL_PAT) | ForEach-Object { $_.Value })
        if ($sf.Count -ge 3) { $sc += [Math]::Floor($sf.Count / 2); $reasons.Add("SingleFormal($($sf.Count))") }

        if ($sc -gt 0) {
            $prev = if ($p.Length -gt 42) { $p.Substring(0, 42) + "..." } else { $p }
            $scored.Add([PSCustomObject]@{
                para_index = $pIdx
                risk_score = $sc
                cjk_len    = $cjk
                reasons    = $reasons.ToArray()
                preview    = $prev
            })
        }
    }
    return @($scored | Sort-Object @{ Expression = { $_.risk_score }; Descending = $true }, @{ Expression = { $_.cjk_len }; Descending = $true } | Select-Object -First $TopN)
}

$targetDoc = Load-Manuscript -Path $TargetPath
$rawTarget = $targetDoc.RawText
$cnBody    = Get-CleanChineseBody -RawText $targetDoc.ProseText

# ==============================================================================
# 1. AIGC STYLE & EMPIRICAL PATTERN SCORECARD (v2.2.0)
# ==============================================================================
$cjkCount = ([regex]::Matches($cnBody, '[\u4e00-\u9fff]')).Count
if ($cjkCount -eq 0) { Write-Error "No Chinese characters detected in target body."; exit 1 }

$parensCount = ([regex]::Matches($cnBody, '[（(]')).Count
$deCount     = ([regex]::Matches($cnBody, '的')).Count
$plainWords  = ([regex]::Matches($cnBody, '(?:进行|采用|计算|分析|产生|减少|增加|提高|降低|影响|说明|主要|包括|可以|能够|较为|相对|过程|方法|结果|研究|排放|核算|处理)')).Count
$lowMarkers  = ([regex]::Matches($cnBody, '(?:按照|但是|由于|或者|产生|形成|超过|主要|程度|分别为|可以|能够)')).Count

$llmVerbsHits      = @([regex]::Matches($cnBody, $LLM_VERBS_PAT) | ForEach-Object { $_.Value })
$llmConnHits       = @([regex]::Matches($cnBody, $LLM_CONN_PAT) | ForEach-Object { $_.Value })
$vipHits           = @([regex]::Matches($rawTarget, $VIP_PAT) | ForEach-Object { $_.Value })
$singleFormalHits  = @([regex]::Matches($cnBody, $SINGLE_FORMAL_PAT) | ForEach-Object { $_.Value })
$falseContrastHits = @([regex]::Matches($cnBody, $FALSE_CONT_PAT) | ForEach-Object { $_.Value })
$leadInColonHits   = @([regex]::Matches($cnBody, $LEAD_COLON_PAT) | ForEach-Object { $_.Value })
$metaNarrationHits = @([regex]::Matches($cnBody, $META_NARR_PAT) | ForEach-Object { $_.Value })
$coinedLabelHits   = @([regex]::Matches($cnBody, $COINED_LBL_PAT) | ForEach-Object { $_.Value })
$parallelHits      = @(Detect-ParallelStarts $cnBody)
$enAbs             = Extract-EnglishAbstract $rawTarget
$enAiHits          = if (-not [string]::IsNullOrWhiteSpace($enAbs)) { @([regex]::Matches($enAbs, $EN_AI_PAT) | ForEach-Object { $_.Value }) } else { @() }
$cheatChars        = ([regex]::Matches($rawTarget, $CHEAT_PAT)).Count

$sents = @($cnBody -split '[。！？]' | ForEach-Object { ([regex]::Matches($_, '[\u4e00-\u9fff]')).Count } | Where-Object { $_ -ge 8 -and $_ -le 140 })
$avgLen = if ($sents.Count -gt 0) { ($sents | Measure-Object -Average).Average } else { 0 }
$sumSq = 0.0
foreach ($sl in $sents) { $sumSq += ($sl - $avgLen) * ($sl - $avgLen) }
$sentSd = if ($sents.Count -gt 0) { [Math]::Round([Math]::Sqrt($sumSq / $sents.Count), 1) } else { 0 }

$uniSubSup   = ([regex]::Matches($rawTarget, '[₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]')).Count
$inlineBold  = ([regex]::Matches($cnBody, '\*\*')).Count
$panguHits   = @([regex]::Matches($cnBody, '[\u4e00-\u9fff][ \t]+[A-Za-z0-9<~]|(?<![US])(?<!\d\.)[A-Za-z0-9%℃][ \t]+[\u4e00-\u9fff]') | Where-Object { $_.Value -notmatch '\|' } | ForEach-Object { $_.Value })

$parensRate = [Math]::Round($parensCount * 1000.0 / $cjkCount, 1)
$deRate     = [Math]::Round($deCount * 1000.0 / $cjkCount, 1)
$plainRate  = [Math]::Round($plainWords * 1000.0 / $cjkCount, 1)
$lowRate    = [Math]::Round($lowMarkers * 1000.0 / $cjkCount, 1)

function Status-Tag([bool]$ok) { if ($ok) { "PASS" } else { "WARN" } }
function Hard-Tag([bool]$ok) { if ($ok) { "PASS" } else { "FAIL" } }

Write-Output "================ 1. AIGC STYLE & PATTERN SCORECARD (v2.2) ================"
Write-Output ("BodyProseCJK       : {0}" -f $cjkCount)
Write-Output ("[{0}] Parens/1k     : {1,-6} (Target <= 9.0 | Human ref ~8.7)" -f (Status-Tag ($parensRate -le 9.5)), $parensRate)
Write-Output ("[{0}] De/1k         : {1,-6} (Target 32-44 | Human ref ~33.8)" -f (Status-Tag ($deRate -ge 30 -and $deRate -le 45)), $deRate)
Write-Output ("[{0}] PlainWord/1k  : {1,-6} (Target >= 40  | Higher is safer)" -f (Status-Tag ($plainRate -ge 40)), $plainRate)
Write-Output ("[{0}] LowMark/1k    : {1,-6} (Target >= 12  | 按照/但是/由于/产生等)" -f (Status-Tag ($lowRate -ge 12)), $lowRate)
Write-Output ("[{0}] SentLenSD     : {1,-6} (Target >= 14.0)" -f (Status-Tag ($sentSd -ge 14.0)), $sentSd)
Write-Output ("[{0}] LlmVerbs      : {1,-6} ({2})" -f (Status-Tag ($llmVerbsHits.Count -eq 0)), $llmVerbsHits.Count, (($llmVerbsHits | Select-Object -Unique) -join ', '))
Write-Output ("[{0}] LlmConn       : {1,-6} ({2})" -f (Status-Tag ($llmConnHits.Count -le 1)), $llmConnHits.Count, (($llmConnHits | Select-Object -Unique) -join ', '))
Write-Output ("[{0}] VipR729       : {1,-6} ({2})" -f (Status-Tag ($vipHits.Count -eq 0)), $vipHits.Count, (($vipHits | Select-Object -Unique) -join ', '))
Write-Output ("[{0}] FalseContrast : {1,-6} ({2})" -f (Status-Tag ($falseContrastHits.Count -le 2)), $falseContrastHits.Count, (($falseContrastHits | Select-Object -First 3) -join '; '))
Write-Output ("[{0}] LeadInColon   : {1,-6} ({2})" -f (Status-Tag ($leadInColonHits.Count -eq 0)), $leadInColonHits.Count, (($leadInColonHits | Select-Object -Unique) -join ', '))
Write-Output ("[{0}] MetaNarration : {1,-6} ({2})" -f (Status-Tag ($metaNarrationHits.Count -eq 0)), $metaNarrationHits.Count, (($metaNarrationHits | Select-Object -Unique) -join ', '))
Write-Output ("[{0}] CoinedLabels  : {1,-6} ({2})" -f (Status-Tag ($coinedLabelHits.Count -eq 0)), $coinedLabelHits.Count, (($coinedLabelHits | Select-Object -Unique) -join ', '))
Write-Output ("[{0}] ParallelStart : {1,-6} ({2})" -f (Status-Tag ($parallelHits.Count -eq 0)), $parallelHits.Count, (($parallelHits | Select-Object -First 3) -join '; '))
Write-Output ("[{0}] EnAbstractAi  : {1,-6} ({2})" -f (Status-Tag ($enAiHits.Count -eq 0)), $enAiHits.Count, (($enAiHits | Select-Object -Unique | Select-Object -First 8) -join ', '))
Write-Output ("[{0}] SingleFormal  : {1,-6} ({2})" -f (Status-Tag ($singleFormalHits.Count -le 15)), $singleFormalHits.Count, (($singleFormalHits | Select-Object -Unique | Select-Object -First 10) -join ', '))
Write-Output ("[{0}] PanguSpaces   : {1,-6} ({2})" -f (Status-Tag ($panguHits.Count -eq 0)), $panguHits.Count, (($panguHits | Select-Object -First 5) -join '; '))
Write-Output ("[{0}] UnicodeSubSup : {1,-6} (Target 0)" -f (Status-Tag ($uniSubSup -eq 0)), $uniSubSup)
Write-Output ("[{0}] InlineBold    : {1,-6} (Target 0 in body)" -f (Status-Tag ($inlineBold -eq 0)), $inlineBold)
Write-Output ("[{0}] ZeroCheatChar : {1,-6} (Zero-width / Cyrillic homoglyphs MUST be 0)" -f (Hard-Tag ($cheatChars -eq 0)), $cheatChars)

$topRiskList = @(Score-Paragraphs -BodyText $cnBody -TopN $TopRisks)
if ($topRiskList.Count -gt 0) {
    Write-Output ("`n================ LOCAL HIGH-RISK PARAGRAPH HOTSPOTS (TOP {0}) ================" -f $topRiskList.Count)
    foreach ($r in $topRiskList) {
        Write-Output ("  Para#{0:D3} | Score={1,2} | CJK={2,3} | {3}" -f $r.para_index, $r.risk_score, $r.cjk_len, ($r.reasons -join ', '))
        Write-Output ("           Preview: {0}" -f $r.preview)
    }
}

$reportObj = [ordered]@{
    version = "2.2.0"
    target  = (Resolve-Path -LiteralPath $TargetPath).Path
    style   = [ordered]@{
        body_prose_cjk  = $cjkCount
        parens_per_1k   = $parensRate
        de_per_1k       = $deRate
        plain_per_1k    = $plainRate
        low_mark_per_1k = $lowRate
        sent_len_sd     = $sentSd
        llm_verbs       = $llmVerbsHits.Count
        llm_conn        = $llmConnHits.Count
        vip_r729        = $vipHits.Count
        false_contrast  = $falseContrastHits.Count
        lead_in_colon   = $leadInColonHits.Count
        meta_narration  = $metaNarrationHits.Count
        coined_labels   = $coinedLabelHits.Count
        parallel_start  = $parallelHits.Count
        en_abstract_ai  = $enAiHits.Count
        single_formal   = $singleFormalHits.Count
        pangu_spaces    = $panguHits.Count
        unicode_sub_sup = $uniSubSup
        inline_bold     = $inlineBold
        cheat_chars     = $cheatChars
    }
    top_risks = $topRiskList
}

# ==============================================================================
# 2. CITATION ORDER AUDIT (OPTIONAL)
# ==============================================================================
if ($CheckCitations) {
    Write-Output "`n================ 2. CITATION ORDER AUDIT ================"
    $splitRefs = $targetDoc.CitationText -split $REF_SPLIT_PAT
    $bodyPart  = $splitRefs[0]
    $refsPart  = if ($splitRefs.Count -gt 1) { $splitRefs[1] } else { "" }

    $citedOrder = New-Object System.Collections.Generic.List[int]
    $citedSet   = New-Object System.Collections.Generic.HashSet[int]
    $twoHyphen  = New-Object System.Collections.Generic.List[string]
    $spaceInBrk = New-Object System.Collections.Generic.List[string]

    foreach ($m in ([regex]::Matches($bodyPart, '\[(\d+(?:[-,]\s*\d+)*)\]'))) {
        $inner = $m.Groups[1].Value
        if ($inner -match ',\s+') { $spaceInBrk.Add($m.Value) }
        foreach ($tok in ($inner -split ',')) {
            $t = $tok.Trim()
            if ($t -match '^(\d+)-(\d+)$') {
                $a = [int]$Matches[1]; $b = [int]$Matches[2]
                if (($b - $a) -eq 1) { $twoHyphen.Add($m.Value) }
                for ($k = $a; $k -le $b; $k++) { if ($citedSet.Add($k)) { $citedOrder.Add($k) } }
            } elseif ($t -match '^\d+$') {
                $k = [int]$t
                if ($citedSet.Add($k)) { $citedOrder.Add($k) }
            }
        }
    }

    $orderViolations = 0
    for ($i = 0; $i -lt $citedOrder.Count; $i++) {
        if ($citedOrder[$i] -ne ($i + 1)) { $orderViolations++ }
    }
    $refMatches = @([regex]::Matches($refsPart, '(?m)^(?:#REF:\s*)?\[(\d+)\]'))
    Write-Output ("UniqueCited={0} | RefListEntries={1} | OrderViolations={2} | TwoConsecHyphen={3} | BracketSpaces={4}" -f $citedSet.Count, $refMatches.Count, $orderViolations, $twoHyphen.Count, $spaceInBrk.Count)
    $reportObj["citations"] = [ordered]@{
        unique_cited      = $citedSet.Count
        ref_list_entries  = $refMatches.Count
        order_violations  = $orderViolations
        two_consec_hyphen = $twoHyphen.Count
        bracket_spaces    = $spaceInBrk.Count
    }
}

$hardFailCheat    = ($cheatChars -gt 0)
$hardFailFidelity = $false

# ==============================================================================
# 3. ZERO-LOSS + QUALIFIER CONSERVATION REGRESSION (OPTIONAL)
# ==============================================================================
if (-not [string]::IsNullOrWhiteSpace($BaselinePath)) {
    Write-Output "`n================ 3. ZERO-LOSS & QUALIFIER REGRESSION ================"
    if (-not (Test-Path -LiteralPath $BaselinePath)) {
        Write-Warning "BaselinePath not found: $BaselinePath"
    } else {
        $baseDoc  = Load-Manuscript -Path $BaselinePath
        $rawBase  = $baseDoc.RawText
        $baseBody = Get-CleanChineseBody -RawText $baseDoc.ProseText
        $baseNums = Get-NumberSet $baseDoc.ProseText
        $newNums  = Get-NumberSet $targetDoc.ProseText
        $onlyOld  = @($baseNums | Where-Object { -not $newNums.Contains($_) }) | Sort-Object
        $onlyNew  = @($newNums  | Where-Object { -not $baseNums.Contains($_) }) | Sort-Object

        $baseEq = @($baseDoc.Ommls)
        $newEq  = @($targetDoc.Ommls)
        $eqDiff = 0
        for ($i = 0; $i -lt [Math]::Max($baseEq.Count, $newEq.Count); $i++) {
            $bVal = if ($i -lt $baseEq.Count) { $baseEq[$i] } else { "" }
            $nVal = if ($i -lt $newEq.Count)  { $newEq[$i] }  else { "" }
            if ($bVal -ne $nVal) { $eqDiff++ }
        }

        $baseTbl = @($baseDoc.Tables)
        $newTbl  = @($targetDoc.Tables)
        $tblDiff = 0
        for ($i = 0; $i -lt [Math]::Max($baseTbl.Count, $newTbl.Count); $i++) {
            $bVal = if ($i -lt $baseTbl.Count) { $baseTbl[$i] } else { "" }
            $nVal = if ($i -lt $newTbl.Count)  { $newTbl[$i] }  else { "" }
            if ($bVal -ne $nVal) { $tblDiff++ }
        }

        $baseSplit = $rawBase -split $REF_SPLIT_PAT
        $newSplit  = $rawTarget -split $REF_SPLIT_PAT
        $refsIdentical = if ($baseSplit.Count -gt 1 -and $newSplit.Count -gt 1) {
            ($baseSplit[-1].Trim() -eq $newSplit[-1].Trim())
        } else { $true }

        $baseQual = ([regex]::Matches($baseBody, $QUAL_PAT)).Count
        $newQual  = ([regex]::Matches($cnBody, $QUAL_PAT)).Count
        $qualOk   = ($baseQual -eq 0 -or $newQual -ge [Math]::Floor($baseQual * 0.65))

        if ($onlyOld.Count -gt 0 -or $onlyNew.Count -gt 0 -or $eqDiff -gt 0 -or $tblDiff -gt 0 -or (-not $refsIdentical)) {
            $hardFailFidelity = $true
        }

        Write-Output ("[{0}] Numbers OnlyInBaseline : {1} ({2})" -f (Hard-Tag ($onlyOld.Count -eq 0)), $onlyOld.Count, ($onlyOld -join ' | '))
        Write-Output ("[{0}] Numbers OnlyInTarget   : {1} ({2})" -f (Hard-Tag ($onlyNew.Count -eq 0)), $onlyNew.Count, ($onlyNew -join ' | '))
        if ($baseEq.Count -gt 0 -or $newEq.Count -gt 0) {
            Write-Output ("[{0}] OMML Equations         : Base={1}, Target={2}, Diffs={3}" -f (Hard-Tag ($eqDiff -eq 0)), $baseEq.Count, $newEq.Count, $eqDiff)
        }
        if ($baseTbl.Count -gt 0 -or $newTbl.Count -gt 0) {
            Write-Output ("[{0}] Table Bodies           : Base={1}, Target={2}, Diffs={3}" -f (Hard-Tag ($tblDiff -eq 0)), $baseTbl.Count, $newTbl.Count, $tblDiff)
        }
        Write-Output ("[{0}] References Identical   : {1}" -f (Hard-Tag $refsIdentical), $refsIdentical)
        Write-Output ("[{0}] Qualifier Conservation : Base={1} -> Target={2} (Check no epistemic hedging silently stripped)" -f (Status-Tag $qualOk), $baseQual, $newQual)

        $reportObj["regression"] = [ordered]@{
            numbers_only_in_baseline = $onlyOld
            numbers_only_in_target   = $onlyNew
            omml_base                = $baseEq.Count
            omml_target              = $newEq.Count
            omml_diffs               = $eqDiff
            table_base               = $baseTbl.Count
            table_target             = $newTbl.Count
            table_diffs              = $tblDiff
            references_identical     = $refsIdentical
            qualifier_base           = $baseQual
            qualifier_target         = $newQual
            qualifier_ok             = $qualOk
        }
    }
}

# ==============================================================================
# 4. DOCX OPENXML HYGIENE & ANTI-AI VISUAL AUDIT (OPTIONAL)
# ==============================================================================
$inspectDocx = $DocxPath
if ([string]::IsNullOrWhiteSpace($inspectDocx) -and ([System.IO.Path]::GetExtension($TargetPath).ToLower() -eq ".docx")) {
    $inspectDocx = $TargetPath
}
if (-not [string]::IsNullOrWhiteSpace($inspectDocx) -and (Test-Path -LiteralPath $inspectDocx)) {
    Write-Output "`n================ 4. DOCX OPENXML HYGIENE AUDIT ================"
    $fname = [System.IO.Path]::GetFileName($inspectDocx)
    $fnameClean = -not ($fname -match '(?:AIGC|降重|去AI|改写|AI版)')

    $zp = [System.IO.Compression.ZipFile]::OpenRead($inspectDocx)
    try {
        $renderedSb = New-Object System.Text.StringBuilder
        $docXml = ""; $coreXml = ""; $commentsXml = ""
        foreach ($ent in $zp.Entries) {
            $normN = $ent.FullName.Replace('\', '/')
            if ($normN -eq "word/document.xml") {
                $sr = New-Object System.IO.StreamReader($ent.Open(), [Text.Encoding]::UTF8)
                $docXml = $sr.ReadToEnd(); $sr.Close()
                [void]$renderedSb.AppendLine($docXml)
            } elseif ($normN -match '^word/(?:header\d*|footer\d*|footnotes|endnotes)\.xml$') {
                $sr = New-Object System.IO.StreamReader($ent.Open(), [Text.Encoding]::UTF8)
                [void]$renderedSb.AppendLine($sr.ReadToEnd()); $sr.Close()
            } elseif ($normN -eq "docProps/core.xml") {
                $sr = New-Object System.IO.StreamReader($ent.Open(), [Text.Encoding]::UTF8)
                $coreXml = $sr.ReadToEnd(); $sr.Close()
            } elseif ($normN -eq "word/comments.xml") {
                $sr = New-Object System.IO.StreamReader($ent.Open(), [Text.Encoding]::UTF8)
                $commentsXml = $sr.ReadToEnd(); $sr.Close()
            }
        }
    } finally { $zp.Dispose() }

    $renderedStr  = $renderedSb.ToString()
    $nonBlack     = ([regex]::Matches($renderedStr, '(?i)<w:color\b[^>]*\bw:val="(?!000000|auto)([0-9A-Fa-f]{6})"')).Count
    $shadings     = ([regex]::Matches($renderedStr, '(?i)<w:shd\b[^>]*\bw:fill="(?!auto|FFFFFF)([0-9A-Fa-f]{6})"')).Count
    $ommlCnt      = ([regex]::Matches($docXml, '<m:oMath\b')).Count
    $commentCnt   = ([regex]::Matches($commentsXml, '<w:comment\b')).Count
    $trackChanges = ([regex]::Matches($docXml, '<w:(?:ins|del)\b')).Count
    $coreClean    = -not ($coreXml -match '(?i)(?:AIGC|ChatGPT|Gemini|Claude|DeepSeek|降重)')

    $visibleDocx = ""
    try {
        $xd2 = New-Object System.Xml.XmlDocument
        $xd2.LoadXml($docXml)
        $nm2 = New-Object System.Xml.XmlNamespaceManager($xd2.NameTable)
        $nm2.AddNamespace("w", $W_NS)
        $sbVis = New-Object System.Text.StringBuilder
        foreach ($tn in $xd2.SelectNodes("//w:t", $nm2)) { [void]$sbVis.Append($tn.InnerText) }
        $visibleDocx = $sbVis.ToString()
    } catch {
        $visibleDocx = [regex]::Replace($docXml, '<[^>]+>', '')
    }
    $docxUni   = ([regex]::Matches($visibleDocx, '[₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]')).Count
    $docxCheat = ([regex]::Matches($visibleDocx, $CHEAT_PAT)).Count
    if ($docxCheat -gt 0) { $hardFailCheat = $true }

    Write-Output ("[{0}] Filename Clean         : {1} ({2})" -f (Status-Tag $fnameClean), $fnameClean, $fname)
    Write-Output ("[{0}] core.xml Metadata Clean: {1}" -f (Status-Tag $coreClean), $coreClean)
    Write-Output ("[{0}] Pure Black (#000000)   : NonBlackHits={1}" -f (Status-Tag ($nonBlack -eq 0)), $nonBlack)
    Write-Output ("[{0}] Zero Table Shading     : CellShadings={1}" -f (Status-Tag ($shadings -eq 0)), $shadings)
    Write-Output ("[{0}] Zero Review Comments   : Comments={1}" -f (Status-Tag ($commentCnt -eq 0)), $commentCnt)
    Write-Output ("[{0}] Zero Track Changes     : InsDelNodes={1}" -f (Status-Tag ($trackChanges -eq 0)), $trackChanges)
    Write-Output ("[{0}] Zero Unicode Sub/Sup   : Hits={1}" -f (Status-Tag ($docxUni -eq 0)), $docxUni)
    Write-Output ("[{0}] Zero Cheat Chars (DOCX): Hits={1}" -f (Hard-Tag ($docxCheat -eq 0)), $docxCheat)
    Write-Output ("       Native OMML Equations : {0}" -f $ommlCnt)

    $reportObj["docx_hygiene"] = [ordered]@{
        filename_clean  = $fnameClean
        core_xml_clean  = $coreClean
        non_black_hits  = $nonBlack
        cell_shadings   = $shadings
        review_comments = $commentCnt
        track_changes   = $trackChanges
        unicode_sub_sup = $docxUni
        cheat_chars     = $docxCheat
        omml_equations  = $ommlCnt
    }
}

if (-not [string]::IsNullOrWhiteSpace($JsonOut)) {
    $jParent = Split-Path -Parent $JsonOut
    if (-not [string]::IsNullOrWhiteSpace($jParent) -and (-not (Test-Path -LiteralPath $jParent))) {
        New-Item -ItemType Directory -Path $jParent -Force | Out-Null
    }
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($JsonOut, ($reportObj | ConvertTo-Json -Depth 6), $utf8NoBom)
    Write-Output ("`nJSON_REPORT_WRITTEN: {0}" -f $JsonOut)
}

if ($hardFailCheat) { exit 3 }
if ($Strict -and $hardFailFidelity) { exit 4 }
