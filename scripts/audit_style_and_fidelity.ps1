<#
.SYNOPSIS
    Audit Chinese academic paper AIGC style metrics, empirical AI sentence patterns,
    zero-loss + qualifier conservation regression, anti-cheat encoding safety, and DOCX hygiene.
.DESCRIPTION
    Supports .md, .txt, and .docx targets. Evaluates:
      1) Empirical AIGC style scorecard (parenthesis density, '的' density, plain academic words,
         low-risk connectors, sentence length SD, LLM verbs, LLM discourse connectors, VIP r729
         triggers, false contrast, lead-in colons, meta-narration, coined labels, anti-cheat
         zero-width/homoglyph check, Pangu spacing, Unicode pseudo sub/superscripts, inline bold).
      2) Optional GB/T 7714 sequential citation audit [1]->[N].
      3) Optional baseline regression (numbers, OMML equations, tables, references, AND
         epistemic qualifier conservation so claims are never accidentally over-strengthened).
      4) Optional Word OpenXML hygiene check (filename, core.xml, pure black, zero shading).
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\audit_style_and_fidelity.ps1 `
      -TargetPath ".\paper.md" -BaselinePath ".\paper_baseline.md" -DocxPath ".\paper.docx" -CheckCitations
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$TargetPath,

    [string]$BaselinePath = "",

    [string]$DocxPath = "",

    [switch]$CheckCitations
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path -LiteralPath $TargetPath)) {
    Write-Error "TargetPath not found: $TargetPath"
    exit 1
}

function Read-ManuscriptText {
    param([string]$Path)
    $ext = [System.IO.Path]::GetExtension($Path).ToLower()
    if ($ext -eq ".docx") {
        $zp = [System.IO.Compression.ZipFile]::OpenRead($Path)
        try {
            $entry = $zp.GetEntry("word/document.xml")
            $sr = New-Object System.IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
            $xml = $sr.ReadToEnd(); $sr.Close()
            $xml = $xml -replace '</w:p>', "`n"
            return ([regex]::Replace($xml, '<[^>]+>', ''))
        } finally {
            $zp.Dispose()
        }
    } else {
        return [System.IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8)
    }
}

function Get-CleanChineseBody {
    param([string]$RawText)
    $parts = $RawText -split '(?m)^(?:#{1,3}\s*)?参考文献[：:]?\s*$'
    $body = $parts[0]
    $body = $body -replace '(?s)#ABS_EN.*?#END_ABS_EN', ''
    $body = $body -replace '(?s)#SPAN_TABLE:.*?#END_SPAN_TABLE', ''
    $body = $body -replace '(?m)^#(TITLE|AUTHOR|AFFIL|KW_|CLC|EN|BODY_START|OMML|SPAN_FIG|COL_FIG|END_).*$', ''
    $body = $body -replace '(?m)^#{1,6}\s+.*$', ''
    $body = $body -replace '(?m)^\|.*\|$', ''
    return $body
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
    return $hs
}

$rawTarget = Read-ManuscriptText -Path $TargetPath
$cnBody    = Get-CleanChineseBody -RawText $rawTarget

# ==============================================================================
# 1. AIGC STYLE & EMPIRICAL PATTERN SCORECARD (v2.0.0)
# ==============================================================================
$cjkCount = ([regex]::Matches($cnBody, '[\u4e00-\u9fff]')).Count
if ($cjkCount -eq 0) { Write-Error "No Chinese characters detected in target body."; exit 1 }

$parensCount = ([regex]::Matches($cnBody, '[（(]')).Count
$deCount     = ([regex]::Matches($cnBody, '的')).Count
$plainWords  = ([regex]::Matches($cnBody, '(进行|采用|计算|分析|产生|减少|增加|提高|降低|影响|说明|主要|包括|可以|能够|较为|相对|过程|方法|结果|研究|排放|核算|处理)')).Count
$lowMarkers  = ([regex]::Matches($cnBody, '(按照|但是|由于|或者|产生|形成|超过|主要|程度|分别为|可以|能够)')).Count

$llmVerbsHits = @([regex]::Matches($cnBody, '(阻滞|削弱|瓦解|撑裂|抢占|压低|推高|耗损|归集|折算|标定|避开|剥离|耦合|依托|骤降|回落|持平|逸散|对标|简记|赋能|夯实|倒逼|掣肘|凸显|彰显|打造|深耕|破局)') | ForEach-Object { $_.Value })
$llmConnHits  = @([regex]::Matches($cnBody, '(针对这一问题|在此基础上|以期为|另一方面|除了[^。]{1,20}之外|不仅[^。]{1,30}而且|不宜[^。]{1,20}而应|相反，|综合计算结果显示|需要注意的是|值得注意的是|不可忽视|不容忽视|总而言之|综上所述|近年来|双刃剑)') | ForEach-Object { $_.Value })
$vipHits      = @([regex]::Matches($rawTarget, '(为量化|是支撑|严重背离|在厘清|具借鉴价值|却受制于|锐减|拖累明显|攀升至|稳健净减排|物理本质仍是|亟待建立|严守|outperforming|alongside|negligible|delve into|shed light on|underscores|pivotal)') | ForEach-Object { $_.Value })
$singleFormalHits = @([regex]::Matches($cnBody, '(若|便|以防|还需|折回|省去了|不过，|但在|按(?![照]))') | ForEach-Object { $_.Value })

# New v2.0.0 empirical Chinese AI pattern detectors
$falseContrastHits = @([regex]::Matches($cnBody, '(并不是[^。]{1,25}而是|并非[^。]{1,25}而是|与其说[^。]{1,20}不如说|看似[^。]{1,18}实则)') | ForEach-Object { $_.Value })
$leadInColonHits   = @([regex]::Matches($cnBody, '(一句话总结|核心在于|关键在于|原因如下|本质上说|换句话说)[：:]') | ForEach-Object { $_.Value })
$metaNarrationHits = @([regex]::Matches($cnBody, '(本节将介绍|下面我们将讨论|下文将分析|本文的结构安排如下|如前所述|本章小结|本文只是初步尝试|抛砖引玉|笔者水平有限|敬请指正)') | ForEach-Object { $_.Value })
$coinedLabelHits   = @([regex]::Matches($cnBody, '[\u4e00-\u9fff]{2,4}(护栏|底座|中台|抓手|闭环体系|驱动体系|保障机制|认证协议)') | ForEach-Object { $_.Value })

# Anti-cheat zero-width & Cyrillic homoglyph guard (U+200B..200D, U+2060, U+0400..04FF)
$cheatChars = ([regex]::Matches($rawTarget, '[\u200B-\u200D\u2060\u0400-\u04FF]')).Count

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

Write-Output "================ 1. AIGC STYLE & PATTERN SCORECARD (v2.0) ================"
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
Write-Output ("[{0}] SingleFormal  : {1,-6} ({2})" -f (Status-Tag ($singleFormalHits.Count -le 15)), $singleFormalHits.Count, (($singleFormalHits | Select-Object -Unique | Select-Object -First 10) -join ', '))
Write-Output ("[{0}] PanguSpaces   : {1,-6} ({2})" -f (Status-Tag ($panguHits.Count -eq 0)), $panguHits.Count, (($panguHits | Select-Object -First 5) -join '; '))
Write-Output ("[{0}] UnicodeSubSup : {1,-6} (Target 0)" -f (Status-Tag ($uniSubSup -eq 0)), $uniSubSup)
Write-Output ("[{0}] InlineBold    : {1,-6} (Target 0 in body)" -f (Status-Tag ($inlineBold -eq 0)), $inlineBold)
Write-Output ("[{0}] ZeroCheatChar : {1,-6} (Zero-width / Cyrillic homoglyphs MUST be 0)" -f (Hard-Tag ($cheatChars -eq 0)), $cheatChars)

# ==============================================================================
# 2. CITATION ORDER AUDIT (OPTIONAL)
# ==============================================================================
if ($CheckCitations) {
    Write-Output "`n================ 2. CITATION ORDER AUDIT ================"
    $splitRefs = $rawTarget -split '(?m)^(?:#{1,3}\s*)?参考文献[：:]?\s*$'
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
}

# ==============================================================================
# 3. ZERO-LOSS + QUALIFIER CONSERVATION REGRESSION (OPTIONAL)
# ==============================================================================
if (-not [string]::IsNullOrWhiteSpace($BaselinePath)) {
    Write-Output "`n================ 3. ZERO-LOSS & QUALIFIER REGRESSION ================"
    if (-not (Test-Path -LiteralPath $BaselinePath)) {
        Write-Warning "BaselinePath not found: $BaselinePath"
    } else {
        $rawBase  = Read-ManuscriptText -Path $BaselinePath
        $baseBody = Get-CleanChineseBody -RawText $rawBase
        $baseNums = Get-NumberSet $rawBase
        $newNums  = Get-NumberSet $rawTarget
        $onlyOld  = @($baseNums | Where-Object { -not $newNums.Contains($_) }) | Sort-Object
        $onlyNew  = @($newNums  | Where-Object { -not $baseNums.Contains($_) }) | Sort-Object

        $baseEq = @([regex]::Matches($rawBase, '(?m)^#OMML:.*$'))
        $newEq  = @([regex]::Matches($rawTarget, '(?m)^#OMML:.*$'))
        $eqDiff = 0
        for ($i = 0; $i -lt [Math]::Max($baseEq.Count, $newEq.Count); $i++) {
            $bVal = if ($i -lt $baseEq.Count) { $baseEq[$i].Value.Trim() } else { "" }
            $nVal = if ($i -lt $newEq.Count)  { $newEq[$i].Value.Trim() }  else { "" }
            if ($bVal -ne $nVal) { $eqDiff++ }
        }

        $baseTbl = @([regex]::Matches($rawBase, '(?s)#SPAN_TABLE:[^\r\n]+\r?\n(.*?)#END_SPAN_TABLE'))
        $newTbl  = @([regex]::Matches($rawTarget, '(?s)#SPAN_TABLE:[^\r\n]+\r?\n(.*?)#END_SPAN_TABLE'))
        $tblDiff = 0
        for ($i = 0; $i -lt [Math]::Max($baseTbl.Count, $newTbl.Count); $i++) {
            $bVal = if ($i -lt $baseTbl.Count) { $baseTbl[$i].Groups[1].Value.Trim() } else { "" }
            $nVal = if ($i -lt $newTbl.Count)  { $newTbl[$i].Groups[1].Value.Trim() }  else { "" }
            if ($bVal -ne $nVal) { $tblDiff++ }
        }

        $baseSplit = $rawBase -split '(?m)^(?:#{1,3}\s*)?参考文献[：:]?\s*$'
        $newSplit  = $rawTarget -split '(?m)^(?:#{1,3}\s*)?参考文献[：:]?\s*$'
        $refsIdentical = if ($baseSplit.Count -gt 1 -and $newSplit.Count -gt 1) {
            ($baseSplit[-1].Trim() -eq $newSplit[-1].Trim())
        } else { $true }

        # Epistemic qualifier conservation check (inspired by Academic-Humanizer / Humanizer-zh)
        $qualRe = '(可能|或许|也许|通常|一般而言|一般来说|往往|在某些情况下|在一定条件下|在一定程度上|倾向于|左右|大约|约(?=\d))'
        $baseQual = ([regex]::Matches($baseBody, $qualRe)).Count
        $newQual  = ([regex]::Matches($cnBody, $qualRe)).Count
        $qualOk   = ($baseQual -eq 0 -or $newQual -ge [Math]::Floor($baseQual * 0.65))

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
    $fnameClean = -not ($fname -match '(AIGC|降重|去AI|改写|AI版)')

    $zp = [System.IO.Compression.ZipFile]::OpenRead($inspectDocx)
    try {
        $allXml = New-Object System.Text.StringBuilder
        $docXml = ""; $coreXml = ""
        foreach ($ent in $zp.Entries) {
            if ($ent.FullName -match '\.(xml|rels)$') {
                $sr = New-Object System.IO.StreamReader($ent.Open(), [Text.Encoding]::UTF8)
                $t = $sr.ReadToEnd(); $sr.Close()
                [void]$allXml.AppendLine($t)
                if ($ent.FullName -eq "word/document.xml") { $docXml = $t }
                if ($ent.FullName -eq "docProps/core.xml") { $coreXml = $t }
            }
        }
    } finally { $zp.Dispose() }

    $allXmlStr = $allXml.ToString()
    $nonBlack  = ([regex]::Matches($allXmlStr, 'w:color="(?!000000|auto)([^"]+)"|w:val="(?!000000)([0-9A-Fa-f]{6})"')).Count
    $shadings  = ([regex]::Matches($allXmlStr, '<w:shd\b')).Count
    $ommlCnt   = ([regex]::Matches($docXml, '<m:oMath>')).Count
    $coreClean = -not ($coreXml -match '(AIGC|ChatGPT|Gemini|Claude|DeepSeek|降重)')
    $plainDocx = [regex]::Replace($docXml, '<[^>]+>', '')
    $docxUni   = ([regex]::Matches($plainDocx, '[₀₁₂₃₄₅₆₇₈₉⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]')).Count
    $docxCheat = ([regex]::Matches($plainDocx, '[\u200B-\u200D\u2060\u0400-\u04FF]')).Count

    Write-Output ("[{0}] Filename Clean         : {1} ({2})" -f (Status-Tag $fnameClean), $fnameClean, $fname)
    Write-Output ("[{0}] core.xml Metadata Clean: {1}" -f (Status-Tag $coreClean), $coreClean)
    Write-Output ("[{0}] Pure Black (#000000)   : NonBlackHits={1}" -f (Status-Tag ($nonBlack -eq 0)), $nonBlack)
    Write-Output ("[{0}] Zero Table Shading     : CellShadings={1}" -f (Status-Tag ($shadings -eq 0)), $shadings)
    Write-Output ("[{0}] Zero Unicode Sub/Sup   : Hits={1}" -f (Status-Tag ($docxUni -eq 0)), $docxUni)
    Write-Output ("[{0}] Zero Cheat Chars (DOCX): Hits={1}" -f (Hard-Tag ($docxCheat -eq 0)), $docxCheat)
    Write-Output ("       Native OMML Equations : {0}" -f $ommlCnt)
}
if ($cheatChars -gt 0) { exit 3 }
