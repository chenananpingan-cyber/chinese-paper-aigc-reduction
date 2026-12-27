﻿<#
.SYNOPSIS
    Safe in-place OOXML text replacement for Word (.docx) files without breaking formatting (v2.2.0).
.DESCRIPTION
    Pure PowerShell/.NET implementation (zero Python/lxml dependency). Modifies ONLY
    direct/non-nested <w:t> text nodes inside word/document.xml while handling text split
    across multiple <w:r> runs. Never swallows nested <w:txbxContent>, <w:tbl>, <m:oMath>,
    <w:delText>, or <w:instrText>. Protects superscript/subscript (<w:vertAlign>), Word
    citation/cross-reference fields (<w:fldChar>/<w:fldSimple>), and hyperlinks (<w:hyperlink>).
    Supports -DryRun preview, -Strict atomic abort, multi-paragraph ambiguity warnings,
    non-clobbering .bak backups, atomic .tmp replacement, and post-write XML verification.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\rewrite_docx_safe.ps1 `
      -DocxPath ".\paper.docx" -ReplacementsPath ".\replacements.json" -DryRun
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$DocxPath,

    [Parameter(Mandatory = $true)]
    [string]$ReplacementsPath,

    [switch]$NoBackup,

    [switch]$AllowStyledCross,

    [switch]$DryRun,

    [switch]$Strict
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not (Test-Path -LiteralPath $DocxPath)) { Write-Error "DocxPath not found: $DocxPath"; exit 1 }
if (-not (Test-Path -LiteralPath $ReplacementsPath)) { Write-Error "ReplacementsPath not found: $ReplacementsPath"; exit 1 }

$resolvedDocx = (Resolve-Path -LiteralPath $DocxPath).Path
$repJsonRaw = [System.IO.File]::ReadAllText($ReplacementsPath, [Text.Encoding]::UTF8)
$parsedJson = ConvertFrom-Json -InputObject $repJsonRaw
$reps = New-Object System.Collections.Generic.List[object]
if ($null -ne $parsedJson) {
    foreach ($item in $parsedJson) { [void]$reps.Add($item) }
}
if ($reps.Count -eq 0) { Write-Error "No replacement entries found in $ReplacementsPath"; exit 1 }

# Read all ZIP entries into memory preserving exact bytes
$zipEntries = [ordered]@{}
$origSize = (Get-Item -LiteralPath $resolvedDocx).Length
$zpIn = [System.IO.Compression.ZipFile]::OpenRead($resolvedDocx)
try {
    foreach ($ent in $zpIn.Entries) {
        $ms = New-Object System.IO.MemoryStream
        $st = $ent.Open()
        $st.CopyTo($ms)
        $st.Close()
        $zipEntries[$ent.FullName.Replace('\', '/')] = $ms.ToArray()
        $ms.Dispose()
    }
} finally {
    $zpIn.Dispose()
}

if (-not $zipEntries.Contains("word/document.xml")) {
    Write-Error "Invalid DOCX: missing word/document.xml"
    exit 1
}

$xmlTextOrig = [Text.Encoding]::UTF8.GetString($zipEntries["word/document.xml"])
$xmlDoc = New-Object System.Xml.XmlDocument
$xmlDoc.PreserveWhitespace = $true
$xmlDoc.LoadXml($xmlTextOrig)

$nsMgr = New-Object System.Xml.XmlNamespaceManager($xmlDoc.NameTable)
$wNs   = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
$xmlNs = "http://www.w3.org/XML/1998/namespace"
$nsMgr.AddNamespace("w", $wNs)

function Set-TextNodePreserve {
    param([System.Xml.XmlElement]$tNode, [string]$val)
    $tNode.InnerText = $val
    if ($val.Length -gt 0 -and ($val.StartsWith(" ") -or $val.EndsWith(" "))) {
        $attr = $tNode.OwnerDocument.CreateAttribute("xml", "space", $xmlNs)
        $attr.Value = "preserve"
        [void]$tNode.Attributes.SetNamedItem($attr)
    }
}

function Collect-OwnTMeta {
    param([System.Xml.XmlNode]$pNode, [System.Xml.XmlNamespaceManager]$UseNsMgr = $nsMgr)
    $items = New-Object System.Collections.Generic.List[object]
    $state = @{ FieldDepth = 0; HlSeq = 0 }

    function Run-HasVertAlign([System.Xml.XmlNode]$rNode) {
        $va = $rNode.SelectSingleNode("./w:rPr/w:vertAlign", $UseNsMgr)
        return ($null -ne $va)
    }

    function Walk-P([System.Xml.XmlNode]$node, [bool]$inSimpleFld, [int]$hlId, [bool]$curVert) {
        foreach ($ch in $node.ChildNodes) {
            if ($ch.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }
            $ln = $ch.LocalName
            if ($ln -in @('del', 'delText', 'instrText', 'oMath', 'oMathPara', 'txbxContent', 'tbl', 'p', 'fallback')) { continue }
            if ($ln -eq 'fldChar') {
                $ftype = $ch.GetAttribute("fldCharType", $wNs)
                if ([string]::IsNullOrEmpty($ftype)) { $ftype = $ch.GetAttribute("w:fldCharType") }
                if ($ftype -eq 'begin') { $state.FieldDepth++ }
                elseif ($ftype -eq 'end' -and $state.FieldDepth -gt 0) { $state.FieldDepth-- }
                continue
            }
            if ($ln -eq 'fldSimple') {
                Walk-P $ch $true $hlId $curVert
            } elseif ($ln -eq 'hyperlink') {
                $state.HlSeq++
                Walk-P $ch $inSimpleFld $state.HlSeq $curVert
            } elseif ($ln -eq 'r') {
                $va = Run-HasVertAlign $ch
                Walk-P $ch $inSimpleFld $hlId $va
            } elseif ($ln -eq 't' -and $ch.NamespaceURI -eq $wNs) {
                $items.Add([PSCustomObject]@{
                    Node  = $ch
                    Vert  = $curVert
                    Field = ($inSimpleFld -or ($state.FieldDepth -gt 0))
                    Hl    = $hlId
                })
            } else {
                Walk-P $ch $inSimpleFld $hlId $curVert
            }
        }
    }

    Walk-P $pNode $false 0 $false
    return ,$items
}

function Get-ParagraphPlainText {
    param([System.Xml.XmlNode]$pNode, [System.Xml.XmlNamespaceManager]$UseNsMgr = $nsMgr)
    $meta = Collect-OwnTMeta -pNode $pNode -UseNsMgr $UseNsMgr
    $sb = New-Object System.Text.StringBuilder
    foreach ($it in $meta) { [void]$sb.Append($it.Node.InnerText) }
    return $sb.ToString()
}

function Replace-InParagraph {
    param([System.Xml.XmlNode]$pNode, [string]$oldText, [string]$newText, [bool]$allowStyled)
    $meta = Collect-OwnTMeta $pNode
    if ($meta.Count -eq 0) { return "MISS" }

    $sbFull = New-Object System.Text.StringBuilder
    foreach ($it in $meta) { [void]$sbFull.Append($it.Node.InnerText) }
    $full = $sbFull.ToString()
    $idx = $full.IndexOf($oldText, [System.StringComparison]::Ordinal)
    if ($idx -lt 0) { return "MISS" }

    $charNode = New-Object System.Collections.Generic.List[int]
    $charOff  = New-Object System.Collections.Generic.List[int]
    for ($ni = 0; $ni -lt $meta.Count; $ni++) {
        $s = $meta[$ni].Node.InnerText
        for ($ci = 0; $ci -lt $s.Length; $ci++) {
            $charNode.Add($ni)
            $charOff.Add($ci)
        }
    }

    $startNode = $charNode[$idx]
    $startOff  = $charOff[$idx]
    $endPos    = $idx + $oldText.Length - 1
    $endNode   = $charNode[$endPos]
    $endOff    = $charOff[$endPos]

    if (-not $allowStyled) {
        # 1) Protect Word fields (EndNote/NoteExpress/Zotero citations & cross-refs)
        for ($chk = $startNode; $chk -le $endNode; $chk++) {
            if ($meta[$chk].Field) { return ("STYLED_GUARD:field:" + $meta[$chk].Node.InnerText) }
        }
        # 2) Protect hyperlink boundaries
        $hlSet = New-Object System.Collections.Generic.HashSet[int]
        $hlTxt = ""
        for ($chk = $startNode; $chk -le $endNode; $chk++) {
            [void]$hlSet.Add($meta[$chk].Hl)
            if ($meta[$chk].Hl -gt 0 -and $hlTxt -eq "") { $hlTxt = $meta[$chk].Node.InnerText }
        }
        if ($hlSet.Count -gt 1) { return ("STYLED_GUARD:hyperlink:" + $hlTxt) }
        # 3) Protect superscript/subscript (<w:vertAlign>) across runs
        if ($startNode -ne $endNode) {
            for ($chk = $startNode; $chk -le $endNode; $chk++) {
                if ($meta[$chk].Vert) { return ("STYLED_GUARD:vertAlign:" + $meta[$chk].Node.InnerText) }
            }
        }
    }

    $prefix = $meta[$startNode].Node.InnerText.Substring(0, $startOff)
    $suffix = $meta[$endNode].Node.InnerText.Substring($endOff + 1)

    if ($startNode -eq $endNode) {
        Set-TextNodePreserve -tNode $meta[$startNode].Node -val ($prefix + $newText + $suffix)
    } else {
        Set-TextNodePreserve -tNode $meta[$startNode].Node -val ($prefix + $newText)
        for ($mid = $startNode + 1; $mid -lt $endNode; $mid++) {
            $meta[$mid].Node.InnerText = ""
        }
        Set-TextNodePreserve -tNode $meta[$endNode].Node -val $suffix
    }
    return "OK"
}

function New-NonClobberingBackup {
    param([string]$Path)
    $baseBak = $Path + ".bak"
    if (-not (Test-Path -LiteralPath $baseBak)) {
        Copy-Item -LiteralPath $Path -Destination $baseBak -Force
        return $baseBak
    }
    $ts = Get-Date -Format "yyyyMMdd_HHmmss"
    $cand = "{0}.{1}" -f $baseBak, $ts
    $seq = 1
    while (Test-Path -LiteralPath $cand) {
        $cand = "{0}.{1}_{2}" -f $baseBak, $ts, $seq
        $seq++
    }
    Copy-Item -LiteralPath $Path -Destination $cand -Force
    return $cand
}

$pNodes = @($xmlDoc.SelectNodes("//w:body//w:p", $nsMgr))
$origChars = 0
foreach ($p in $pNodes) { $origChars += (Get-ParagraphPlainText $p).Length }

$applied = 0
$ambiguousCnt = 0
$failedList = New-Object System.Collections.Generic.List[string]

foreach ($rep in $reps) {
    $sKey = [string]$rep.search_key
    $oldT = [string]$rep.old_text
    $newT = [string]$rep.new_text
    $previewBase = if (-not [string]::IsNullOrEmpty($sKey)) { $sKey } else { $oldT }
    $preview = if ($previewBase.Length -gt 36) { $previewBase.Substring(0, 36) + "..." } else { $previewBase }

    if ([string]::IsNullOrEmpty($oldT)) {
        $failedList.Add("(empty old_text for key: $preview)")
        continue
    }

    $matches = New-Object System.Collections.Generic.List[System.Xml.XmlNode]
    foreach ($p in $pNodes) {
        $pFull = Get-ParagraphPlainText $p
        if ([string]::IsNullOrWhiteSpace($pFull)) { continue }
        $keyOk = ([string]::IsNullOrEmpty($sKey) -or $pFull.Contains($sKey))
        if ($keyOk -and $pFull.Contains($oldT)) {
            $matches.Add($p)
        }
    }

    if ($matches.Count -eq 0) {
        $failedList.Add($preview)
        Write-Warning ("  MISS: " + $preview)
        continue
    }

    if ($matches.Count -gt 1) {
        $ambiguousCnt++
        Write-Warning ("  WARN_AMBIGUOUS: [{0}] matched {1} paragraphs (add a more specific search_key to disambiguate)." -f $preview, $matches.Count)
        if ($Strict) {
            $failedList.Add("AMBIGUOUS($($matches.Count)): $preview")
            continue
        }
    }

    $res = Replace-InParagraph -pNode $matches[0] -oldText $oldT -newText $newT -allowStyled $AllowStyledCross.IsPresent
    if ($res -eq "OK") {
        $applied++
        $okTag = if ($DryRun) { "  DRY_OK: " } else { "  OK: " }
        Write-Output ($okTag + $preview)
    } elseif ($res.StartsWith("STYLED_GUARD:")) {
        $parts = $res.Split(":", 3)
        $kind = if ($parts.Count -gt 1) { $parts[1] } else { "styled" }
        $styledTxt = if ($parts.Count -gt 2) { $parts[2] } else { "" }
        $failedList.Add("STYLED_GUARD(${kind}:${styledTxt}): $preview")
        Write-Warning ("  SKIPPED_STYLED_RUN: replacement crosses {0} '{1}' in [{2}]. Split around formula/citation/field or pass -AllowStyledCross." -f $kind, $styledTxt, $preview)
    } else {
        $failedList.Add($preview)
        Write-Warning ("  MISS: " + $preview)
    }
}

$simChars = 0
foreach ($p in $pNodes) { $simChars += (Get-ParagraphPlainText $p).Length }

if ($DryRun) {
    Write-Output "`n=== DRY-RUN SUMMARY (NO FILES MODIFIED) ==="
    Write-Output ("Applied={0}/{1} | Failed={2} | Ambiguous={3}" -f $applied, $reps.Count, $failedList.Count, $ambiguousCnt)
    Write-Output ("Chars (simulated): {0} -> {1} (Delta={2})" -f $origChars, $simChars, ($simChars - $origChars))
    if ($failedList.Count -gt 0) { exit 2 }
    Write-Output "DOCX_DRY_RUN_OK"
    exit 0
}

if ($Strict -and $failedList.Count -gt 0) {
    Write-Warning "`n=== STRICT ABORT (NO FILES MODIFIED) ==="
    Write-Warning ("Applied={0}/{1} | Failed={2} | Ambiguous={3}" -f $applied, $reps.Count, $failedList.Count, $ambiguousCnt)
    exit 2
}

if (-not $NoBackup) {
    $bakPath = New-NonClobberingBackup -Path $resolvedDocx
    Write-Output ("BACKUP_CREATED: " + $bakPath)
}

# Serialize updated document.xml (UTF-8 without BOM)
$msXml = New-Object System.IO.MemoryStream
$xmlWriterSettings = New-Object System.Xml.XmlWriterSettings
$xmlWriterSettings.Encoding = New-Object System.Text.UTF8Encoding($false)
$xmlWriterSettings.Indent = $false
$xw = [System.Xml.XmlWriter]::Create($msXml, $xmlWriterSettings)
$xmlDoc.Save($xw)
$xw.Close()
$zipEntries["word/document.xml"] = $msXml.ToArray()
$msXml.Dispose()

# Atomic write to .tmp then replace
$tmpDocx = $resolvedDocx + ".tmp"
if (Test-Path -LiteralPath $tmpDocx) { Remove-Item -Force -LiteralPath $tmpDocx }
$fsOut = New-Object System.IO.FileStream($tmpDocx, [System.IO.FileMode]::Create)
$archOut = New-Object System.IO.Compression.ZipArchive($fsOut, [System.IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($k in $zipEntries.Keys) {
        $entry = $archOut.CreateEntry($k, [System.IO.Compression.CompressionLevel]::Optimal)
        $es = $entry.Open()
        $data = $zipEntries[$k]
        $es.Write($data, 0, $data.Length)
        $es.Close()
    }
} finally {
    $archOut.Dispose()
    $fsOut.Close()
}
Move-Item -LiteralPath $tmpDocx -Destination $resolvedDocx -Force

# Post-write integrity verification
$newSize = (Get-Item -LiteralPath $resolvedDocx).Length
$zpCheck = [System.IO.Compression.ZipFile]::OpenRead($resolvedDocx)
$newChars = 0
$xmlOk = $true
$backslashCnt = 0
try {
    foreach ($ent in $zpCheck.Entries) {
        if ($ent.FullName.Contains('\')) { $backslashCnt++ }
        if ($ent.FullName -eq "word/document.xml") {
            $sr = New-Object System.IO.StreamReader($ent.Open(), [Text.Encoding]::UTF8)
            $chkXml = $sr.ReadToEnd(); $sr.Close()
            $xd = New-Object System.Xml.XmlDocument
            $xd.LoadXml($chkXml)
            $nm = New-Object System.Xml.XmlNamespaceManager($xd.NameTable)
            $nm.AddNamespace("w", $wNs)
            foreach ($cp in $xd.SelectNodes("//w:body//w:p", $nm)) { $newChars += (Get-ParagraphPlainText -pNode $cp -UseNsMgr $nm).Length }
        }
    }
} catch {
    $xmlOk = $false
} finally {
    $zpCheck.Dispose()
}

Write-Output "`n=== REWRITE SUMMARY ==="
Write-Output ("Applied={0}/{1} | Failed={2} | Ambiguous={3} | XMLValid={4} | BackslashPaths={5}" -f $applied, $reps.Count, $failedList.Count, $ambiguousCnt, $xmlOk, $backslashCnt)
Write-Output ("Chars: {0} -> {1} (Delta={2}) | Size: {3} -> {4} bytes" -f $origChars, $newChars, ($newChars - $origChars), $origSize, $newSize)
if (-not $xmlOk -or $failedList.Count -gt 0) { exit 2 }
Write-Output "DOCX_SAFE_REWRITE_OK"
