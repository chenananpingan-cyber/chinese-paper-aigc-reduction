<#
.SYNOPSIS
    Safe in-place OOXML text replacement for Word (.docx) files without breaking formatting.
.DESCRIPTION
    Pure PowerShell/.NET implementation (zero Python/lxml dependency). Modifies ONLY
    <w:t> text nodes inside word/document.xml while handling text split across multiple
    <w:r> runs. Preserves styles, three-line tables, images, OMML equations, headers,
    and footers. Creates a .bak backup automatically, writes atomically via .tmp,
    keeps ISO/IEC 29500 forward-slash ZIP paths, and verifies XML integrity afterward.
.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\rewrite_docx_safe.ps1 `
      -DocxPath ".\paper.docx" -ReplacementsPath ".\replacements.json"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$DocxPath,

    [Parameter(Mandatory = $true)]
    [string]$ReplacementsPath,

    [switch]$NoBackup,

    [switch]$AllowStyledCross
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

# Create safety backup unless -NoBackup specified
if (-not $NoBackup) {
    $bakPath = $resolvedDocx + ".bak"
    Copy-Item -LiteralPath $resolvedDocx -Destination $bakPath -Force
    Write-Output ("BACKUP_CREATED: " + $bakPath)
}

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
$wNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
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

function Test-RunHasVertAlign {
    param([System.Xml.XmlNode]$tNode)
    $rNode = $tNode.ParentNode
    if ($null -eq $rNode) { return $false }
    $va = $rNode.SelectSingleNode("./w:rPr/w:vertAlign", $nsMgr)
    return ($null -ne $va)
}

function Replace-InParagraph {
    param([System.Xml.XmlNode]$pNode, [string]$oldText, [string]$newText, [bool]$allowStyled)
    $tNodes = @($pNode.SelectNodes(".//w:t", $nsMgr))
    if ($tNodes.Count -eq 0) { return "MISS" }

    $sbFull = New-Object System.Text.StringBuilder
    foreach ($tn in $tNodes) { [void]$sbFull.Append($tn.InnerText) }
    $full = $sbFull.ToString()
    $idx = $full.IndexOf($oldText, [System.StringComparison]::Ordinal)
    if ($idx -lt 0) { return "MISS" }

    # Fast path: single <w:t> contains entire oldText
    foreach ($tn in $tNodes) {
        $cur = $tn.InnerText
        $pos = $cur.IndexOf($oldText, [System.StringComparison]::Ordinal)
        if ($pos -ge 0) {
            $updated = $cur.Substring(0, $pos) + $newText + $cur.Substring($pos + $oldText.Length)
            Set-TextNodePreserve -tNode $tn -val $updated
            return "OK"
        }
    }

    # Cross-run path: map each character index to (nodeIndex, charOffset)
    $charNode = New-Object System.Collections.Generic.List[int]
    $charOff  = New-Object System.Collections.Generic.List[int]
    for ($ni = 0; $ni -lt $tNodes.Count; $ni++) {
        $s = $tNodes[$ni].InnerText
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

    # Guard against flattening superscript/subscript runs (e.g., CO2 subscript or [1] citation)
    if (-not $allowStyled -and $startNode -ne $endNode) {
        for ($chk = $startNode; $chk -le $endNode; $chk++) {
            if (Test-RunHasVertAlign -tNode $tNodes[$chk]) {
                return ("STYLED_GUARD:" + $tNodes[$chk].InnerText)
            }
        }
    }

    $prefix = $tNodes[$startNode].InnerText.Substring(0, $startOff)
    $suffix = $tNodes[$endNode].InnerText.Substring($endOff + 1)

    if ($startNode -eq $endNode) {
        Set-TextNodePreserve -tNode $tNodes[$startNode] -val ($prefix + $newText + $suffix)
    } else {
        Set-TextNodePreserve -tNode $tNodes[$startNode] -val ($prefix + $newText)
        for ($mid = $startNode + 1; $mid -lt $endNode; $mid++) {
            $tNodes[$mid].InnerText = ""
        }
        Set-TextNodePreserve -tNode $tNodes[$endNode] -val $suffix
    }
    return "OK"
}

$pNodes = @($xmlDoc.SelectNodes("//w:body//w:p", $nsMgr))
$origChars = 0
foreach ($p in $pNodes) {
    foreach ($tn in $p.SelectNodes(".//w:t", $nsMgr)) { $origChars += $tn.InnerText.Length }
}

$applied = 0
$failedList = New-Object System.Collections.Generic.List[string]

foreach ($rep in $reps) {
    $sKey = [string]$rep.search_key
    $oldT = [string]$rep.old_text
    $newT = [string]$rep.new_text
    if ([string]::IsNullOrEmpty($oldT)) {
        $failedList.Add("(empty old_text for key: $sKey)")
        continue
    }

    $matched = $false
    foreach ($p in $pNodes) {
        $sbP = New-Object System.Text.StringBuilder
        foreach ($tn in $p.SelectNodes(".//w:t", $nsMgr)) { [void]$sbP.Append($tn.InnerText) }
        $pFull = $sbP.ToString()
        if ([string]::IsNullOrWhiteSpace($pFull)) { continue }

        $keyOk = ([string]::IsNullOrEmpty($sKey) -or $pFull.Contains($sKey))
        if ($keyOk -and $pFull.Contains($oldT)) {
            $res = Replace-InParagraph -pNode $p -oldText $oldT -newText $newT -allowStyled $AllowStyledCross.IsPresent
            $preview = if ($sKey.Length -gt 36) { $sKey.Substring(0, 36) + "..." } else { $sKey }
            if ($res -eq "OK") {
                $applied++
                $matched = $true
                Write-Output ("  OK: " + $preview)
                break
            } elseif ($res.StartsWith("STYLED_GUARD:")) {
                $styledTxt = $res.Substring(13)
                $matched = $true
                $failedList.Add("STYLED_GUARD($styledTxt): $preview")
                Write-Warning ("  SKIPPED_STYLED_RUN: replacement crosses superscript/subscript '$styledTxt' in [$preview]. Split around formula/citation or pass -AllowStyledCross.")
                break
            }
        }
    }
    if (-not $matched) {
        $preview = if ($sKey.Length -gt 40) { $sKey.Substring(0, 40) + "..." } else { $sKey }
        $failedList.Add($preview)
        Write-Warning ("  MISS: " + $preview)
    }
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
            foreach ($tn in $xd.SelectNodes("//w:body//w:t", $nm)) { $newChars += $tn.InnerText.Length }
        }
    }
} catch {
    $xmlOk = $false
} finally {
    $zpCheck.Dispose()
}

Write-Output ("`n=== REWRITE SUMMARY ===")
Write-Output ("Applied={0}/{1} | Failed={2} | XMLValid={3} | BackslashPaths={4}" -f $applied, $reps.Count, $failedList.Count, $xmlOk, $backslashCnt)
Write-Output ("Chars: {0} -> {1} (Delta={2}) | Size: {3} -> {4} bytes" -f $origChars, $newChars, ($newChars - $origChars), $origSize, $newSize)
if (-not $xmlOk -or $failedList.Count -gt 0) { exit 2 }
Write-Output "DOCX_SAFE_REWRITE_OK"
