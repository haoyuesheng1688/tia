param(
    [string]$WorkRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517",
    [string]$SourceImportName = "imports_recent_minutes",
    [string]$OutputName = "imports_recent_minutes_desc_safe"
)

$ErrorActionPreference = "Stop"

$workspaceRoot = "D:\skills\codex\Tia"
$resolvedWorkRoot = (Resolve-Path -LiteralPath $WorkRoot).Path
if (-not $resolvedWorkRoot.StartsWith($workspaceRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "Refusing to write outside workspace: $resolvedWorkRoot"
}

$sourceRoot = Join-Path $resolvedWorkRoot $SourceImportName
$importRoot = Join-Path $resolvedWorkRoot $OutputName
if (-not (Test-Path -LiteralPath $sourceRoot)) { throw "Missing source import root: $sourceRoot" }

if (Test-Path -LiteralPath $importRoot) {
    $resolvedImportRoot = (Resolve-Path -LiteralPath $importRoot).Path
    if (-not $resolvedImportRoot.StartsWith($resolvedWorkRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Refusing to clear unexpected path: $resolvedImportRoot"
    }
    Remove-Item -LiteralPath $importRoot -Recurse -Force
}
New-Item -ItemType Directory -Force -Path (Join-Path $importRoot "vbscripts"), (Join-Path $importRoot "screens"), (Join-Path $importRoot "tag_tables") | Out-Null

foreach ($name in "vbscript_ReadFile_AutoCSV_DATA1.xml","vbscript_ReadFile_AutoCSV_Audit.xml","vbscript_ReadFile_AutoCSV_Alarm.xml") {
    Copy-Item -LiteralPath (Join-Path $sourceRoot "vbscripts\$name") -Destination (Join-Path $importRoot "vbscripts\$name") -Force
}

function Save-XmlUtf8 {
    param([xml]$Xml, [string]$Path)
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $writer = [System.Xml.XmlWriter]::Create($Path, $settings)
    try { $Xml.Save($writer) } finally { $writer.Close() }
}

function Add-IdxDim {
    param([string]$Code)
    if ($Code -match '(?m)^\s*Dim\s+idx\s*$') { return $Code }
    return [regex]::Replace($Code, '(?m)^(\s*Dim\s+i,\s*field2\s*(?:\r?\n))', "`$1Dim idx`r`n", 1)
}

function Patch-DisplayBlock {
    param(
        [string]$Code,
        [string]$Kind
    )

    if ($Kind -eq "DATA1") {
        $pattern = '(?s)For i = 1 To 15\s+If startLines \+ i <= Find1 Then.*?Next\s+'
        $match = [regex]::Match($Code, $pattern)
        if (-not $match.Success) { throw "DATA1 display block not found" }
        $block = $match.Value
        $block = [regex]::Replace($block, 'For i = 1 To 15\s+If startLines \+ i <= Find1 Then', "For i = 1 To 15`r`n`tidx = Find1 - startLines - i`r`n`tIf idx >= 0 Then", 1)
        $block = $block -replace 'startLines \+ i - 1', 'idx'
        $block = [regex]::Replace($block, 'SmartTags\("data_id_" & i\) = startLines \+ i', 'SmartTags("data_id_" & i) = idx + 1', 1)
        $block = [regex]::Replace($block, 'SmartTags\("data_id_" & i\) = startLines \+ i', 'SmartTags("data_id_" & i) = ""', 1)
        return $Code.Substring(0, $match.Index) + $block + $Code.Substring($match.Index + $match.Length)
    }

    if ($Kind -eq "Audit") {
        $pattern = '(?s)For i = 1 To 15\s+If \(i \+ startLines\) <= KeepCount Then.*?Next\s+'
        $match = [regex]::Match($Code, $pattern)
        if (-not $match.Success) { throw "Audit display block not found" }
        $block = $match.Value
        $block = [regex]::Replace($block, 'For i = 1 To 15\s+If \(i \+ startLines\) <= KeepCount Then', "For i = 1 To 15`r`n`tidx = KeepCount - startLines - i`r`n`tIf idx >= 0 Then", 1)
        $block = $block -replace 'startLines \+ i - 1', 'idx'
        return $Code.Substring(0, $match.Index) + $block + $Code.Substring($match.Index + $match.Length)
    }

    if ($Kind -eq "Alarm") {
        $pattern = '(?s)For i = 1 To 15\s+If startLines \+ i <= KeepCount Then.*?Next\s+'
        $match = [regex]::Match($Code, $pattern)
        if (-not $match.Success) { throw "Alarm display block not found" }
        $block = $match.Value
        $block = [regex]::Replace($block, 'For i = 1 To 15\s+If startLines \+ i <= KeepCount Then', "For i = 1 To 15`r`n`tidx = KeepCount - startLines - i`r`n`tIf idx >= 0 Then", 1)
        $block = $block -replace 'startLines \+ i - 1', 'idx'
        return $Code.Substring(0, $match.Index) + $block + $Code.Substring($match.Index + $match.Length)
    }

    throw "Unknown kind: $Kind"
}

function Patch-VBScript {
    param([string]$Path, [string]$Kind)
    [xml]$xml = Get-Content -LiteralPath $Path -Raw
    $codeNode = $xml.SelectSingleNode("//*[local-name()='Code']")
    if (-not $codeNode) { throw "Cannot find Code node: $Path" }
    $code = Add-IdxDim -Code $codeNode.InnerText
    $code = Patch-DisplayBlock -Code $code -Kind $Kind
    $codeNode.InnerText = $code
    Save-XmlUtf8 -Xml $xml -Path $Path
}

Patch-VBScript -Path (Join-Path $importRoot "vbscripts\vbscript_ReadFile_AutoCSV_DATA1.xml") -Kind "DATA1"
Patch-VBScript -Path (Join-Path $importRoot "vbscripts\vbscript_ReadFile_AutoCSV_Audit.xml") -Kind "Audit"
Patch-VBScript -Path (Join-Path $importRoot "vbscripts\vbscript_ReadFile_AutoCSV_Alarm.xml") -Kind "Alarm"

[pscustomobject]@{
    ImportRoot = $importRoot
    VBScripts = Join-Path $importRoot "vbscripts"
}
