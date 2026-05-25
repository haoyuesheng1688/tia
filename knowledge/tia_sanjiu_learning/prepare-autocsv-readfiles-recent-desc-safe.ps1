param(
    [string]$WorkRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517",
    [string]$OutputName = "imports_readfiles_recent_desc_safe"
)

$ErrorActionPreference = "Stop"

$workspaceRoot = "D:\skills\codex\Tia"
$resolvedWorkRoot = (Resolve-Path -LiteralPath $WorkRoot).Path
if (-not $resolvedWorkRoot.StartsWith($workspaceRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "Refusing to write outside workspace: $resolvedWorkRoot"
}

$sourceDir = Join-Path $resolvedWorkRoot "export_current_vbscripts_for_minutes\exports\vbscripts"
if (-not (Test-Path -LiteralPath $sourceDir)) { throw "Missing clean exported VBScript source: $sourceDir" }

$importRoot = Join-Path $resolvedWorkRoot $OutputName
if (Test-Path -LiteralPath $importRoot) {
    $resolvedImportRoot = (Resolve-Path -LiteralPath $importRoot).Path
    if (-not $resolvedImportRoot.StartsWith($resolvedWorkRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Refusing to clear unexpected path: $resolvedImportRoot"
    }
    Remove-Item -LiteralPath $importRoot -Recurse -Force
}
New-Item -ItemType Directory -Force -Path (Join-Path $importRoot "vbscripts"), (Join-Path $importRoot "screens"), (Join-Path $importRoot "tag_tables") | Out-Null

foreach ($name in "vbscript_ReadFile_AutoCSV_DATA1.xml","vbscript_ReadFile_AutoCSV_Audit.xml","vbscript_ReadFile_AutoCSV_Alarm.xml") {
    Copy-Item -LiteralPath (Join-Path $sourceDir $name) -Destination (Join-Path $importRoot "vbscripts\$name") -Force
}

function Load-XmlUtf8 {
    param([string]$Path)
    $text = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
    $xml = New-Object System.Xml.XmlDocument
    $xml.PreserveWhitespace = $true
    $xml.LoadXml($text)
    return $xml
}

function Save-XmlUtf8 {
    param([xml]$Xml, [string]$Path)
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $writer = [System.Xml.XmlWriter]::Create($Path, $settings)
    try { $Xml.Save($writer) } finally { $writer.Close() }
}

function Add-DimOnce {
    param([string]$Code, [string]$DimName, [string]$AfterPattern)
    if ($Code -match "(?m)^\s*Dim\s+$([regex]::Escape($DimName))\s*$") { return $Code }
    return [regex]::Replace($Code, $AfterPattern, "`$1Dim $DimName`r`n", 1)
}

function Apply-RecentMinutes {
    param([string]$Code)
    $Code = Add-DimOnce -Code $Code -DimName "QueryMinutes" -AfterPattern '(?m)^(\s*Dim\s+.*stime.*(?:\r?\n))'
    $recentBlock = @'
QueryMinutes = SmartTags("AutoCSV_查询分钟数")
If QueryMinutes < 1 Then QueryMinutes = 30
SmartTags("AutoCSV_查询分钟数") = QueryMinutes
etime = Now
stime = DateAdd("n", -QueryMinutes, etime)
SmartTags("结束时间") = etime
SmartTags("开始时间") = stime
SmartTags("启用时间段搜索") = True
'@
    $pattern = '(?s)If\s+SmartTags\("开始时间"\)\s*<\s*SmartTags\("结束时间"\)\s*Then\s*\r?\n\s*stime\s*=\s*SmartTags\("开始时间"\)\s*\r?\n\s*etime\s*=\s*SmartTags\("结束时间"\)\s*\r?\n\s*Else\s*\r?\n\s*(?:etime\s*=\s*SmartTags\("开始时间"\)\s*\r?\n\s*stime\s*=\s*SmartTags\("结束时间"\)|stime\s*=\s*SmartTags\("结束时间"\)\s*\r?\n\s*etime\s*=\s*SmartTags\("开始时间"\))\s*\r?\n\s*End\s+If'
    if ($Code -notmatch $pattern) { throw "Cannot find start/end time block" }
    return [regex]::Replace($Code, $pattern, $recentBlock, 1)
}

function Apply-DescendingDisplay {
    param([string]$Code, [string]$Kind)
    $Code = Add-DimOnce -Code $Code -DimName "idx" -AfterPattern '(?m)^(\s*Dim\s+i,\s*field2\s*(?:\r?\n))'

    if ($Kind -eq "DATA1") {
        $pattern = '(?s)For i = 1 To 15\s+If startLines \+ i <= Find1 Then.*?Next\s+'
        $match = [regex]::Match($Code, $pattern)
        if (-not $match.Success) { throw "DATA1 display block not found" }
        $block = $match.Value
        $block = [regex]::Replace($block, 'For i = 1 To 15\s+If startLines \+ i <= Find1 Then', "For i = 1 To 15`r`n`tidx = Find1 - startLines - i`r`n`tIf idx >= 0 Then", 1)
        $block = $block -replace 'startLines \+ i - 1', 'idx'
        $block = [regex]::Replace($block, 'SmartTags\("data_id_" & i\) = startLines \+ i', 'SmartTags("data_id_" & i) = idx + 1', 1)
        $block = [regex]::Replace($block, 'SmartTags\("data_id_" & i\) = startLines \+ i', 'SmartTags("data_id_" & i) = ""', 1)
        $block = [regex]::Replace($block, '(Else\s+SmartTags\("data_id_" & i\) = )idx \+ 1', '$1""', 1)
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
    $xml = Load-XmlUtf8 -Path $Path
    $codeNode = $xml.SelectSingleNode("//*[local-name()='Code']")
    if (-not $codeNode) { throw "Cannot find Code node: $Path" }
    $code = $codeNode.InnerText
    $code = Apply-RecentMinutes -Code $code
    $code = Apply-DescendingDisplay -Code $code -Kind $Kind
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
