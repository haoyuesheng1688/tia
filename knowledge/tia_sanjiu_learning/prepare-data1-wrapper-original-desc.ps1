param(
    [string]$ImportRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports_data1_wrapper_original_desc"
)

$ErrorActionPreference = "Stop"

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

$readFilePath = Join-Path $ImportRoot "vbscripts\vbscript_ReadFile_DATA1.xml"
$xml = Load-XmlUtf8 -Path $readFilePath
$node = $xml.SelectSingleNode("//*[local-name()='Code']")
$code = $node.InnerText
$code = Add-DimOnce -Code $code -DimName "idx" -AfterPattern '(?m)^(\s*Dim\s+i,\s*j,field2\s*(?:\r?\n))'

$pattern = '(?s)For i\s*=\s*1 To 15\s+If startLines\s*\+\s*i\s*<=\s*Find1 Then.*?Next'
$match = [regex]::Match($code, $pattern)
if (-not $match.Success) { throw "ReadFile_DATA1 display block not found" }
$block = $match.Value
$block = [regex]::Replace($block, 'For i\s*=\s*1 To 15\s+If startLines\s*\+\s*i\s*<=\s*Find1 Then', "For i = 1 To 15`r`n`tidx = Find1 - startLines - i`r`n`tIf idx >= 0 Then", 1)
$block = [regex]::Replace($block, 'startLines\s*\+\s*i\s*-\s*1', 'idx')
$block = [regex]::Replace($block, 'SmartTags\("data_id_" & i\)\s*=\s*startLines\s*\+\s*i', 'SmartTags("data_id_" & i) = idx + 1', 1)
$block = [regex]::Replace($block, 'SmartTags\("data_id_" & i\)\s*=\s*startLines\s*\+\s*i', 'SmartTags("data_id_" & i) = ""', 1)
$code = $code.Substring(0, $match.Index) + $block + $code.Substring($match.Index + $match.Length)
$node.InnerText = $code
Save-XmlUtf8 -Xml $xml -Path $readFilePath

$wrapperPath = Join-Path $ImportRoot "vbscripts\vbscript_ReadFile_AutoCSV_DATA1.xml"
$xml = Load-XmlUtf8 -Path $wrapperPath
$node = $xml.SelectSingleNode("//*[local-name()='Code']")
$node.InnerText = @'
On Error Resume Next
Dim QueryMinutes

QueryMinutes = SmartTags("AutoCSV_查询分钟数")
If QueryMinutes < 1 Then QueryMinutes = 30
SmartTags("AutoCSV_查询分钟数") = QueryMinutes
SmartTags("结束时间") = Now
SmartTags("开始时间") = DateAdd("n", -QueryMinutes, SmartTags("结束时间"))
SmartTags("启用时间段搜索") = True
SmartTags("变量记录当前页数") = 1
SmartTags("VBS_Run") = 0
ReadFile_DATA1
'@
Save-XmlUtf8 -Xml $xml -Path $wrapperPath

[pscustomobject]@{
    ImportRoot = $ImportRoot
    ReadFileData1 = $readFilePath
    Wrapper = $wrapperPath
}
