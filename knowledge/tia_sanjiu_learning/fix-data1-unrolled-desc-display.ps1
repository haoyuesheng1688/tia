param(
    [string]$SourcePath = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\verify_current_data1_row_issue\exports\vbscripts\vbscript_ReadFile_DATA1.xml",
    [string]$OutputRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports_data1_unrolled_desc"
)

$ErrorActionPreference = "Stop"

if (Test-Path -LiteralPath $OutputRoot) { Remove-Item -LiteralPath $OutputRoot -Recurse -Force }
$vbDir = Join-Path $OutputRoot "vbscripts"
New-Item -ItemType Directory -Force -Path $vbDir, (Join-Path $OutputRoot "screens"), (Join-Path $OutputRoot "tag_tables") | Out-Null
$target = Join-Path $vbDir "vbscript_ReadFile_DATA1.xml"
Copy-Item -LiteralPath $SourcePath -Destination $target -Force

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

$xml = Load-XmlUtf8 -Path $target
$node = $xml.SelectSingleNode("//*[local-name()='Code']")
$code = $node.InnerText
if ($code -notmatch '(?m)^\s*Dim\s+idx\s*$') {
    $code = [regex]::Replace($code, '(?m)^(\s*Dim\s+i,\s*j,field2\s*(?:\r?\n))', "`$1Dim idx`r`n", 1)
}

$rows = New-Object System.Text.StringBuilder
for ($n = 1; $n -le 15; $n++) {
    $offset = $n
    [void]$rows.AppendLine("idx = Find1 - startLines - $offset")
    [void]$rows.AppendLine("If idx >= 0 Then")
    [void]$rows.AppendLine("	SmartTags(""data_id_$n"") = idx + 1")
    [void]$rows.AppendLine("	SmartTags(""data_时间_$n"") = data_T(idx)")
    [void]$rows.AppendLine("	SmartTags(""data_进风温度_$n"") = data_1(idx)")
    [void]$rows.AppendLine("	SmartTags(""data_出风温度_$n"") = data_2(idx)")
    [void]$rows.AppendLine("	SmartTags(""data_进风高效_$n"") = data_3(idx)")
    [void]$rows.AppendLine("	SmartTags(""data_布袋压差_$n"") = data_4(idx)")
    [void]$rows.AppendLine("	SmartTags(""data_塔内压力_$n"") = data_5(idx)")
    [void]$rows.AppendLine("	SmartTags(""data_雾化频率_$n"") = data_6(idx)")
    [void]$rows.AppendLine("	SmartTags(""data_引风频率_$n"") = data_7(idx)")
    [void]$rows.AppendLine("Else")
    [void]$rows.AppendLine("	SmartTags(""data_id_$n"") = """"")
    [void]$rows.AppendLine("	SmartTags(""data_时间_$n"") = """"")
    [void]$rows.AppendLine("	SmartTags(""data_进风温度_$n"") = 0.0")
    [void]$rows.AppendLine("	SmartTags(""data_出风温度_$n"") = 0.0")
    [void]$rows.AppendLine("	SmartTags(""data_进风高效_$n"") = 0.0")
    [void]$rows.AppendLine("	SmartTags(""data_布袋压差_$n"") = 0.0")
    [void]$rows.AppendLine("	SmartTags(""data_塔内压力_$n"") = 0.0")
    [void]$rows.AppendLine("	SmartTags(""data_雾化频率_$n"") = 0.0")
    [void]$rows.AppendLine("	SmartTags(""data_引风频率_$n"") = 0.0")
    [void]$rows.AppendLine("End If")
    [void]$rows.AppendLine("")
}

$replacement = $rows.ToString()
$pattern = '(?s)\s*For i\s*=\s*1 To 15\s+idx = Find1 - startLines - i\s+If idx >= 0 Then.*?Next'
if ($code -notmatch $pattern) { throw "Current display loop not found" }
$code = [regex]::Replace($code, $pattern, "`r`n" + $replacement, 1)
$node.InnerText = $code
Save-XmlUtf8 -Xml $xml -Path $target

[pscustomobject]@{
    ImportRoot = $OutputRoot
    Script = $target
}
