param(
    [string]$SourcePath = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\verify_data1_reverse_array_stable_readback\exports\vbscripts\vbscript_ReadFile_DATA1.xml",
    [string]$OutputRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports_data1_no_data_clear"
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

$clearBlock = @'
If Find1 <1 Then
	For i = 1 To 15
		SmartTags("data_id_" & i) = ""
		SmartTags("data_时间_" & i) = ""
		SmartTags("data_进风温度_" & i) = 0.0
		SmartTags("data_出风温度_" & i) = 0.0
		SmartTags("data_进风高效_" & i) = 0.0
		SmartTags("data_布袋压差_" & i) = 0.0
		SmartTags("data_塔内压力_" & i) = 0.0
		SmartTags("data_雾化频率_" & i) = 0.0
		SmartTags("data_引风频率_" & i) = 0.0
	Next
	SmartTags("变量记录总页数") = 0
	SmartTags("变量记录当前页数") = 0
	SmartTags("data_执行说明")="当前时间段不存在归档信息"
	SmartTags("VBS_Run")=0
	fs.Close
	Set fs = Nothing
	Exit Sub
End If
'@

$xml = Load-XmlUtf8 -Path $target
$node = $xml.SelectSingleNode("//*[local-name()='Code']")
$code = $node.InnerText
$pattern = '(?s)If Find1 <1 Then\s+SmartTags\("data_执行说明"\)="当前时间段不存在归档信息".*?End If'
if ($code -notmatch $pattern) { throw "No-data branch not found" }
$code = [regex]::Replace($code, $pattern, $clearBlock, 1)
$node.InnerText = $code
Save-XmlUtf8 -Xml $xml -Path $target

[pscustomobject]@{
    ImportRoot = $OutputRoot
    Script = $target
}
