param(
    [string]$WorkRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517",
    [string]$OutputName = "imports_data1_reverse_array_stable"
)

$ErrorActionPreference = "Stop"

$workspaceRoot = "D:\skills\codex\Tia"
$resolvedWorkRoot = (Resolve-Path -LiteralPath $WorkRoot).Path
if (-not $resolvedWorkRoot.StartsWith($workspaceRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "Refusing to write outside workspace: $resolvedWorkRoot"
}

$importRoot = Join-Path $resolvedWorkRoot $OutputName
if (Test-Path -LiteralPath $importRoot) {
    $resolvedImportRoot = (Resolve-Path -LiteralPath $importRoot).Path
    if (-not $resolvedImportRoot.StartsWith($resolvedWorkRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Refusing to clear unexpected path: $resolvedImportRoot"
    }
    Remove-Item -LiteralPath $importRoot -Recurse -Force
}

$vbDir = Join-Path $importRoot "vbscripts"
New-Item -ItemType Directory -Force -Path $vbDir, (Join-Path $importRoot "screens"), (Join-Path $importRoot "tag_tables") | Out-Null

$sourceRead = Join-Path $resolvedWorkRoot "verify_before_data_alarm_standard\exports\vbscripts\vbscript_ReadFile_DATA1.xml"
$sourceWrapper = Join-Path $resolvedWorkRoot "verify_data1_wrapper_original_desc_readback\exports\vbscripts\vbscript_ReadFile_AutoCSV_DATA1.xml"
if (-not (Test-Path -LiteralPath $sourceRead)) { throw "Missing original ReadFile_DATA1 source" }
if (-not (Test-Path -LiteralPath $sourceWrapper)) { throw "Missing wrapper source" }

$readTarget = Join-Path $vbDir "vbscript_ReadFile_DATA1.xml"
$wrapperTarget = Join-Path $vbDir "vbscript_ReadFile_AutoCSV_DATA1.xml"
Copy-Item -LiteralPath $sourceRead -Destination $readTarget -Force
Copy-Item -LiteralPath $sourceWrapper -Destination $wrapperTarget -Force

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

$xml = Load-XmlUtf8 -Path $readTarget
$node = $xml.SelectSingleNode("//*[local-name()='Code']")
$code = $node.InnerText
$code = Add-DimOnce -Code $code -DimName "idx" -AfterPattern '(?m)^(\s*Dim\s+i,\s*j,field2\s*(?:\r?\n))'
$code = Add-DimOnce -Code $code -DimName "tmp" -AfterPattern '(?m)^(\s*Dim\s+idx\s*(?:\r?\n))'

$reverseBlock = @'

' 倒序排列：最新数据放在数组前面，保留原来的表格显示循环，避免 TP1200 动态刷新异常
For i = 0 To (Find1 \ 2) - 1
	idx = Find1 - 1 - i
	tmp = data_ID(i)
	data_ID(i) = data_ID(idx)
	data_ID(idx) = tmp
	tmp = data_T(i)
	data_T(i) = data_T(idx)
	data_T(idx) = tmp
	tmp = data_1(i)
	data_1(i) = data_1(idx)
	data_1(idx) = tmp
	tmp = data_2(i)
	data_2(i) = data_2(idx)
	data_2(idx) = tmp
	tmp = data_3(i)
	data_3(i) = data_3(idx)
	data_3(idx) = tmp
	tmp = data_4(i)
	data_4(i) = data_4(idx)
	data_4(idx) = tmp
	tmp = data_5(i)
	data_5(i) = data_5(idx)
	data_5(idx) = tmp
	tmp = data_6(i)
	data_6(i) = data_6(idx)
	data_6(idx) = tmp
	tmp = data_7(i)
	data_7(i) = data_7(idx)
	data_7(idx) = tmp
Next

'@

if ($code -notlike "*当前时间段不存在归档信息*") { throw "Cannot find no-data marker in ReadFile_DATA1" }
if ($code -notlike "*倒序排列：最新数据放在数组前面*") {
    $pattern = '(?s)If Find1 <1 Then\s+SmartTags\("data_执行说明"\)="当前时间段不存在归档信息".*?End If\s+'
    if ($code -notmatch $pattern) { throw "Cannot find full no-data block in ReadFile_DATA1" }
    $code = [regex]::Replace($code, $pattern, '$0' + $reverseBlock, 1)
}

$node.InnerText = $code
Save-XmlUtf8 -Xml $xml -Path $readTarget

[pscustomobject]@{
    ImportRoot = $importRoot
    ReadFileData1 = $readTarget
    Wrapper = $wrapperTarget
}
