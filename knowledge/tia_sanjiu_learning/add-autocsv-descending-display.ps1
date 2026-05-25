param(
    [string]$WorkRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517",
    [string]$SourceImportName = "imports_recent_minutes",
    [string]$OutputName = "imports_recent_minutes_desc"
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
New-Item -ItemType Directory -Force -Path (Join-Path $importRoot "vbscripts") | Out-Null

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

function Replace-Block {
    param(
        [string]$Code,
        [string]$StartText,
        [string]$EndText,
        [string]$Replacement
    )
    $start = $Code.IndexOf($StartText, [System.StringComparison]::Ordinal)
    if ($start -lt 0) { throw "Cannot find block start: $StartText" }
    $end = $Code.IndexOf($EndText, $start, [System.StringComparison]::Ordinal)
    if ($end -lt 0) { throw "Cannot find block end: $EndText" }
    return $Code.Substring(0, $start) + $Replacement + $Code.Substring($end)
}

function Replace-RegexBlock {
    param(
        [string]$Code,
        [string]$Pattern,
        [string]$Replacement
    )
    if ($Code -notmatch $Pattern) { throw "Cannot find regex block: $Pattern" }
    return [regex]::Replace($Code, $Pattern, $Replacement, 1)
}

function Patch-VBScript {
    param([string]$Path, [string]$Kind)
    [xml]$xml = Get-Content -LiteralPath $Path -Raw
    $codeNode = $xml.SelectSingleNode("//*[local-name()='Code']")
    if (-not $codeNode) { throw "Cannot find Code node: $Path" }
    $code = Add-IdxDim -Code $codeNode.InnerText

    if ($Kind -eq "DATA1") {
        $replacement = @'
For i = 1 To 15
	idx = Find1 - startLines - i
	If idx >= 0 Then
		SmartTags("data_id_" & i) = idx + 1
		SmartTags("data_时间_" & i) = data_T(idx)
		SmartTags("data_进风温度_" & i) = data_1(idx)
		SmartTags("data_出风温度_" & i) = data_2(idx)
		SmartTags("data_进风高效_" & i) = data_3(idx)
		SmartTags("data_布袋压差_" & i) = data_4(idx)
		SmartTags("data_塔内压力_" & i) = data_5(idx)
		SmartTags("data_离心雾化_" & i) = data_6(idx)
		SmartTags("data_引风频率_" & i) = data_7(idx)
	Else
		SmartTags("data_id_" & i) = ""
		SmartTags("data_时间_" & i) = ""
		SmartTags("data_进风温度_" & i) = 0.0
		SmartTags("data_出风温度_" & i) = 0.0
		SmartTags("data_进风高效_" & i) = 0.0
		SmartTags("data_布袋压差_" & i) = 0.0
		SmartTags("data_塔内压力_" & i) = 0.0
		SmartTags("data_离心雾化_" & i) = 0.0
		SmartTags("data_引风频率_" & i) = 0.0
	End If
Next

'@
        $code = Replace-RegexBlock -Code $code -Pattern '(?s)For i = 1 To 15\s+If startLines \+ i <= Find1 Then.*?Next\s+' -Replacement $replacement
    }
    elseif ($Kind -eq "Audit") {
        $replacement = @'
For i = 1 To 15
	idx = KeepCount - startLines - i
	If idx >= 0 Then
		SmartTags("Audit_编号" & i) = a0(idx)
		SmartTags("Audit_时间" & i) = a1(idx)
		SmartTags("Audit_用户" & i) = a2(idx)
		SmartTags("Audit_对象" & i) = a3(idx)
		SmartTags("Audit_描述" & i) = a4(idx)
	Else
		SmartTags("Audit_编号" & i) = ""
		SmartTags("Audit_时间" & i) = ""
		SmartTags("Audit_用户" & i) = ""
		SmartTags("Audit_对象" & i) = ""
		SmartTags("Audit_描述" & i) = ""
	End If
Next
'@
        $code = Replace-RegexBlock -Code $code -Pattern '(?s)For i = 1 To 15\s+If \(i \+ startLines\) <= KeepCount Then.*?Next\s+' -Replacement ($replacement + "`r`n")
    }
    elseif ($Kind -eq "Alarm") {
        $replacement = @'
For i = 1 To 15
	idx = KeepCount - startLines - i
	If idx >= 0 Then
		SmartTags("Alarm_编号" & i) = a0(idx)
		SmartTags("Alarm_时间" & i) = a1(idx)
		SmartTags("Alarm_来源" & i) = a2(idx)
		SmartTags("Alarm_对象" & i) = a3(idx)
		SmartTags("Alarm_描述" & i) = a4(idx)
	Else
		SmartTags("Alarm_编号" & i) = ""
		SmartTags("Alarm_时间" & i) = ""
		SmartTags("Alarm_来源" & i) = ""
		SmartTags("Alarm_对象" & i) = ""
		SmartTags("Alarm_描述" & i) = ""
	End If
Next
'@
        $code = Replace-RegexBlock -Code $code -Pattern '(?s)For i = 1 To 15\s+If startLines \+ i <= KeepCount Then.*?Next\s+' -Replacement ($replacement + "`r`n")
    }
    else {
        throw "Unknown kind: $Kind"
    }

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
