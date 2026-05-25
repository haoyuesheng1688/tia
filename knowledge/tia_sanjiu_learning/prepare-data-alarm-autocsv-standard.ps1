param(
    [string]$SourceRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\verify_before_data_alarm_standard\exports\vbscripts",
    [string]$OutputRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports_data_alarm_standard"
)

$ErrorActionPreference = "Stop"

$workspaceRoot = "D:\skills\codex\Tia"
$resolvedOutputParent = Split-Path -Parent $OutputRoot
if (-not (Resolve-Path -LiteralPath $resolvedOutputParent).Path.StartsWith($workspaceRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "Refusing to write outside workspace: $OutputRoot"
}

if (Test-Path -LiteralPath $OutputRoot) {
    $resolved = (Resolve-Path -LiteralPath $OutputRoot).Path
    if (-not $resolved.StartsWith($workspaceRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Refusing to clear unexpected path: $resolved"
    }
    Remove-Item -LiteralPath $OutputRoot -Recurse -Force
}

$vbDir = Join-Path $OutputRoot "vbscripts"
New-Item -ItemType Directory -Force -Path $vbDir, (Join-Path $OutputRoot "screens"), (Join-Path $OutputRoot "tag_tables") | Out-Null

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

function Ensure-DataStandard {
    param([string]$Path)
    $xml = Load-XmlUtf8 -Path $Path
    $code = $xml.SelectSingleNode("//*[local-name()='Code']").InnerText
    foreach ($required in 'AutoCSV_查询分钟数','DateAdd("n", -QueryMinutes, etime)','idx = Find1 - startLines - i') {
        if ($code -notlike "*$required*") { throw "DATA1 script is missing required standard: $required" }
    }
    Save-XmlUtf8 -Xml $xml -Path $Path
}

function Patch-AlarmStandard {
    param([string]$Path)
    $xml = Load-XmlUtf8 -Path $Path
    $node = $xml.SelectSingleNode("//*[local-name()='Code']")
    $code = $node.InnerText

    foreach ($required in 'AutoCSV_查询分钟数','DateAdd("n", -QueryMinutes, etime)','idx = KeepCount - startLines - i') {
        if ($code -notlike "*$required*") { throw "Alarm script is missing required standard: $required" }
    }

    $new = @'
			rowTime = field2(1)
			If IsDate(rowTime) Then
				sDiffMin = DateDiff("s", stime, CDate(rowTime))
				sDiffMax = DateDiff("s", CDate(rowTime), etime)
			Else
				sDiffMin = 0
				sDiffMax = 0
			End If
			If (sDiffMin >= 0) And (sDiffMax >= 0) Then
'@
    $pattern = '(?s)\s*rowTime = field2\(1\)\s+sDiffMin = 1\s+sDiffMax = 1\s+If \(sDiffMin > 0\) And \(sDiffMax > 0\) Then'
    if ($code -notmatch $pattern) {
        if ($code -like "*DateDiff(`"s`", stime, CDate(rowTime))*") {
            Save-XmlUtf8 -Xml $xml -Path $Path
            return
        }
        throw "Cannot find Alarm time filter block"
    }
    $code = [regex]::Replace($code, $pattern, "`r`n$new", 1)
    if ($code -notlike "*DateDiff(`"s`", stime, CDate(rowTime))*") { throw "Alarm time filter block was not replaced" }
    $node.InnerText = $code
    Save-XmlUtf8 -Xml $xml -Path $Path
}

$dataPath = Join-Path $vbDir "vbscript_ReadFile_AutoCSV_DATA1.xml"
$alarmPath = Join-Path $vbDir "vbscript_ReadFile_AutoCSV_Alarm.xml"
Copy-Item -LiteralPath (Join-Path $SourceRoot "vbscript_ReadFile_AutoCSV_DATA1.xml") -Destination $dataPath -Force
Copy-Item -LiteralPath (Join-Path $SourceRoot "vbscript_ReadFile_AutoCSV_Alarm.xml") -Destination $alarmPath -Force

Ensure-DataStandard -Path $dataPath
Patch-AlarmStandard -Path $alarmPath

[pscustomobject]@{
    ImportRoot = $OutputRoot
    DataScript = $dataPath
    AlarmScript = $alarmPath
}
