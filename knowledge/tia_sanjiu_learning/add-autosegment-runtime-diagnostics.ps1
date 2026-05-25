$ErrorActionPreference = 'Stop'

$scriptPath = 'D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports\vbscripts\vbscript_AutoSegment_CSV.xml'

[xml]$doc = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8
$codeNode = $doc.SelectSingleNode('//Hmi.RuntimeScripting.VBScript/AttributeList/Code')
$code = $codeNode.InnerText

if ($code -notmatch 'Dim statusFile') {
    $code = $code.Replace(
        'Dim AlarmSrc, AlarmSrcCandidates' + "`r`n" + 'Dim needSegment',
        'Dim AlarmSrc, AlarmSrcCandidates' + "`r`n" + 'Dim needSegment' + "`r`n" + 'Dim statusFile, statusPath, alivePath'
    )
}

$needle = 'endName = Year(nowTime) & Right("0" & Month(nowTime), 2) & Right("0" & Day(nowTime), 2) & "_" & Right("0" & Hour(nowTime), 2) & Right("0" & Minute(nowTime), 2) & Right("0" & Second(nowTime), 2)'
$insert = @'
endName = Year(nowTime) & Right("0" & Month(nowTime), 2) & Right("0" & Day(nowTime), 2) & "_" & Right("0" & Hour(nowTime), 2) & Right("0" & Minute(nowTime), 2) & Right("0" & Second(nowTime), 2)

' Runtime heartbeat. If this file is not created, the scheduled task did not execute this script.
alivePath = "\Storage Card USB\AutoSegment_alive.txt"
Set statusFile = CreateObject("FileCtl.file")
Err.Clear
statusFile.Open alivePath, 2, 1
If Err.Number = 0 Then
	statusFile.LinePrint "AutoSegment_CSV start " & CStr(nowTime)
	statusFile.Close
End If
Err.Clear
Set statusFile = Nothing
'@
if ($code.Contains($needle) -and -not $code.Contains('AutoSegment_alive.txt')) {
    $code = $code.Replace($needle, $insert)
}

$needle2 = @'
Set fso = Nothing

' DATA1: Query file is refreshed on every run. Segment file is created every SegmentMinutes.
'@
$insert2 = @'
Set fso = Nothing

' Runtime status. If this file is missing but AutoSegment_alive.txt exists, folder creation failed.
statusPath = MarkerDir & "\autosegment_status.txt"
Set statusFile = CreateObject("FileCtl.file")
Err.Clear
statusFile.Open statusPath, 2, 1
If Err.Number = 0 Then
	statusFile.LinePrint "AutoSegment_CSV folders ok " & CStr(nowTime)
	statusFile.LinePrint "BasePath=" & BasePath
	statusFile.LinePrint "DataSrc=" & DataSrc
	statusFile.LinePrint "AuditSrc=" & AuditSrc
	statusFile.Close
End If
Err.Clear
Set statusFile = Nothing

' DATA1: Query file is refreshed on every run. Segment file is created every SegmentMinutes.
'@
if ($code.Contains($needle2) -and -not $code.Contains('autosegment_status.txt')) {
    $code = $code.Replace($needle2, $insert2)
}

$codeNode.InnerText = $code

$settings = New-Object System.Xml.XmlWriterSettings
$settings.Indent = $true
$settings.Encoding = New-Object System.Text.UTF8Encoding($false)
$writer = [System.Xml.XmlWriter]::Create($scriptPath, $settings)
try { $doc.Save($writer) } finally { $writer.Close() }

"UPDATED=$scriptPath"
