param(
    [string]$OutputRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517",
    [string]$AutoSegmentXml = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\verify\vbscript_AutoSegment_CSV_after_import.xml",
    [string]$ReadTemplate = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_alarm_csv_20260517\post_export\exports\vbscripts\vbscript_ReadFile_Audit.xml",
    [string]$ScreenTemplate = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\pre_export3\exports\screens\screen_C2_操作日志.xml"
)

$ErrorActionPreference = "Stop"
$scriptDir = Join-Path $OutputRoot "imports\vbscripts"
$screenDir = Join-Path $OutputRoot "imports\screens"
New-Item -ItemType Directory -Force -Path $scriptDir, $screenDir | Out-Null

function Save-VbScriptXml {
    param([string]$TemplatePath, [string]$Name, [string]$Code, [string]$OutPath)
    [xml]$xml = Get-Content -LiteralPath $TemplatePath -Raw -Encoding UTF8
    $xml.SelectSingleNode("//Name").InnerText = $Name
    $xml.SelectSingleNode("//Code").InnerText = $Code.Trim()
    $xml.Save($OutPath)
}

[xml]$auto = Get-Content -LiteralPath $AutoSegmentXml -Raw -Encoding UTF8
$code = $auto.SelectSingleNode("//Code").InnerText

if ($code -notmatch "Audit_Query\.csv") {
    $code = $code.Replace('outPath = AuditDir & "\Audit_" & startName & "_" & endName & ".csv"', 'outPath = AuditDir & "\Audit_" & startName & "_" & endName & ".csv"' + "`r`n`t" + 'queryPath = AuditDir & "\Audit_Query.csv"')
    $code = $code.Replace('outFile.LinePrint "No,Time,User,Object,Description"', 'outFile.LinePrint "No,Time,User,Object,Description"' + "`r`n`t" + 'Set queryFile = CreateObject("FileCtl.file")' + "`r`n`t" + 'queryFile.Open queryPath, 2, 1' + "`r`n`t" + 'queryFile.LinePrint "No,Time,User,Object,Description"')
    $old = 'outFile.LinePrint """" & s0 & """,""" & s1 & """,""" & s3 & """,""" & s4 & """,""" & s5 & """"'
    $new = $old + "`r`n`t`t`t`t`t`t" + 'queryFile.LinePrint """" & s0 & """,""" & s1 & """,""" & s3 & """,""" & s4 & """,""" & s5 & """"'
    $code = $code.Replace($old, $new)
}

if ($code -notmatch "Alarm_Query\.csv") {
    $code = $code.Replace('outPath = AlarmDir & "\Alarm_" & startName & "_" & endName & ".csv"', 'outPath = AlarmDir & "\Alarm_" & startName & "_" & endName & ".csv"' + "`r`n`t" + 'queryPath = AlarmDir & "\Alarm_Query.csv"')
    $code = $code.Replace('outFile.LinePrint "Source,Time,Col0,Col1,Col2,Col3,Col4,Col5,Col6,Col7,Col8,Col9"', 'outFile.LinePrint "No,Time,Source,Object,Description"' + "`r`n`t" + 'Set queryFile = CreateObject("FileCtl.file")' + "`r`n`t" + 'queryFile.Open queryPath, 2, 1' + "`r`n`t" + 'queryFile.LinePrint "No,Time,Source,Object,Description"')
    $old = 'outFile.LinePrint """" & AlarmSrc & """,""" & rowTime & """,""" & s0 & """,""" & s1 & """,""" & s2 & """,""" & s3 & """,""" & s4 & """,""" & s5 & """,""" & s6 & """,""" & s7 & """,""" & s8 & """,""" & s9 & """"'
    $new = $old + "`r`n`t`t`t`t`t`t`t" + 'queryFile.LinePrint """" & CStr(rowCount + 1) & """,""" & rowTime & """,""" & AlarmSrc & """,""" & s0 & """,""" & s1 & " " & s2 & " " & s3 & " " & s4 & " " & s5 & " " & s6 & " " & s7 & " " & s8 & " " & s9 & """"'
    $code = $code.Replace($old, $new)
}

$auto.SelectSingleNode("//Code").InnerText = $code
$auto.Save((Join-Path $scriptDir "vbscript_AutoSegment_CSV.xml"))

$readerTemplate = @'
Dim Path
Dim fs
Dim i, field2
Dim field
Dim SizeOfFile
Dim Lines, sumPag, CurtPag, startLines
Dim rowTime, stime, etime, sDiffMin, sDiffMax
Dim KeepCount
Dim a0(99999), a1(99999), a2(99999), a3(99999), a4(99999)

If SmartTags("VBS_Run") = 1 Then
	Exit Sub
Else
	SmartTags("VBS_Run") = 1
End If

If SmartTags("开始时间") < SmartTags("结束时间") Then
	stime = SmartTags("开始时间")
	etime = SmartTags("结束时间")
Else
	etime = SmartTags("开始时间")
	stime = SmartTags("结束时间")
End If

Path = "__PATH__"
SmartTags("执行说明") = "读取__TITLE__查询文件"
Set fs = CreateObject("FileCtl.file")
Err.Clear
fs.Open Path, 1, 1
If Err.Number <> 0 Then
	SmartTags("执行说明") = "未找到__TITLE__查询文件"
	SmartTags("VBS_Run") = 0
	Set fs = Nothing
	Exit Sub
End If

SizeOfFile = fs.LOF
If SizeOfFile <= 0 Then
	SmartTags("执行说明") = "__TITLE__查询文件为空"
	SmartTags("VBS_Run") = 0
	fs.Close
	Set fs = Nothing
	Exit Sub
End If

field = CStr(fs.InputB(SizeOfFile))
fs.Close
Set fs = Nothing
field = Split(field, vbCrLf)
Lines = UBound(field, 1)
KeepCount = 0

For i = 1 To Lines
	If Len(field(i)) > 3 Then
		field2 = Split(Replace(field(i), Chr(34), ""), ",")
		If UBound(field2) >= 4 Then
			rowTime = field2(1)
			If SmartTags("启用时间段搜索") Then
				sDiffMin = DateDiff("s", stime, rowTime)
				sDiffMax = DateDiff("s", rowTime, etime)
			Else
				sDiffMin = 1
				sDiffMax = 1
			End If
			If (sDiffMin > 0) And (sDiffMax > 0) Then
				KeepCount = KeepCount + 1
				a0(KeepCount - 1) = field2(0)
				a1(KeepCount - 1) = field2(1)
				a2(KeepCount - 1) = field2(2)
				a3(KeepCount - 1) = field2(3)
				a4(KeepCount - 1) = field2(4)
			End If
		End If
	End If
	If KeepCount > 99999 Then Exit For
Next

If KeepCount < 1 Then
	SmartTags("执行说明") = "当前时间段无__TITLE__"
	SmartTags("VBS_Run") = 0
	Exit Sub
End If

sumPag = KeepCount \ 15
If (sumPag * 15) < KeepCount Then sumPag = sumPag + 1
SmartTags("日志总页数") = sumPag
CurtPag = SmartTags("日志当前页数")
If (CurtPag < 1) Or (CurtPag > sumPag) Then
	CurtPag = 1
	SmartTags("日志当前页数") = 1
End If
startLines = (CurtPag - 1) * 15

For i = 1 To 15
	If startLines + i <= KeepCount Then
		SmartTags("Audit_编号" & i) = a0(startLines + i - 1)
		SmartTags("Audit_时间" & i) = a1(startLines + i - 1)
		SmartTags("Audit_用户" & i) = a2(startLines + i - 1)
		SmartTags("Audit_对象" & i) = a3(startLines + i - 1)
		SmartTags("Audit_描述" & i) = a4(startLines + i - 1)
	Else
		SmartTags("Audit_编号" & i) = ""
		SmartTags("Audit_时间" & i) = ""
		SmartTags("Audit_用户" & i) = ""
		SmartTags("Audit_对象" & i) = ""
		SmartTags("Audit_描述" & i) = ""
	End If
Next
SmartTags("执行说明") = "__TITLE__加载完成"
SmartTags("VBS_Run") = 0
'@

$auditCode = $readerTemplate.Replace("__PATH__", "\Storage Card USB\AutoCSV\Audit_CSV\Audit_Query.csv").Replace("__TITLE__", "操作日志")
$alarmCode = $readerTemplate.Replace("__PATH__", "\Storage Card USB\AutoCSV\Alarm_CSV\Alarm_Query.csv").Replace("__TITLE__", "报警记录")
Save-VbScriptXml -TemplatePath $ReadTemplate -Name "ReadFile_AutoCSV_Audit" -Code $auditCode -OutPath (Join-Path $scriptDir "vbscript_ReadFile_AutoCSV_Audit.xml")
Save-VbScriptXml -TemplatePath $ReadTemplate -Name "ReadFile_AutoCSV_Alarm" -Code $alarmCode -OutPath (Join-Path $scriptDir "vbscript_ReadFile_AutoCSV_Alarm.xml")

$screenText = Get-Content -LiteralPath $ScreenTemplate -Raw -Encoding UTF8
$auditScreen = $screenText -replace "C2_操作日志", "C8_AutoCSV操作日志" -replace "<Number>17</Number>", "<Number>58</Number>" -replace "ReadFile_Audit", "ReadFile_AutoCSV_Audit" -replace "读取日志", "读取AutoCSV" -replace "操作日志", "AutoCSV操作日志"
$auditScreen | Set-Content -LiteralPath (Join-Path $screenDir "screen_C8_AutoCSV操作日志.xml") -Encoding UTF8

$alarmScreen = $screenText -replace "C2_操作日志", "C9_AutoCSV报警记录" -replace "<Number>17</Number>", "<Number>59</Number>" -replace "ReadFile_Audit", "ReadFile_AutoCSV_Alarm" -replace "读取日志", "读取AutoCSV" -replace "操作日志", "AutoCSV报警记录"
$alarmScreen | Set-Content -LiteralPath (Join-Path $screenDir "screen_C9_AutoCSV报警记录.xml") -Encoding UTF8

"PREPARED=AutoSegment_CSV Audit/Alarm query files"
"PREPARED=ReadFile_AutoCSV_Audit"
"PREPARED=ReadFile_AutoCSV_Alarm"
"PREPARED=C8_AutoCSV操作日志"
"PREPARED=C9_AutoCSV报警记录"

