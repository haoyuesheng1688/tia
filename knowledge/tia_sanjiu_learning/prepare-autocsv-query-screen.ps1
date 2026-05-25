param(
    [string]$OutputRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517",
    [string]$AutoSegmentTemplate = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_alarm_csv_20260517\post_export\exports\vbscripts\vbscript_AutoSegment_CSV.xml",
    [string]$ReadFileTemplate = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_alarm_csv_20260517\post_export\exports\vbscripts\vbscript_ReadFile_DATA1.xml",
    [string]$ScreenTemplate = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\pre_export3\exports\screens\screen_C1_数据记录.xml"
)

$ErrorActionPreference = "Stop"
$importDir = Join-Path $OutputRoot "imports"
$scriptDir = Join-Path $importDir "vbscripts"
$screenDir = Join-Path $importDir "screens"
New-Item -ItemType Directory -Force -Path $scriptDir, $screenDir | Out-Null

function Save-VbScriptXml {
    param([string]$TemplatePath, [string]$Name, [string]$Code, [string]$OutPath)
    [xml]$xml = Get-Content -LiteralPath $TemplatePath -Raw -Encoding UTF8
    $xml.SelectSingleNode("//Name").InnerText = $Name
    $xml.SelectSingleNode("//Code").InnerText = $Code.Trim()
    $xml.Save($OutPath)
}

$autoCode = ([xml](Get-Content -LiteralPath $AutoSegmentTemplate -Raw -Encoding UTF8)).SelectSingleNode("//Code").InnerText
if ($autoCode -notmatch "DATA1_Query\.csv") {
    $autoCode = $autoCode -replace "Dim fs, outFile, markFile", "Dim fs, outFile, queryFile, markFile"
    $autoCode = $autoCode -replace "Dim outPath", "Dim outPath, queryPath"
    $autoCode = $autoCode.Replace('outPath = DataDir & "\DATA1_" & startName & "_" & endName & ".csv"', 'outPath = DataDir & "\DATA1_" & startName & "_" & endName & ".csv"' + "`r`n`t" + 'queryPath = DataDir & "\DATA1_Query.csv"')
    $autoCode = [regex]::Replace($autoCode, "outFile\.Open outPath, 2, 1\r?\n\toutFile\.LinePrint ""Tag,Time,Value""", "outFile.Open outPath, 2, 1`r`n`toutFile.LinePrint ""Tag,Time,Value""`r`n`tSet queryFile = CreateObject(""FileCtl.file"")`r`n`tqueryFile.Open queryPath, 2, 1`r`n`tqueryFile.LinePrint ""Tag,Time,Value""", 1)
    $oldDataLine = 'outFile.LinePrint """" & s0 & """,""" & s1 & """,""" & s2 & """"'
    $newDataLine = $oldDataLine + "`r`n`t`t`t`t`t`t" + 'queryFile.LinePrint """" & s0 & """,""" & s1 & """,""" & s2 & """"'
    $autoCode = $autoCode.Replace($oldDataLine, $newDataLine)
    $autoCode = [regex]::Replace($autoCode, "outFile\.Close\r?\n\tSet outFile = Nothing", "outFile.Close`r`n`tSet outFile = Nothing`r`n`tqueryFile.Close`r`n`tSet queryFile = Nothing", 1)
}
Save-VbScriptXml -TemplatePath $AutoSegmentTemplate -Name "AutoSegment_CSV" -Code $autoCode -OutPath (Join-Path $scriptDir "vbscript_AutoSegment_CSV.xml")

$queryCode = @'
Dim Path
Dim fs
Dim i, field2
Dim field
Dim SizeOfFile
Dim Lines, sumPag, CurtPag, startLines
Dim stime, etime, dt, sDiffMin, SdiffMax
Dim Find1
Dim data_ID(99999)
Dim data_T(99999)
Dim data_1(99999)
Dim data_2(99999)
Dim data_3(99999)
Dim data_4(99999)
Dim data_5(99999)
Dim data_6(99999)
Dim data_7(99999)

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

Path = "\Storage Card USB\AutoCSV\DATA1_CSV\DATA1_Query.csv"
SmartTags("data_执行说明") = "读取AutoCSV查询文件"

Set fs = CreateObject("FileCtl.file")
Err.Clear
fs.Open Path, 1, 1
If Err.Number <> 0 Then
	SmartTags("data_执行说明") = "未找到AutoCSV查询文件"
	SmartTags("VBS_Run") = 0
	Set fs = Nothing
	Exit Sub
End If

SizeOfFile = fs.LOF
If SizeOfFile <= 0 Then
	SmartTags("data_执行说明") = "AutoCSV查询文件为空"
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

Find1 = 0
For i = 1 To Lines
	If Len(field(i)) > 3 Then
		field2 = Split(Replace(field(i), Chr(34), ""), ",")
		If UBound(field2) >= 2 Then
			dt = field2(1)
			If SmartTags("启用时间段搜索") Then
				sDiffMin = DateDiff("s", stime, dt)
				SdiffMax = DateDiff("s", dt, etime)
			Else
				sDiffMin = 1
				SdiffMax = 1
			End If
			If (sDiffMin > 0) And (SdiffMax > 0) Then
				If field2(0) = "PV_JF进风温度" Then
					Find1 = Find1 + 1
					data_ID(Find1 - 1) = Find1
					data_T(Find1 - 1) = field2(1)
					data_1(Find1 - 1) = field2(2)
				End If
				If Find1 > 0 Then
					If field2(0) = "PV_CF出风温度" Then data_2(Find1 - 1) = field2(2)
					If field2(0) = "PV_JF进风高效" Then data_3(Find1 - 1) = field2(2)
					If field2(0) = "PV_BD布袋压差" Then data_4(Find1 - 1) = field2(2)
					If field2(0) = "PV_ZT主塔压力" Then data_5(Find1 - 1) = field2(2)
					If field2(0) = "PV_LX离心雾化" Then data_6(Find1 - 1) = field2(2)
					If field2(0) = "PV_YF引风频率反馈" Then data_7(Find1 - 1) = field2(2)
				End If
			End If
		End If
	End If
	If Find1 > 99999 Then Exit For
Next

If Find1 < 1 Then
	SmartTags("data_执行说明") = "当前时间段无AutoCSV数据"
	SmartTags("VBS_Run") = 0
	Exit Sub
End If

sumPag = Find1 \ 15
If (sumPag * 15) < Find1 Then sumPag = sumPag + 1
SmartTags("变量记录总页数") = sumPag
CurtPag = SmartTags("变量记录当前页数")
If (CurtPag < 1) Or (CurtPag > sumPag) Then
	CurtPag = 1
	SmartTags("变量记录当前页数") = CurtPag
End If
startLines = (CurtPag - 1) * 15

For i = 1 To 15
	If startLines + i <= Find1 Then
		SmartTags("data_id_" & i) = startLines + i
		SmartTags("data_时间_" & i) = data_T(startLines + i - 1)
		SmartTags("data_进风温度_" & i) = data_1(startLines + i - 1)
		SmartTags("data_出风温度_" & i) = data_2(startLines + i - 1)
		SmartTags("data_进风高效_" & i) = data_3(startLines + i - 1)
		SmartTags("data_布袋压差_" & i) = data_4(startLines + i - 1)
		SmartTags("data_塔内压力_" & i) = data_5(startLines + i - 1)
		SmartTags("data_雾化频率_" & i) = data_6(startLines + i - 1)
		SmartTags("data_引风频率_" & i) = data_7(startLines + i - 1)
	Else
		SmartTags("data_id_" & i) = startLines + i
		SmartTags("data_时间_" & i) = ""
		SmartTags("data_进风温度_" & i) = 0.0
		SmartTags("data_出风温度_" & i) = 0.0
		SmartTags("data_进风高效_" & i) = 0.0
		SmartTags("data_布袋压差_" & i) = 0.0
		SmartTags("data_塔内压力_" & i) = 0.0
		SmartTags("data_雾化频率_" & i) = 0.0
		SmartTags("data_引风频率_" & i) = 0.0
	End If
Next

SmartTags("data_执行说明") = "AutoCSV数据加载完成"
SmartTags("VBS_Run") = 0
'@
Save-VbScriptXml -TemplatePath $ReadFileTemplate -Name "ReadFile_AutoCSV_DATA1" -Code $queryCode -OutPath (Join-Path $scriptDir "vbscript_ReadFile_AutoCSV_DATA1.xml")

[xml]$screen = Get-Content -LiteralPath $ScreenTemplate -Raw -Encoding UTF8
$screen.SelectSingleNode("//Hmi.Screen.Screen/AttributeList/Name").InnerText = "C7_AutoCSV查询"
$screen.SelectSingleNode("//Hmi.Screen.Screen/AttributeList/Number").InnerText = "17"
$screenText = $screen.OuterXml
$screenText = $screenText -replace "C1_数据记录", "C7_AutoCSV查询"
$screenText = $screenText -replace "数据记录", "AutoCSV查询"
$screenText = $screenText -replace "ReadFile_DATA1", "ReadFile_AutoCSV_DATA1"
$screenText = $screenText -replace "读取归档数据", "读取AutoCSV"
$screenOut = Join-Path $screenDir "screen_C7_AutoCSV查询.xml"
$screenText | Set-Content -LiteralPath $screenOut -Encoding UTF8

"SCRIPT_IMPORT_DIR=$scriptDir"
"SCREEN_IMPORT_DIR=$screenDir"
"SCREEN_XML=$screenOut"


