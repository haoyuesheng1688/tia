param(
    [string]$SourcePath = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\verify_data_alarm_buttons_desc_readback\exports\vbscripts\vbscript_ReadFile_AutoCSV_DATA1.xml",
    [string]$OutputRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports_data1_fallback_standard"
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
$outPath = Join-Path $vbDir "vbscript_ReadFile_AutoCSV_DATA1.xml"
Copy-Item -LiteralPath $SourcePath -Destination $outPath -Force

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

$code = @'
On Error Resume Next
Dim Path
Dim fs
Dim i, field2
Dim idx
Dim field
Dim SizeOfFile
Dim Lines, sumPag, CurtPag, startLines
Dim stime, etime, dt, sDiffMin, SdiffMax
Dim QueryMinutes
Dim Find1
Dim UseAutoCSV
Dim ParseMode
Dim tagName, timeValue, valueText
Dim data_ID(99999)
Dim data_T(99999)
Dim data_1(99999)
Dim data_2(99999)
Dim data_3(99999)
Dim data_4(99999)
Dim data_5(99999)
Dim data_6(99999)
Dim data_7(99999)

SmartTags("VBS_Run") = 1

QueryMinutes = SmartTags("AutoCSV_查询分钟数")
If QueryMinutes < 1 Then QueryMinutes = 30
SmartTags("AutoCSV_查询分钟数") = QueryMinutes
etime = Now
stime = DateAdd("n", -QueryMinutes, etime)
SmartTags("结束时间") = etime
SmartTags("开始时间") = stime
SmartTags("启用时间段搜索") = True

UseAutoCSV = True
ParseMode = 1
Path = "\Storage Card USB\AutoCSV\DATA1_CSV\DATA1_Query.csv"
SmartTags("data_执行说明") = "读取AutoCSV查询文件"

Set fs = CreateObject("FileCtl.file")
Err.Clear
fs.Open Path, 1, 1
If Err.Number <> 0 Then
	UseAutoCSV = False
	Err.Clear
Else
	SizeOfFile = fs.LOF
	If SizeOfFile > 0 Then
		field = CStr(fs.InputB(SizeOfFile))
	Else
		UseAutoCSV = False
	End If
	fs.Close
	Set fs = Nothing
End If

If UseAutoCSV = False Then
	ParseMode = 2
	Path = "\Storage Card USB\DATA1\DATA10.txt"
	SmartTags("data_执行说明") = "回退读取原始归档"
	Set fs = CreateObject("FileCtl.file")
	Err.Clear
	fs.Open Path, 1, 1
	If Err.Number <> 0 Then
		SmartTags("data_执行说明") = "AutoCSV和原始归档都打不开"
		SmartTags("VBS_Run") = 0
		Set fs = Nothing
		Exit Sub
	End If
	SizeOfFile = fs.LOF
	If SizeOfFile <= 0 Then
		SmartTags("data_执行说明") = "原始归档文件为空"
		SmartTags("VBS_Run") = 0
		fs.Close
		Set fs = Nothing
		Exit Sub
	End If
	field = CStr(fs.InputB(SizeOfFile))
	fs.Close
	Set fs = Nothing
End If

field = Split(field, vbCrLf)
Lines = UBound(field, 1)
Find1 = 0

For i = 0 To Lines
	If Len(field(i)) > 3 Then
		If ParseMode = 1 Then
			field2 = Split(Replace(field(i), Chr(34), ""), ",")
			If UBound(field2) >= 2 Then
				tagName = field2(0)
				timeValue = field2(1)
				valueText = field2(2)
			Else
				tagName = ""
			End If
		Else
			field2 = Split(Replace(field(i), Chr(34), ""), vbTab)
			If UBound(field2) >= 2 Then
				tagName = field2(0)
				timeValue = field2(1)
				valueText = field2(2)
			Else
				tagName = ""
			End If
		End If

		If Len(tagName) > 0 Then
			Err.Clear
			dt = CDate(timeValue)
			If Err.Number <> 0 Then
				sDiffMin = 0
				SdiffMax = -1
				Err.Clear
			Else
				sDiffMin = DateDiff("s", stime, dt)
				SdiffMax = DateDiff("s", dt, etime)
			End If
			If (sDiffMin >= 0) And (SdiffMax >= 0) Then
				If tagName = "PV_JF进风温度" Then
					Find1 = Find1 + 1
					data_ID(Find1 - 1) = Find1
					data_T(Find1 - 1) = timeValue
					data_1(Find1 - 1) = valueText
				End If
				If Find1 > 0 Then
					If tagName = "PV_CF出风温度" Then data_2(Find1 - 1) = valueText
					If tagName = "PV_JF进风高效" Then data_3(Find1 - 1) = valueText
					If tagName = "PV_BD布袋压差" Then data_4(Find1 - 1) = valueText
					If tagName = "PV_ZT主塔压力" Then data_5(Find1 - 1) = valueText
					If tagName = "PV_LX离心雾化" Then data_6(Find1 - 1) = valueText
					If tagName = "PV_YF引风频率反馈" Then data_7(Find1 - 1) = valueText
				End If
			End If
		End If
	End If
	If Find1 > 99999 Then Exit For
Next

If Find1 < 1 Then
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
	SmartTags("data_执行说明") = "当前时间段无数据"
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
	idx = Find1 - startLines - i
	If idx >= 0 Then
		SmartTags("data_id_" & i) = idx + 1
		SmartTags("data_时间_" & i) = data_T(idx)
		SmartTags("data_进风温度_" & i) = data_1(idx)
		SmartTags("data_出风温度_" & i) = data_2(idx)
		SmartTags("data_进风高效_" & i) = data_3(idx)
		SmartTags("data_布袋压差_" & i) = data_4(idx)
		SmartTags("data_塔内压力_" & i) = data_5(idx)
		SmartTags("data_雾化频率_" & i) = data_6(idx)
		SmartTags("data_引风频率_" & i) = data_7(idx)
	Else
		SmartTags("data_id_" & i) = ""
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

If UseAutoCSV Then
	SmartTags("data_执行说明") = "AutoCSV数据加载完成"
Else
	SmartTags("data_执行说明") = "原始归档筛选完成"
End If
SmartTags("VBS_Run") = 0
'@

$xml = Load-XmlUtf8 -Path $outPath
$node = $xml.SelectSingleNode("//*[local-name()='Code']")
if (-not $node) { throw "Cannot find Code node" }
$node.InnerText = $code
Save-XmlUtf8 -Xml $xml -Path $outPath

[pscustomobject]@{
    ImportRoot = $OutputRoot
    DataScript = $outPath
}
