param(
    [string]$SourceDir = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\current_vb_export_20260514\exports\vbscripts",
    [string]$OutputDir = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\current_vb_upgrade_20260514\imports"
)

$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null

$auditCode = @'
Dim Path
Dim fs, f
Dim i, j, field2, ss
Dim field
Dim MaxLines
Dim HiField(10,8)
Dim Lines, sumPag, CurtPag, startLines, endLines
Dim SizeOfFile

For i = 1 To 15
	SmartTags("Audit_编号" & i) = ""
	SmartTags("Audit_时间" & i) = ""
	SmartTags("Audit_用户" & i) = ""
	SmartTags("Audit_对象" & i) = ""
	SmartTags("Audit_描述" & i) = ""
Next

'指定日志文件所在目录\Storage Card USB\
Path = "\Storage Card USB\AuditTrail\AuditTrail0.txt"
'读取日志文件
SmartTags("执行说明") = "读取日志文件中"
Set fs = CreateObject("FileCtl.file")
SmartTags("执行说明") = "已创建对象"
fs.Open Path, 1, 1
SizeOfFile = fs.LOF

SmartTags("执行说明") = "已打开文件"
MaxLines = 0
field = CStr(fs.InputB(SizeOfFile))
field = Split(field, vbCrLf)

'获取日志文件数量
SmartTags("执行说明") = "日志文件读取完成"
Lines = UBound(field, 1) - 2

'获取总页数
If Lines < 1 Then
	SmartTags("执行说明") = "不存在日志信息"
	SmartTags("日志总页数") = 0
	fs.Close
	Set fs = Nothing
	Exit Sub
End If

sumPag = Lines \ 15
If (sumPag * 15) < Lines Then
	sumPag = sumPag + 1
End If
SmartTags("日志总页数") = sumPag

'显示日志数据
CurtPag = SmartTags("日志当前页数")
If (CurtPag > sumPag) Or (CurtPag < 1) Then
	CurtPag = 1
	SmartTags("日志当前页数") = 1
End If

startLines = (CurtPag - 1) * 15
SmartTags("执行说明") = "日志显示" & startLines & field(0)

For i = 1 To 15
	If (i + startLines) <= Lines Then
		field2 = Split(field(i + startLines), vbTab)
		If UBound(field2) >= 5 Then
			SmartTags("Audit_编号" & i) = field2(0)
			SmartTags("Audit_时间" & i) = field2(1)
			SmartTags("Audit_用户" & i) = field2(3)
			SmartTags("Audit_对象" & i) = field2(4)
			SmartTags("Audit_描述" & i) = field2(5)
		Else
			SmartTags("Audit_描述" & i) = "日志行格式异常"
		End If
	End If
Next

SmartTags("执行说明") = "日志加载完成"
fs.Close
Set fs = Nothing
'@

$dataCode = @'
Dim Path
Dim fs, f
Dim i, j, field2
Dim field
Dim MaxLines
Dim data_ID(99999)
Dim data_T(99999)
Dim data_1(99999)
Dim data_2(99999)
Dim data_3(99999)
Dim data_4(99999)
Dim data_5(99999)
Dim data_6(99999)
Dim data_7(99999)
Dim data_8(99999)
Dim data_9(99999)
Dim data_10(99999)
Dim data_11(99999)
Dim SizeOfFile
Dim Lines, sumPag, CurtPag, startLines, endLines
Dim stime, etime, dt, sDiffMin, SdiffMax

If SmartTags("VBS_Run") = 1 Then
	SmartTags("data_执行说明") = "脚本正在运行"
	Exit Sub
Else
	SmartTags("VBS_Run") = 1
End If

For i = 1 To 15
	SmartTags("data_id_" & i) = startLines + i
	SmartTags("data_时间_" & i) = ""
	SmartTags("data_进风温度_" & i) = 0.0
	SmartTags("data_出风温度_" & i) = 0.0
	SmartTags("data_高效压差_" & i) = 0.0
	SmartTags("data_布袋压差_" & i) = 0.0
	SmartTags("data_塔内压力_" & i) = 0.0
	SmartTags("data_雾化频率_" & i) = 0.0
	SmartTags("data_引风频率_" & i) = 0.0
Next

If SmartTags("开始时间") < SmartTags("结束时间") Then
	stime = SmartTags("开始时间")
	etime = SmartTags("结束时间")
Else
	etime = SmartTags("开始时间")
	stime = SmartTags("结束时间")
End If

'指定日志文件所在目录
Path = "\Storage Card USB\DATA1\DATA10.txt"
'读取日志文件
SmartTags("data_执行说明") = "读取日志文件中"
Set fs = CreateObject("FileCtl.file")
SmartTags("data_执行说明") = "FileCtr完成"

'获取日志文件数量
MaxLines = 0

fs.Open Path, 1, 1
SizeOfFile = fs.LOF
field = CStr(fs.InputB(SizeOfFile))

SmartTags("data_执行说明") = "归档文件读取完成"
field = Split(field, vbCrLf)
Lines = UBound(field, 1) - 3

'判断是否有归档数据
If Lines < 1 Then
	SmartTags("data_执行说明") = "不存在归档信息"
	SmartTags("变量记录总页数") = 0
	SmartTags("VBS_Run") = 0
	fs.Close
	Set fs = Nothing
	Exit Sub
End If

'收集
Dim Find1
For i = 0 To Lines
	field2 = Replace(field(i + 1), Chr(34), "")
	field2 = Split(field2, vbTab)

	If UBound(field2) >= 2 Then
		Dim adrr
		adrr = InStr(field2(2), ".")

		If adrr > 0 Then
			field2(2) = Left(field2(2), adrr + 1)
		Else
			field2(2) = field2(2) & ".0"
		End If

		If field2(0) = "PV_JF进风温度" Then
			If SmartTags("启用时间段搜索") Then
				dt = field2(1)
				SmartTags("data_执行说明") = "时间" & dt
				sDiffMin = DateDiff("s", stime, dt)
				SdiffMax = DateDiff("s", dt, etime)
			Else
				sDiffMin = 1
				SdiffMax = 1
			End If
			If (sDiffMin >= 0) And (SdiffMax >= 0) Then
				Find1 = Find1 + 1
				data_ID(Find1 - 1) = Find1
				data_T(Find1 - 1) = field2(1)
				data_1(Find1 - 1) = field2(2)
			End If
		End If

		If Find1 > 99999 Then
			Exit For
		End If

		If Find1 > 0 Then
			If field2(0) = "PV_CF出风温度" Then
				data_2(Find1 - 1) = field2(2)
			End If

			If field2(0) = "PV_GX高效压差" Then
				data_3(Find1 - 1) = field2(2)
			End If

			If field2(0) = "PV_BD布袋压差" Then
				data_4(Find1 - 1) = field2(2)
			End If

			If field2(0) = "PV_ZT主塔压力" Then
				data_5(Find1 - 1) = field2(2)
			End If

			If field2(0) = "PV_LX离心雾化" Then
				data_6(Find1 - 1) = field2(2)
			End If

			If field2(0) = "PV_YF引风反馈" Then
				data_7(Find1 - 1) = field2(2)
			End If
		End If
	End If
Next

'显示日志数据
If Find1 < 1 Then
	SmartTags("data_执行说明") = "当前时间段不存在归档信息"
	SmartTags("变量记录总页数") = 0
	SmartTags("VBS_Run") = 0
	fs.Close
	Set fs = Nothing
	Exit Sub
End If

sumPag = Find1 \ 15
If (sumPag * 15) < Find1 Then
	sumPag = sumPag + 1
End If
SmartTags("变量记录总页数") = sumPag

CurtPag = SmartTags("变量记录当前页数")
If (CurtPag < 1) Or (CurtPag > sumPag) Then
	CurtPag = 1
	SmartTags("变量记录当前页数") = CurtPag
End If

startLines = (CurtPag - 1) * 15
SmartTags("data_执行说明") = "显示数据" & Find1 & "-" & startLines

For i = 1 To 15
	If startLines + i <= Find1 Then
		SmartTags("data_id_" & i) = startLines + i
		SmartTags("data_时间_" & i) = data_T(startLines + i - 1)
		SmartTags("data_进风温度_" & i) = data_1(startLines + i - 1)
		SmartTags("data_出风温度_" & i) = data_2(startLines + i - 1)
		SmartTags("data_高效压差_" & i) = data_3(startLines + i - 1)
		SmartTags("data_布袋压差_" & i) = data_4(startLines + i - 1)
		SmartTags("data_塔内压力_" & i) = data_5(startLines + i - 1)
		SmartTags("data_雾化频率_" & i) = data_6(startLines + i - 1)
		SmartTags("data_引风频率_" & i) = data_7(startLines + i - 1)
	End If
Next

SmartTags("data_执行说明") = "归档数据加载完成"
SmartTags("VBS_Run") = 0
fs.Close
Set fs = Nothing
'@

function Set-VbCode {
    param(
        [string]$SourceFile,
        [string]$OutputFile,
        [string]$Code
    )

    [xml]$xml = Get-Content -LiteralPath $SourceFile -Raw -Encoding UTF8
    $node = $xml.SelectSingleNode("//Code")
    if (-not $node) { throw "Code node not found: $SourceFile" }
    $node.InnerText = $Code.Trim()
    $xml.Save($OutputFile)
}

Set-VbCode `
    -SourceFile (Join-Path $SourceDir "vbscript_ReadFile_Audit.xml") `
    -OutputFile (Join-Path $OutputDir "vbscript_ReadFile_Audit.xml") `
    -Code $auditCode

Set-VbCode `
    -SourceFile (Join-Path $SourceDir "vbscript_ReadFile_DATA1.xml") `
    -OutputFile (Join-Path $OutputDir "vbscript_ReadFile_DATA1.xml") `
    -Code $dataCode

"IMPORT_DIR=$OutputDir"
