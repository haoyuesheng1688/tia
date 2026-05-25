param(
    [string]$TemplateXml = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\current_vb_export_20260514\exports\vbscripts\vbscript_ReadFile_DATA1.xml",
    [string]$OutputDir = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_auto_segment_csv_20260514\imports"
)

$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null

$code = @'
On Error Resume Next

Dim BasePath, DataSrc, AuditSrc
Dim DataDir, AuditDir, MarkerDir
Dim DataMarker, AuditMarker
Dim fs, outFile, markFile
Dim field, lines, line, parts
Dim SizeOfFile
Dim i
Dim nowTime, lastTime, rowTime
Dim startName, endName
Dim outPath
Dim rowCount
Dim s0, s1, s2, s3, s4, s5
Dim SegmentMinutes

BasePath = "\Storage Card USB\AutoCSV"
DataSrc = "\Storage Card USB\DATA1\DATA10.txt"
AuditSrc = "\Storage Card USB\AuditTrail\AuditTrail0.txt"
DataDir = BasePath & "\DATA1_CSV"
AuditDir = BasePath & "\Audit_CSV"
MarkerDir = BasePath & "\Marker"
DataMarker = MarkerDir & "\last_data_time.txt"
AuditMarker = MarkerDir & "\last_audit_time.txt"
SegmentMinutes = 2880

nowTime = Now
endName = Year(nowTime) & Right("0" & Month(nowTime), 2) & Right("0" & Day(nowTime), 2) & "_" & Right("0" & Hour(nowTime), 2) & Right("0" & Minute(nowTime), 2) & Right("0" & Second(nowTime), 2)

' Create folders. FileCtl.FileSystem is used for folder operations in TP Comfort Runtime.
Dim fso
Set fso = CreateObject("FileCtl.FileSystem")
fso.MkDir BasePath
fso.MkDir DataDir
fso.MkDir AuditDir
fso.MkDir MarkerDir
Set fso = Nothing

'------------------------
' Segment export for DATA1 archive text file
'------------------------
lastTime = DateAdd("n", -SegmentMinutes, nowTime)

Set fs = CreateObject("FileCtl.file")
Err.Clear
fs.Open DataMarker, 1, 1
If Err.Number = 0 Then
	SizeOfFile = fs.LOF
	If SizeOfFile > 0 Then
		field = CStr(fs.InputB(SizeOfFile))
		If Len(field) > 0 Then
			lastTime = CDate(field)
		End If
	End If
	fs.Close
Else
	Err.Clear
End If
Set fs = Nothing

If DateDiff("n", lastTime, nowTime) >= SegmentMinutes Then
	startName = Year(lastTime) & Right("0" & Month(lastTime), 2) & Right("0" & Day(lastTime), 2) & "_" & Right("0" & Hour(lastTime), 2) & Right("0" & Minute(lastTime), 2) & Right("0" & Second(lastTime), 2)
	outPath = DataDir & "\DATA1_" & startName & "_" & endName & ".csv"
	rowCount = 0

	Set outFile = CreateObject("FileCtl.file")
	outFile.Open outPath, 2, 1
	outFile.LinePrint "Tag,Time,Value"

	Set fs = CreateObject("FileCtl.file")
	Err.Clear
	fs.Open DataSrc, 1, 1
	If Err.Number = 0 Then
		SizeOfFile = fs.LOF
		If SizeOfFile > 0 Then
			field = CStr(fs.InputB(SizeOfFile))
			lines = Split(field, vbCrLf)
			For i = 0 To UBound(lines)
				line = Replace(lines(i), Chr(34), "")
				parts = Split(line, vbTab)
				If UBound(parts) >= 2 Then
					rowTime = parts(1)
					If DateDiff("s", lastTime, rowTime) > 0 And DateDiff("s", rowTime, nowTime) >= 0 Then
						s0 = Replace(parts(0), """", """""")
						s1 = Replace(parts(1), """", """""")
						s2 = Replace(parts(2), """", """""")
						outFile.LinePrint """" & s0 & """,""" & s1 & """,""" & s2 & """"
						rowCount = rowCount + 1
					End If
				End If
			Next
		End If
		fs.Close
	Else
		Err.Clear
	End If
	Set fs = Nothing

	outFile.Close
	Set outFile = Nothing

	Set markFile = CreateObject("FileCtl.file")
	markFile.Open DataMarker, 2, 1
	markFile.LinePrint CStr(nowTime)
	markFile.Close
	Set markFile = Nothing
End If

'------------------------
' Segment export for AuditTrail text file
'------------------------
lastTime = DateAdd("n", -SegmentMinutes, nowTime)

Set fs = CreateObject("FileCtl.file")
Err.Clear
fs.Open AuditMarker, 1, 1
If Err.Number = 0 Then
	SizeOfFile = fs.LOF
	If SizeOfFile > 0 Then
		field = CStr(fs.InputB(SizeOfFile))
		If Len(field) > 0 Then
			lastTime = CDate(field)
		End If
	End If
	fs.Close
Else
	Err.Clear
End If
Set fs = Nothing

If DateDiff("n", lastTime, nowTime) >= SegmentMinutes Then
	startName = Year(lastTime) & Right("0" & Month(lastTime), 2) & Right("0" & Day(lastTime), 2) & "_" & Right("0" & Hour(lastTime), 2) & Right("0" & Minute(lastTime), 2) & Right("0" & Second(lastTime), 2)
	outPath = AuditDir & "\Audit_" & startName & "_" & endName & ".csv"
	rowCount = 0

	Set outFile = CreateObject("FileCtl.file")
	outFile.Open outPath, 2, 1
	outFile.LinePrint "No,Time,User,Object,Description"

	Set fs = CreateObject("FileCtl.file")
	Err.Clear
	fs.Open AuditSrc, 1, 1
	If Err.Number = 0 Then
		SizeOfFile = fs.LOF
		If SizeOfFile > 0 Then
			field = CStr(fs.InputB(SizeOfFile))
			lines = Split(field, vbCrLf)
			For i = 0 To UBound(lines)
				line = Replace(lines(i), Chr(34), "")
				parts = Split(line, vbTab)
				If UBound(parts) >= 5 Then
					rowTime = parts(1)
					If DateDiff("s", lastTime, rowTime) > 0 And DateDiff("s", rowTime, nowTime) >= 0 Then
						s0 = Replace(parts(0), """", """""")
						s1 = Replace(parts(1), """", """""")
						s3 = Replace(parts(3), """", """""")
						s4 = Replace(parts(4), """", """""")
						s5 = Replace(parts(5), """", """""")
						outFile.LinePrint """" & s0 & """,""" & s1 & """,""" & s3 & """,""" & s4 & """,""" & s5 & """"
						rowCount = rowCount + 1
					End If
				End If
			Next
		End If
		fs.Close
	Else
		Err.Clear
	End If
	Set fs = Nothing

	outFile.Close
	Set outFile = Nothing

	Set markFile = CreateObject("FileCtl.file")
	markFile.Open AuditMarker, 2, 1
	markFile.LinePrint CStr(nowTime)
	markFile.Close
	Set markFile = Nothing
End If
'@

[xml]$xml = Get-Content -LiteralPath $TemplateXml -Raw -Encoding UTF8
$xml.SelectSingleNode("//Name").InnerText = "AutoSegment_CSV"
$xml.SelectSingleNode("//Code").InnerText = $code.Trim()

$out = Join-Path $OutputDir "vbscript_AutoSegment_CSV.xml"
$xml.Save($out)
"IMPORT_XML=$out"
