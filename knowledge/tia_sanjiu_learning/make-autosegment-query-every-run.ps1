$ErrorActionPreference = 'Stop'

$root = 'D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517'
$scriptPath = Join-Path $root 'imports\vbscripts\vbscript_AutoSegment_CSV.xml'

$code = @'
On Error Resume Next

Dim BasePath, DataSrc, AuditSrc
Dim DataDir, AuditDir, AlarmDir, MarkerDir
Dim DataMarker, AuditMarker, AlarmMarker
Dim fs, outFile, queryFile, markFile
Dim field, lines, line, parts
Dim SizeOfFile
Dim i, j, k
Dim nowTime, lastTime, rowTime
Dim startName, endName
Dim outPath, queryPath
Dim rowCount
Dim s0, s1, s2, s3, s4, s5, s6, s7, s8, s9
Dim SegmentMinutes
Dim AlarmSrc, AlarmSrcCandidates
Dim needSegment

BasePath = "\Storage Card USB\AutoCSV"
DataSrc = "\Storage Card USB\DATA1\DATA10.txt"
AuditSrc = "\Storage Card USB\AuditTrail\AuditTrail0.txt"
DataDir = BasePath & "\DATA1_CSV"
AuditDir = BasePath & "\Audit_CSV"
AlarmDir = BasePath & "\Alarm_CSV"
MarkerDir = BasePath & "\Marker"
DataMarker = MarkerDir & "\last_data_time.txt"
AuditMarker = MarkerDir & "\last_audit_time.txt"
AlarmMarker = MarkerDir & "\last_alarm_time.txt"
SegmentMinutes = 3

nowTime = Now
endName = Year(nowTime) & Right("0" & Month(nowTime), 2) & Right("0" & Day(nowTime), 2) & "_" & Right("0" & Hour(nowTime), 2) & Right("0" & Minute(nowTime), 2) & Right("0" & Second(nowTime), 2)

Dim fso
Set fso = CreateObject("FileCtl.FileSystem")
Err.Clear
fso.MkDir BasePath
Err.Clear
fso.MkDir DataDir
Err.Clear
fso.MkDir AuditDir
Err.Clear
fso.MkDir AlarmDir
Err.Clear
fso.MkDir MarkerDir
Err.Clear
Set fso = Nothing

' DATA1: Query file is refreshed on every run. Segment file is created every SegmentMinutes.
lastTime = DateAdd("n", -SegmentMinutes, nowTime)
Set fs = CreateObject("FileCtl.file")
Err.Clear
fs.Open DataMarker, 1, 1
If Err.Number = 0 Then
	SizeOfFile = fs.LOF
	If SizeOfFile > 0 Then
		field = CStr(fs.InputB(SizeOfFile))
		If Len(field) > 0 Then lastTime = CDate(field)
	End If
	fs.Close
Else
	Err.Clear
End If
Set fs = Nothing
needSegment = (DateDiff("n", lastTime, nowTime) >= SegmentMinutes)

queryPath = DataDir & "\DATA1_Query.csv"
Set queryFile = CreateObject("FileCtl.file")
queryFile.Open queryPath, 2, 1
queryFile.LinePrint "Tag,Time,Value"
If needSegment Then
	startName = Year(lastTime) & Right("0" & Month(lastTime), 2) & Right("0" & Day(lastTime), 2) & "_" & Right("0" & Hour(lastTime), 2) & Right("0" & Minute(lastTime), 2) & Right("0" & Second(lastTime), 2)
	outPath = DataDir & "\DATA1_" & startName & "_" & endName & ".csv"
	Set outFile = CreateObject("FileCtl.file")
	outFile.Open outPath, 2, 1
	outFile.LinePrint "Tag,Time,Value"
End If
rowCount = 0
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
				If IsDate(rowTime) Then
					s0 = Replace(parts(0), """", """""")
					s1 = Replace(parts(1), """", """""")
					s2 = Replace(parts(2), """", """""")
					queryFile.LinePrint """" & s0 & """,""" & s1 & """,""" & s2 & """"
					If needSegment Then
						If DateDiff("s", lastTime, CDate(rowTime)) > 0 And DateDiff("s", CDate(rowTime), nowTime) >= 0 Then
							outFile.LinePrint """" & s0 & """,""" & s1 & """,""" & s2 & """"
						End If
					End If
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
queryFile.Close
Set queryFile = Nothing
If needSegment Then
	outFile.Close
	Set outFile = Nothing
	Set markFile = CreateObject("FileCtl.file")
	markFile.Open DataMarker, 2, 1
	markFile.LinePrint CStr(nowTime)
	markFile.Close
	Set markFile = Nothing
End If

' AuditTrail: Query file is refreshed on every run. Segment file is created every SegmentMinutes.
lastTime = DateAdd("n", -SegmentMinutes, nowTime)
Set fs = CreateObject("FileCtl.file")
Err.Clear
fs.Open AuditMarker, 1, 1
If Err.Number = 0 Then
	SizeOfFile = fs.LOF
	If SizeOfFile > 0 Then
		field = CStr(fs.InputB(SizeOfFile))
		If Len(field) > 0 Then lastTime = CDate(field)
	End If
	fs.Close
Else
	Err.Clear
End If
Set fs = Nothing
needSegment = (DateDiff("n", lastTime, nowTime) >= SegmentMinutes)

queryPath = AuditDir & "\Audit_Query.csv"
Set queryFile = CreateObject("FileCtl.file")
queryFile.Open queryPath, 2, 1
queryFile.LinePrint "No,Time,User,Object,Description"
If needSegment Then
	startName = Year(lastTime) & Right("0" & Month(lastTime), 2) & Right("0" & Day(lastTime), 2) & "_" & Right("0" & Hour(lastTime), 2) & Right("0" & Minute(lastTime), 2) & Right("0" & Second(lastTime), 2)
	outPath = AuditDir & "\Audit_" & startName & "_" & endName & ".csv"
	Set outFile = CreateObject("FileCtl.file")
	outFile.Open outPath, 2, 1
	outFile.LinePrint "No,Time,User,Object,Description"
End If
rowCount = 0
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
				If IsDate(rowTime) Then
					s0 = Replace(parts(0), """", """""")
					s1 = Replace(parts(1), """", """""")
					s3 = Replace(parts(3), """", """""")
					s4 = Replace(parts(4), """", """""")
					s5 = Replace(parts(5), """", """""")
					queryFile.LinePrint """" & s0 & """,""" & s1 & """,""" & s3 & """,""" & s4 & """,""" & s5 & """"
					If needSegment Then
						If DateDiff("s", lastTime, CDate(rowTime)) > 0 And DateDiff("s", CDate(rowTime), nowTime) >= 0 Then
							outFile.LinePrint """" & s0 & """,""" & s1 & """,""" & s3 & """,""" & s4 & """,""" & s5 & """"
						End If
					End If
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
queryFile.Close
Set queryFile = Nothing
If needSegment Then
	outFile.Close
	Set outFile = Nothing
	Set markFile = CreateObject("FileCtl.file")
	markFile.Open AuditMarker, 2, 1
	markFile.LinePrint CStr(nowTime)
	markFile.Close
	Set markFile = Nothing
End If

' Alarm log: Query file is refreshed on every run. Segment file is created every SegmentMinutes.
lastTime = DateAdd("n", -SegmentMinutes, nowTime)
Set fs = CreateObject("FileCtl.file")
Err.Clear
fs.Open AlarmMarker, 1, 1
If Err.Number = 0 Then
	SizeOfFile = fs.LOF
	If SizeOfFile > 0 Then
		field = CStr(fs.InputB(SizeOfFile))
		If Len(field) > 0 Then lastTime = CDate(field)
	End If
	fs.Close
Else
	Err.Clear
End If
Set fs = Nothing
needSegment = (DateDiff("n", lastTime, nowTime) >= SegmentMinutes)

queryPath = AlarmDir & "\Alarm_Query.csv"
Set queryFile = CreateObject("FileCtl.file")
queryFile.Open queryPath, 2, 1
queryFile.LinePrint "No,Time,Source,Object,Description"
If needSegment Then
	startName = Year(lastTime) & Right("0" & Month(lastTime), 2) & Right("0" & Day(lastTime), 2) & "_" & Right("0" & Hour(lastTime), 2) & Right("0" & Minute(lastTime), 2) & Right("0" & Second(lastTime), 2)
	outPath = AlarmDir & "\Alarm_" & startName & "_" & endName & ".csv"
	Set outFile = CreateObject("FileCtl.file")
	outFile.Open outPath, 2, 1
	outFile.LinePrint "No,Time,Source,Object,Description"
End If
rowCount = 0
AlarmSrc = ""
AlarmSrcCandidates = Array("\Storage Card USB\Alarm\Alarm0.txt", "\Storage Card USB\AlarmLog\AlarmLog0.txt", "\Storage Card USB\AlarmLogs\AlarmLog0.txt", "\Storage Card USB\Alarms\Alarm0.txt")
For j = 0 To UBound(AlarmSrcCandidates)
	Set fs = CreateObject("FileCtl.file")
	Err.Clear
	fs.Open AlarmSrcCandidates(j), 1, 1
	If Err.Number = 0 Then
		AlarmSrc = AlarmSrcCandidates(j)
		SizeOfFile = fs.LOF
		If SizeOfFile > 0 Then
			field = CStr(fs.InputB(SizeOfFile))
			lines = Split(field, vbCrLf)
			For i = 0 To UBound(lines)
				line = Replace(lines(i), Chr(34), "")
				parts = Split(line, vbTab)
				rowTime = ""
				For k = 0 To UBound(parts)
					If k <= 13 Then
						If IsDate(parts(k)) Then
							rowTime = parts(k)
							Exit For
						End If
					End If
				Next
				If Len(rowTime) > 0 Then
					s0 = "" : s1 = "" : s2 = "" : s3 = "" : s4 = ""
					s5 = "" : s6 = "" : s7 = "" : s8 = "" : s9 = ""
					If UBound(parts) >= 0 Then s0 = Replace(parts(0), """", """""")
					If UBound(parts) >= 1 Then s1 = Replace(parts(1), """", """""")
					If UBound(parts) >= 2 Then s2 = Replace(parts(2), """", """""")
					If UBound(parts) >= 3 Then s3 = Replace(parts(3), """", """""")
					If UBound(parts) >= 4 Then s4 = Replace(parts(4), """", """""")
					If UBound(parts) >= 5 Then s5 = Replace(parts(5), """", """""")
					If UBound(parts) >= 6 Then s6 = Replace(parts(6), """", """""")
					If UBound(parts) >= 7 Then s7 = Replace(parts(7), """", """""")
					If UBound(parts) >= 8 Then s8 = Replace(parts(8), """", """""")
					If UBound(parts) >= 9 Then s9 = Replace(parts(9), """", """""")
					queryFile.LinePrint """" & CStr(rowCount + 1) & """,""" & rowTime & """,""" & AlarmSrc & """,""" & s0 & """,""" & s1 & " " & s2 & " " & s3 & " " & s4 & " " & s5 & " " & s6 & " " & s7 & " " & s8 & " " & s9 & """"
					If needSegment Then
						If DateDiff("s", lastTime, CDate(rowTime)) > 0 And DateDiff("s", CDate(rowTime), nowTime) >= 0 Then
							outFile.LinePrint """" & AlarmSrc & """,""" & rowTime & """,""" & s0 & """,""" & s1 & """,""" & s2 & """,""" & s3 & """,""" & s4 & """,""" & s5 & """,""" & s6 & """,""" & s7 & """,""" & s8 & """,""" & s9 & """"
						End If
					End If
					rowCount = rowCount + 1
				End If
			Next
		End If
		fs.Close
		Set fs = Nothing
		Exit For
	Else
		Err.Clear
		Set fs = Nothing
	End If
Next
queryFile.Close
Set queryFile = Nothing
If needSegment Then
	outFile.Close
	Set outFile = Nothing
	Set markFile = CreateObject("FileCtl.file")
	markFile.Open AlarmMarker, 2, 1
	markFile.LinePrint CStr(nowTime)
	markFile.Close
	Set markFile = Nothing
End If
'@

[xml]$doc = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8
$doc.SelectSingleNode('//Hmi.RuntimeScripting.VBScript/AttributeList/Code').InnerText = $code

$settings = New-Object System.Xml.XmlWriterSettings
$settings.Indent = $true
$settings.Encoding = New-Object System.Text.UTF8Encoding($false)
$writer = [System.Xml.XmlWriter]::Create($scriptPath, $settings)
try { $doc.Save($writer) } finally { $writer.Close() }

"UPDATED=$scriptPath"
