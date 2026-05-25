On Error Resume Next

Dim BasePath, DataSrc, AuditSrc, AlarmSrc, AlarmSrcCandidates
Dim DataDir, AuditDir, AlarmDir, MarkerDir
Dim DataMarker, AuditMarker, AlarmMarker
Dim fso, t, q, o, m
Dim nowTime, lastTime, rowTime, startName, endName, queryPath, outPath
Dim SegmentMinutes, needSegment
Dim field, lines, line, parts
Dim i, j, k, rowCount
Dim s0, s1, s2, s3, s4, s5
Dim outText, segText, markerText
Dim alivePath, statusPath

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

Err.Clear
Set fso = CreateObject("Scripting.FileSystemObject")
If Err.Number <> 0 Then
	SmartTags("执行说明") = "AutoCSV失败: PC仿真FSO不可用"
	SmartTags("data_执行说明") = "AutoCSV失败: PC仿真FSO不可用"
	Err.Clear
	Exit Sub
End If

If Not fso.FolderExists(BasePath) Then fso.CreateFolder BasePath
If Not fso.FolderExists(DataDir) Then fso.CreateFolder DataDir
If Not fso.FolderExists(AuditDir) Then fso.CreateFolder AuditDir
If Not fso.FolderExists(AlarmDir) Then fso.CreateFolder AlarmDir
If Not fso.FolderExists(MarkerDir) Then fso.CreateFolder MarkerDir

alivePath = "\Storage Card USB\AutoSegment_alive.txt"
Set t = fso.CreateTextFile(alivePath, True, True)
t.WriteLine "AutoSegment_CSV start " & CStr(nowTime)
t.Close
Set t = Nothing

statusPath = MarkerDir & "\autosegment_status.txt"
Set t = fso.CreateTextFile(statusPath, True, True)
t.WriteLine "AutoSegment_CSV folders ok " & CStr(nowTime)
t.WriteLine "BasePath=" & BasePath
t.WriteLine "DataSrc=" & DataSrc
t.WriteLine "AuditSrc=" & AuditSrc
t.Close
Set t = Nothing

' DATA1
lastTime = DateAdd("n", -SegmentMinutes, nowTime)
If fso.FileExists(DataMarker) Then
	Set m = fso.OpenTextFile(DataMarker, 1, False, -1)
	markerText = Trim(m.ReadAll)
	m.Close
	Set m = Nothing
	If Len(markerText) > 0 Then If IsDate(markerText) Then lastTime = CDate(markerText)
End If
needSegment = (DateDiff("n", lastTime, nowTime) >= SegmentMinutes)
queryPath = DataDir & "\DATA1_Query.csv"
outText = "Tag,Time,Value" & vbCrLf
segText = "Tag,Time,Value" & vbCrLf
If fso.FileExists(DataSrc) Then
	Set t = fso.OpenTextFile(DataSrc, 1, False, -1)
	field = t.ReadAll
	t.Close
	Set t = Nothing
	field = Replace(field, vbCrLf, vbLf)
	field = Replace(field, vbCr, vbLf)
	lines = Split(field, vbLf)
	For i = 0 To UBound(lines)
		line = Replace(lines(i), Chr(34), "")
		parts = Split(line, vbTab)
		If UBound(parts) >= 2 Then
			rowTime = parts(1)
			If IsDate(rowTime) Then
				s0 = Replace(parts(0), """", """""")
				s1 = Replace(parts(1), """", """""")
				s2 = Replace(parts(2), """", """""")
				outText = outText & """" & s0 & """,""" & s1 & """,""" & s2 & """" & vbCrLf
				If needSegment Then
					If DateDiff("s", lastTime, CDate(rowTime)) > 0 And DateDiff("s", CDate(rowTime), nowTime) >= 0 Then
						segText = segText & """" & s0 & """,""" & s1 & """,""" & s2 & """" & vbCrLf
					End If
				End If
			End If
		End If
	Next
End If
Set q = fso.CreateTextFile(queryPath, True, True)
q.Write outText
q.Close
Set q = Nothing
If needSegment Then
	startName = Year(lastTime) & Right("0" & Month(lastTime), 2) & Right("0" & Day(lastTime), 2) & "_" & Right("0" & Hour(lastTime), 2) & Right("0" & Minute(lastTime), 2) & Right("0" & Second(lastTime), 2)
	outPath = DataDir & "\DATA1_" & startName & "_" & endName & ".csv"
	Set o = fso.CreateTextFile(outPath, True, True)
	o.Write segText
	o.Close
	Set o = Nothing
	Set m = fso.CreateTextFile(DataMarker, True, True)
	m.WriteLine CStr(nowTime)
	m.Close
	Set m = Nothing
End If

' AuditTrail
lastTime = DateAdd("n", -SegmentMinutes, nowTime)
If fso.FileExists(AuditMarker) Then
	Set m = fso.OpenTextFile(AuditMarker, 1, False, -1)
	markerText = Trim(m.ReadAll)
	m.Close
	Set m = Nothing
	If Len(markerText) > 0 Then If IsDate(markerText) Then lastTime = CDate(markerText)
End If
needSegment = (DateDiff("n", lastTime, nowTime) >= SegmentMinutes)
queryPath = AuditDir & "\Audit_Query.csv"
outText = "No,Time,User,Object,Description" & vbCrLf
segText = "No,Time,User,Object,Description" & vbCrLf
If fso.FileExists(AuditSrc) Then
	Set t = fso.OpenTextFile(AuditSrc, 1, False, -1)
	field = t.ReadAll
	t.Close
	Set t = Nothing
	field = Replace(field, vbCrLf, vbLf)
	field = Replace(field, vbCr, vbLf)
	lines = Split(field, vbLf)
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
				outText = outText & """" & s0 & """,""" & s1 & """,""" & s3 & """,""" & s4 & """,""" & s5 & """" & vbCrLf
				If needSegment Then
					If DateDiff("s", lastTime, CDate(rowTime)) > 0 And DateDiff("s", CDate(rowTime), nowTime) >= 0 Then
						segText = segText & """" & s0 & """,""" & s1 & """,""" & s3 & """,""" & s4 & """,""" & s5 & """" & vbCrLf
					End If
				End If
			End If
		End If
	Next
End If
Set q = fso.CreateTextFile(queryPath, True, True)
q.Write outText
q.Close
Set q = Nothing
If needSegment Then
	startName = Year(lastTime) & Right("0" & Month(lastTime), 2) & Right("0" & Day(lastTime), 2) & "_" & Right("0" & Hour(lastTime), 2) & Right("0" & Minute(lastTime), 2) & Right("0" & Second(lastTime), 2)
	outPath = AuditDir & "\Audit_" & startName & "_" & endName & ".csv"
	Set o = fso.CreateTextFile(outPath, True, True)
	o.Write segText
	o.Close
	Set o = Nothing
	Set m = fso.CreateTextFile(AuditMarker, True, True)
	m.WriteLine CStr(nowTime)
	m.Close
	Set m = Nothing
End If

' Alarm log
lastTime = DateAdd("n", -SegmentMinutes, nowTime)
If fso.FileExists(AlarmMarker) Then
	Set m = fso.OpenTextFile(AlarmMarker, 1, False, -1)
	markerText = Trim(m.ReadAll)
	m.Close
	Set m = Nothing
	If Len(markerText) > 0 Then If IsDate(markerText) Then lastTime = CDate(markerText)
End If
needSegment = (DateDiff("n", lastTime, nowTime) >= SegmentMinutes)
queryPath = AlarmDir & "\Alarm_Query.csv"
outText = "No,Time,Source,Object,Description" & vbCrLf
segText = "No,Time,Source,Object,Description" & vbCrLf
AlarmSrc = ""
AlarmSrcCandidates = Array("\Storage Card USB\Alarm\Alarm0.txt", "\Storage Card USB\AlarmLog\AlarmLog0.txt", "\Storage Card USB\AlarmLogs\AlarmLog0.txt", "\Storage Card USB\Alarms\Alarm0.txt")
For j = 0 To UBound(AlarmSrcCandidates)
	If fso.FileExists(AlarmSrcCandidates(j)) Then
		AlarmSrc = AlarmSrcCandidates(j)
		Set t = fso.OpenTextFile(AlarmSrc, 1, False, -1)
		field = t.ReadAll
		t.Close
		Set t = Nothing
		field = Replace(field, vbCrLf, vbLf)
		field = Replace(field, vbCr, vbLf)
		lines = Split(field, vbLf)
		rowCount = 0
		For i = 0 To UBound(lines)
			line = Replace(lines(i), Chr(34), "")
			parts = Split(line, vbTab)
			rowTime = ""
			For k = 0 To UBound(parts)
				If k <= 20 Then
					If IsDate(parts(k)) Then
						rowTime = parts(k)
						Exit For
					End If
				End If
			Next
			If Len(rowTime) > 0 Then
				s0 = "" : s1 = "" : s2 = "" : s3 = "" : s4 = ""
				If UBound(parts) >= 1 Then s1 = Replace(parts(1), """", """""")
				If UBound(parts) >= 2 Then s2 = Replace(parts(2), """", """""")
				If UBound(parts) >= 3 Then s3 = Replace(parts(3), """", """""")
				If UBound(parts) >= 14 Then s4 = Replace(parts(14), """", """""")
				If Len(s4) < 1 Then s4 = Replace(line, ",", " ")
				rowCount = rowCount + 1
				outText = outText & """" & CStr(rowCount) & """,""" & rowTime & """,""" & s3 & """,""" & s1 & """,""" & s4 & """" & vbCrLf
				If needSegment Then
					If DateDiff("s", lastTime, CDate(rowTime)) > 0 And DateDiff("s", CDate(rowTime), nowTime) >= 0 Then
						segText = segText & """" & CStr(rowCount) & """,""" & rowTime & """,""" & s3 & """,""" & s1 & """,""" & s4 & """" & vbCrLf
					End If
				End If
			End If
		Next
		Exit For
	End If
Next
Set q = fso.CreateTextFile(queryPath, True, True)
q.Write outText
q.Close
Set q = Nothing
If needSegment Then
	startName = Year(lastTime) & Right("0" & Month(lastTime), 2) & Right("0" & Day(lastTime), 2) & "_" & Right("0" & Hour(lastTime), 2) & Right("0" & Minute(lastTime), 2) & Right("0" & Second(lastTime), 2)
	outPath = AlarmDir & "\Alarm_" & startName & "_" & endName & ".csv"
	Set o = fso.CreateTextFile(outPath, True, True)
	o.Write segText
	o.Close
	Set o = Nothing
	Set m = fso.CreateTextFile(AlarmMarker, True, True)
	m.WriteLine CStr(nowTime)
	m.Close
	Set m = Nothing
End If

SmartTags("执行说明") = "AutoCSV生成完成 " & CStr(nowTime)
Set fso = Nothing
