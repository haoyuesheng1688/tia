'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

On Error Resume Next

Dim st, et
Dim DTP1, DTP2
Dim i, j
Dim conn, comm, record, sql
Dim rsCount
Dim strList()
Dim CsvName, pathname, fullFileName
Dim fs, file
Dim alarmText
Dim exportOK
Dim errText

exportOK = False
errText = ""

SmartTags("Alarm_Back_Status") = "RUN"
SmartTags("Alarm_Back_Error") = ""
SmartTags("Alarm_Back_LastCount") = 0

st = SmartTags("last_back_date_2").Value
et = Now

If DateDiff("d", st, et) < SmartTags("back_days") Then
	SmartTags("Alarm_Back_Status") = "WAIT"
	Exit Sub
End If

'获取查询时间段
DTP1 = st
DTP2 = et

st = DateAdd("h", -8, DTP1)
st = Year(st) & "-" & Right("0" & Month(st), 2) & "-" & Right("0" & Day(st), 2) & " " & Right("0" & Hour(st), 2) & ":" & Right("0" & Minute(st), 2) & ":" & Right("0" & Second(st), 2)

et = DateAdd("h", -8, DTP2)
et = Year(et) & "-" & Right("0" & Month(et), 2) & "-" & Right("0" & Day(et), 2) & " " & Right("0" & Hour(et), 2) & ":" & Right("0" & Minute(et), 2) & ":" & Right("0" & Second(et), 2)

Err.Clear
Set conn = CreateObject("ADODB.Connection")
conn.CursorLocation = 3
conn.Open "Provider=WINCCOLEDBProvider.1;catalog=" & SmartTags("@DatasourceNameRT") & ";Data Source=.\WinCC"

If Err.Number <> 0 Then
	errText = Err.Description
	SmartTags("Alarm_Back_Status") = "ERROR"
	SmartTags("Alarm_Back_Error") = "Open DB failed: " & errText
	Exit Sub
End If

Set comm = CreateObject("ADODB.Command")
Set record = CreateObject("ADODB.RecordSet")
Set comm.ActiveConnection = conn

sql = "ALARMVIEWEX:SELECT * FROM ALGVIEWEXCHS WHERE DateTime> '" & st & "' AND DateTime < '" & et & "'"
comm.CommandText = sql

Err.Clear
Set record = comm.Execute

If Err.Number <> 0 Then
	errText = Err.Description
	SmartTags("Alarm_Back_Status") = "ERROR"
	SmartTags("Alarm_Back_Error") = "Query failed: " & errText
Else
	rsCount = record.RecordCount
	SmartTags("Alarm_Back_LastCount") = rsCount

	If rsCount > 0 Then
		ReDim strList(rsCount - 1)

		record.MoveFirst

		For i = 0 To rsCount - 1
			If IsNull(record.Fields("Text1").Value) Then
				alarmText = ""
			Else
				alarmText = CStr(record.Fields("Text1").Value)
			End If

			alarmText = Replace(alarmText, """", """""")
			alarmText = Replace(alarmText, vbCr, " ")
			alarmText = Replace(alarmText, vbLf, " ")

			strList(i) = i + 1 & "," & DateAdd("h", 8, record.Fields("DateTime").Value) & "," & """" & alarmText & """"

			record.MoveNext
		Next
	End If

	CsvName = Year(DTP1) & Right("0" & Month(DTP1), 2) & Right("0" & Day(DTP1), 2) & Right("0" & Hour(DTP1), 2) & Right("0" & Minute(DTP1), 2) & Right("0" & Second(DTP1), 2)
	CsvName = CsvName & "_" & Year(DTP2) & Right("0" & Month(DTP2), 2) & Right("0" & Day(DTP2), 2) & Right("0" & Hour(DTP2), 2) & Right("0" & Minute(DTP2), 2) & Right("0" & Second(DTP2), 2)
	CsvName = CsvName & ".csv"

	Set fs = CreateObject("Scripting.FileSystemObject")

	pathname = "D:\自动导出数据"
	If Not fs.FolderExists(pathname) Then
		fs.CreateFolder(pathname)
	End If

	pathname = "D:\自动导出数据\报警数据"
	If Not fs.FolderExists(pathname) Then
		fs.CreateFolder(pathname)
	End If

	fullFileName = pathname & "\" & CsvName

	Err.Clear
	Set file = fs.CreateTextFile(fullFileName, True, True)

	If Err.Number <> 0 Then
		errText = Err.Description
		SmartTags("Alarm_Back_Status") = "ERROR"
		SmartTags("Alarm_Back_Error") = "Create CSV failed: " & errText
	Else
		file.WriteLine "编号,时间,报警信息"

		If rsCount > 0 Then
			For i = 0 To UBound(strList)
				file.WriteLine strList(i)
			Next
			SmartTags("Alarm_Back_Status") = "OK"
		Else
			SmartTags("Alarm_Back_Status") = "NO_DATA"
		End If

		file.Close
		SmartTags("Alarm_Back_LastFile") = fullFileName
		exportOK = True
	End If
End If

If Not file Is Nothing Then
	Set file = Nothing
End If

If Not fs Is Nothing Then
	Set fs = Nothing
End If

If Not record Is Nothing Then
	If record.State = 1 Then record.Close
	Set record = Nothing
End If

Set comm = Nothing

If Not conn Is Nothing Then
	If conn.State = 1 Then conn.Close
	Set conn = Nothing
End If

'只有 CSV 文件成功生成后，才推进报警备份时间
If exportOK Then
	SmartTags("last_back_date_2") = DTP2
End If

If Err.Number <> 0 Then
	SmartTags("Alarm_Back_Status") = "ERROR"
	SmartTags("Alarm_Back_Error") = Err.Description
End If