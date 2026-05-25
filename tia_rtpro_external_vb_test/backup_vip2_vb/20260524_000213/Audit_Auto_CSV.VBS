'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

On Error Resume Next

Dim conn
Dim comm
Dim record

Dim ST, ET
Dim i
Dim pathname
Dim fs, file
Dim DTP1, DTP2
Dim CsvName, fullFileName
Dim src
Dim v0, v1, v2, v3, v4
Dim exportOK

exportOK = False

DTP1 = SmartTags("last_back_date_1")
DTP2 = Now

If DateDiff("d", DTP1, DTP2) < SmartTags("back_days") Then
	Exit Sub
End If

ST = Year(DTP1) & "-" & Right("0" & Month(DTP1), 2) & "-" & Right("0" & Day(DTP1), 2) & " " & Right("0" & Hour(DTP1), 2) & ":" & Right("0" & Minute(DTP1), 2) & ":" & Right("0" & Second(DTP1), 2)
ET = Year(DTP2) & "-" & Right("0" & Month(DTP2), 2) & "-" & Right("0" & Day(DTP2), 2) & " " & Right("0" & Hour(DTP2), 2) & ":" & Right("0" & Minute(DTP2), 2) & ":" & Right("0" & Second(DTP2), 2)

CsvName = Year(DTP1) & Right("0" & Month(DTP1), 2) & Right("0" & Day(DTP1), 2) & Right("0" & Hour(DTP1), 2) & Right("0" & Minute(DTP1), 2) & Right("0" & Second(DTP1), 2)
CsvName = CsvName & "_" & Year(DTP2) & Right("0" & Month(DTP2), 2) & Right("0" & Day(DTP2), 2) & Right("0" & Hour(DTP2), 2) & Right("0" & Minute(DTP2), 2) & Right("0" & Second(DTP2), 2)
CsvName = CsvName & ".csv"

Err.Clear
Set conn = CreateObject("ADODB.Connection")
Set comm = CreateObject("ADODB.Command")
Set record = CreateObject("ADODB.RecordSet")

conn.CursorLocation = 3
conn.Open "Driver={SQL Server};Server=.\WINCC" & ";Database=Audit;"

If Err.Number <> 0 Then
	MsgBox "自动操作日志数据库连接失败：" & Err.Description
	Exit Sub
End If

Set comm.ActiveConnection = conn
comm.CommandText = "select * from tb1 WHERE DT between '" & ST & "' and '" & ET & "'"

Err.Clear
Set record = comm.Execute

If Err.Number <> 0 Then
	MsgBox "自动操作日志查询失败：" & Err.Description
Else
	Set fs = CreateObject("Scripting.FileSystemObject")

	pathname = "D:\自动导出数据"
	If Not fs.FolderExists(pathname) Then
		fs.CreateFolder(pathname)
	End If

	pathname = "D:\自动导出数据\操作日志"
	If Not fs.FolderExists(pathname) Then
		fs.CreateFolder(pathname)
	End If

	fullFileName = pathname & "\" & CsvName

	Err.Clear
	Set file = fs.CreateTextFile(fullFileName, True, True)

	If Err.Number <> 0 Then
		MsgBox "自动操作日志 CSV 创建失败：" & Err.Description
	Else
		file.WriteLine "编号,时间,用户,操作对象,描述"

		If record.RecordCount > 0 Then
			record.MoveFirst

			For i = 0 To record.RecordCount - 1
				If IsNull(record.Fields(0).Value) Then v0 = "" Else v0 = CStr(record.Fields(0).Value)
				If IsNull(record.Fields(1).Value) Then v1 = "" Else v1 = CStr(record.Fields(1).Value)
				If IsNull(record.Fields(2).Value) Then v2 = "" Else v2 = CStr(record.Fields(2).Value)
				If IsNull(record.Fields(3).Value) Then v3 = "" Else v3 = CStr(record.Fields(3).Value)
				If IsNull(record.Fields(4).Value) Then v4 = "" Else v4 = CStr(record.Fields(4).Value)

				v0 = Replace(v0, """", """""")
				v1 = Replace(v1, """", """""")
				v2 = Replace(v2, """", """""")
				v3 = Replace(v3, """", """""")
				v4 = Replace(v4, """", """""")

				v0 = Replace(Replace(v0, vbCr, " "), vbLf, " ")
				v1 = Replace(Replace(v1, vbCr, " "), vbLf, " ")
				v2 = Replace(Replace(v2, vbCr, " "), vbLf, " ")
				v3 = Replace(Replace(v3, vbCr, " "), vbLf, " ")
				v4 = Replace(Replace(v4, vbCr, " "), vbLf, " ")

				src = """" & v0 & """,""" & v1 & """,""" & v2 & """,""" & v3 & """,""" & v4 & """"
				file.WriteLine src

				record.MoveNext
			Next
		End If

		file.Close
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

'只有导出成功后，才推进自动操作日志备份时间
If exportOK Then
	SmartTags("last_back_date_1") = DTP2
End If

If Err.Number <> 0 Then
	MsgBox Err.Description
End If