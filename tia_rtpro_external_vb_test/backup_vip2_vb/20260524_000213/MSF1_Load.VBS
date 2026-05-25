'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

On Error Resume Next

Dim MSF
Dim conn
Dim comm
Dim record

Dim objDTP1, objDTP2, objDTP1_1, objDTP2_1
Dim dtStartDate, dtEndDate, dtStartTime, dtEndTime
Dim ST, ET
Dim i
Dim v0, v1, v2, v3, v4

Set MSF = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("MSF1")
Set objDTP1 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1")
Set objDTP2 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2")
Set objDTP1_1 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1_1")
Set objDTP2_1 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2_1")

dtStartDate = objDTP1.Value
dtStartTime = objDTP1_1.Value
dtEndDate = objDTP2.Value
dtEndTime = objDTP2_1.Value

ST = Year(dtStartDate) & "-" & Right("0" & Month(dtStartDate), 2) & "-" & Right("0" & Day(dtStartDate), 2) & " " & Right("0" & Hour(dtStartTime), 2) & ":" & Right("0" & Minute(dtStartTime), 2) & ":" & Right("0" & Second(dtStartTime), 2)
ET = Year(dtEndDate) & "-" & Right("0" & Month(dtEndDate), 2) & "-" & Right("0" & Day(dtEndDate), 2) & " " & Right("0" & Hour(dtEndTime), 2) & ":" & Right("0" & Minute(dtEndTime), 2) & ":" & Right("0" & Second(dtEndTime), 2)

With MSF
	.Cols = 5
	.Rows = 1
	.RowHeight(0) = 400
	.ColWidth(0) = 1000
	.ColWidth(1) = 2000
	.ColWidth(2) = 2000
	.ColWidth(3) = 2000
	.ColWidth(4) = 10500
	.TextMatrix(0, 0) = "编号"
	.TextMatrix(0, 1) = "时间"
	.TextMatrix(0, 2) = "用户"
	.TextMatrix(0, 3) = "操作对象"
	.TextMatrix(0, 4) = "描述"
End With

Err.Clear
Set conn = CreateObject("ADODB.Connection")
Set comm = CreateObject("ADODB.Command")
Set record = CreateObject("ADODB.RecordSet")

conn.CursorLocation = 3
conn.Open "Driver={SQL Server};Server=.\WINCC" & ";Database=Audit;"

If Err.Number <> 0 Then
	MSF.Rows = 2
	MSF.RowHeight(1) = 400
	MSF.TextMatrix(1, 0) = ""
	MSF.TextMatrix(1, 1) = ""
	MSF.TextMatrix(1, 2) = ""
	MSF.TextMatrix(1, 3) = ""
	MSF.TextMatrix(1, 4) = "数据库连接失败：" & Err.Description
	Err.Clear
	Exit Sub
End If

Set comm.ActiveConnection = conn
comm.CommandText = "select * from tb1 WHERE DT between '" & ST & "' and '" & ET & "' ORDER BY DT"

Err.Clear
Set record = comm.Execute

If Err.Number <> 0 Then
	MSF.Rows = 2
	MSF.RowHeight(1) = 400
	MSF.TextMatrix(1, 4) = "查询失败：" & Err.Description
	Err.Clear
Else
	If record.RecordCount > 0 Then
		MSF.Rows = record.RecordCount + 1
		record.MoveFirst

		For i = 0 To record.RecordCount - 1
			If IsNull(record.Fields(0).Value) Then v0 = "" Else v0 = CStr(record.Fields(0).Value)
			If IsNull(record.Fields(1).Value) Then v1 = "" Else v1 = CStr(record.Fields(1).Value)
			If IsNull(record.Fields(2).Value) Then v2 = "" Else v2 = CStr(record.Fields(2).Value)
			If IsNull(record.Fields(3).Value) Then v3 = "" Else v3 = CStr(record.Fields(3).Value)
			If IsNull(record.Fields(4).Value) Then v4 = "" Else v4 = CStr(record.Fields(4).Value)

			MSF.RowHeight(i + 1) = 400
			MSF.TextMatrix(i + 1, 0) = v0
			MSF.TextMatrix(i + 1, 1) = v1
			MSF.TextMatrix(i + 1, 2) = v2
			MSF.TextMatrix(i + 1, 3) = v3
			MSF.TextMatrix(i + 1, 4) = v4

			record.MoveNext
		Next
	Else
		MSF.Rows = 2
		MSF.RowHeight(1) = 400
		MSF.TextMatrix(1, 0) = ""
		MSF.TextMatrix(1, 1) = ""
		MSF.TextMatrix(1, 2) = ""
		MSF.TextMatrix(1, 3) = ""
		MSF.TextMatrix(1, 4) = "当前时间范围内无操作日志"
	End If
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