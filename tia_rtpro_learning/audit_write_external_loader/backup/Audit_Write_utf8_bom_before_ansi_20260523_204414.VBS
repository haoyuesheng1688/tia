'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

On Error Resume Next

Dim conn
Dim comm
Dim exists
Dim sql
Dim dtText
Dim userText
Dim objText
Dim msgText
Dim needCreate

exists = False
needCreate = False

dtText = Year(Now) & "-" & Right("0" & Month(Now), 2) & "-" & Right("0" & Day(Now), 2) & " " & Right("0" & Hour(Now), 2) & ":" & Right("0" & Minute(Now), 2) & ":" & Right("0" & Second(Now), 2)

If IsNull(SmartTags("@CurrentUser")) Then
	userText = ""
Else
	userText = CStr(SmartTags("@CurrentUser"))
End If

If IsNull(object) Then
	objText = ""
Else
	objText = CStr(object)
End If

If IsNull(txt) Then
	msgText = ""
Else
	msgText = CStr(txt)
End If

'SQL 字符串转义，避免内容中包含单引号导致写入失败
userText = Replace(userText, "'", "''")
objText = Replace(objText, "'", "''")
msgText = Replace(msgText, "'", "''")

'避免换行进入 SQL 文本后造成后续导出 CSV 混乱
userText = Replace(Replace(userText, vbCr, " "), vbLf, " ")
objText = Replace(Replace(objText, vbCr, " "), vbLf, " ")
msgText = Replace(Replace(msgText, vbCr, " "), vbLf, " ")

Err.Clear
Set conn = CreateObject("ADODB.Connection")
conn.CursorLocation = 3
conn.Open "Driver={SQL Server};Server=.\WINCC" & ";Database=Audit;"

If Err.Number = 0 Then
	exists = True
Else
	needCreate = True
	Err.Clear
End If

'如果 Audit 数据库不存在，先创建，再重新连接，保证本次日志不丢失
If needCreate Then
	Create_SQL

	Err.Clear
	Set conn = CreateObject("ADODB.Connection")
	conn.CursorLocation = 3
	conn.Open "Driver={SQL Server};Server=.\WINCC" & ";Database=Audit;"

	If Err.Number = 0 Then
		exists = True
	Else
		MsgBox "操作日志数据库创建或连接失败：" & Err.Description
		exists = False
	End If
End If

If exists Then
	Err.Clear
	Set comm = CreateObject("ADODB.Command")
	Set comm.ActiveConnection = conn

	sql = "INSERT INTO tb1 (dt,us,ob,txt) values ('" & dtText & "','" & userText & "','" & objText & "','" & msgText & "')"
	comm.CommandText = sql
	comm.Execute

	If Err.Number <> 0 Then
		MsgBox "操作日志写入失败：" & Err.Description
	End If

	Set comm = Nothing
End If

If Not conn Is Nothing Then
	If conn.State = 1 Then conn.Close
	Set conn = Nothing
End If