
'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

On Error Resume Next

Dim conn
Dim comm

Err.Clear

Set conn = CreateObject("ADODB.Connection")
conn.CursorLocation = 3
conn.Open connectionString

If Err.Number <> 0 Then
	MsgBox "SQL 连接失败：" & Err.Description
	Err.Clear
	If Not conn Is Nothing Then
		Set conn = Nothing
	End If
	Exit Sub
End If

Set comm = CreateObject("ADODB.Command")
Set comm.ActiveConnection = conn
comm.CommandText = sql

Err.Clear
comm.Execute

If Err.Number <> 0 Then
	MsgBox "SQL 执行失败：" & Err.Description
	Err.Clear
End If

Set comm = Nothing

If Not conn Is Nothing Then
	If conn.State = 1 Then conn.Close
	Set conn = Nothing
End If
