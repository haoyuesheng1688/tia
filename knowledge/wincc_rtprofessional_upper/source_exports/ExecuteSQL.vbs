

Sub ExecuteSQL(ByRef connectionString, ByRef sql)



'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：
    Dim conn, command
    On Error Resume Next
    Set conn = CreateObject("ADODB.Connection")
    Set command = CreateObject("ADODB.Command")
    
    ' 打开连接
    conn.Open connectionString
    
    ' 设置命令属性
    Set command.ActiveConnection = conn
    command.CommandText = sql
    
    ' 执行命令
    command.Execute
    
    ' 关闭连接
    conn.Close
    Set conn = Nothing
    Set command = Nothing
    
    If Err.Number<>0 Then
		MsgBox(Err.Description)
	End If



End Sub