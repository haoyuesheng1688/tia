

Sub Audit_Write(ByVal object, ByVal txt)


'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

Dim conn
Dim comm
Dim exists
exists = False
On Error Resume Next 
Set conn = CreateObject("ADODB.Connection")
conn.Open "Driver={SQL Server};Server=.\WINCC" & ";Database=Audit;"
conn.CursorLocation=3
If Err.Number = 0 Then
    exists = True
Else 
    Err.Clear
End If
 
If Not exists Then
	Create_SQL
Else
	On Error Resume Next 
	Set comm = CreateObject("ADODB.Command")
	Set comm.activeConnection = conn
	comm.commandtext = "INSERT INTO tb1 (dt,us,ob,txt) values ('"& Now &"','"& SmartTags("@CurrentUser") &"','"& object &"','"& txt &"')"
	comm.execute
	
	If Err.Number<> 0 Then
		MsgBox (Err.Description & "-" & comm.commandtext)
	End If
	Set comm = Nothing
End If


conn.Close ' 关闭连接
Set conn = Nothing ' 释放对象

End Sub