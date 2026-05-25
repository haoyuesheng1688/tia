

Sub Create_SQL()

'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

' 设置数据库连接字符串
Dim connectionString
 On Error Resume Next
connectionString = "Provider=SQLOLEDB;Data Source=.\WINCC;Initial Catalog=master;Integrated Security=SSPI;"
 

    ' 创建数据库
    Call ExecuteSQL(connectionString, "CREATE DATABASE Audit")
    
    ' 连接到新数据库
    Dim newConnectionString
    newConnectionString = connectionString & "Initial Catalog=Audit;"
    
    ' 创建表
    Call ExecuteSQL(newConnectionString, "CREATE TABLE tb1 (ID INT identity(1,1) PRIMARY KEY,DT DateTime,Us text,ob text,txt text)")
 
If Err.Number<> 0 Then
	MsgBox (Err.Description)
End If

End Sub