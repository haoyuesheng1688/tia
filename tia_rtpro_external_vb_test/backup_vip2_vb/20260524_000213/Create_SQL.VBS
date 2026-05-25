'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

On Error Resume Next

Dim masterConnectionString
Dim auditConnectionString
Dim sqlCreateDatabase
Dim sqlCreateTable

masterConnectionString = "Provider=SQLOLEDB;Data Source=.\WINCC;Initial Catalog=master;Integrated Security=SSPI;"
auditConnectionString = "Provider=SQLOLEDB;Data Source=.\WINCC;Initial Catalog=Audit;Integrated Security=SSPI;"

'如果 Audit 数据库不存在才创建
sqlCreateDatabase = "IF DB_ID('Audit') IS NULL CREATE DATABASE Audit"
Call ExecuteSQL(masterConnectionString, sqlCreateDatabase)

If Err.Number <> 0 Then
	MsgBox "创建 Audit 数据库失败：" & Err.Description
	Err.Clear
	Exit Sub
End If

'如果 tb1 表不存在才创建
sqlCreateTable = "IF OBJECT_ID('dbo.tb1', 'U') IS NULL CREATE TABLE dbo.tb1 (ID INT IDENTITY(1,1) PRIMARY KEY, DT DateTime, Us NVARCHAR(100), ob NVARCHAR(255), txt NVARCHAR(1000))"
Call ExecuteSQL(auditConnectionString, sqlCreateTable)

If Err.Number <> 0 Then
	MsgBox "创建 Audit.tb1 表失败：" & Err.Description
	Err.Clear
End If