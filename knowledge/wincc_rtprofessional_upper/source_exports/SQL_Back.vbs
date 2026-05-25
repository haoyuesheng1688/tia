

Sub SQL_Back()
'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：
' 备份配置参数（根据你的环境修改）

Const strDBName = "Audit"  ' 你的WinCC归档数据库名，如"CC_Archiv"
Const strBackupDir = "D:\SQL数据库备份\" ' 备份文件存放目录，结尾必须带\


' 自动创建备份目录
Dim fso,strDate,strBackupFile,conn,strSQL
Set fso = CreateObject("Scripting.FileSystemObject")
If Not fso.FolderExists(strBackupDir) Then
    fso.CreateFolder strBackupDir
End If

' 生成带时间戳的备份文件名
strDate = Year(Now) & Right("0" & Month(Now),2) & Right("0" & Day(Now),2) & _
          Right("0" & Hour(Now),2) & Right("0" & Minute(Now),2) & Right("0" & Second(Now),2)
strBackupFile = strBackupDir & strDBName & "_" & strDate & ".bak"

' 连接SQL Server执行备份
On Error Resume Next
Set conn = CreateObject("ADODB.Connection")
conn.Open "Provider=SQLOLEDB;Data Source=.\WINCC;Initial Catalog=master;Integrated Security=SSPI;"
If Err.Number <> 0 Then
    MsgBox "数据库连接失败：" & Err.Description, vbCritical
End If
On Error GoTo 0
' 执行完整备份SQL语句
strSQL = "BACKUP DATABASE [" & strDBName & "] TO DISK = N'" & strBackupFile & "' WITH NOFORMAT, NOINIT, NAME = N'" & strDBName & "-Full Backup', SKIP, NOREWIND, NOUNLOAD, STATS = 10"
conn.Execute strSQL


conn.Close
Set conn = Nothing
SmartTags("数据库备份")=Now
End Sub