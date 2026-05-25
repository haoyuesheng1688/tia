

'Sub SQL_Back()
'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

On Error Resume Next

Const strDBName = "Audit"
Const strBackupDir = "D:\SQL数据库备份\"

Dim fso
Dim strDate
Dim strBackupFile
Dim conn
Dim strSQL
Dim backupOK

backupOK = False

Set fso = CreateObject("Scripting.FileSystemObject")

If Not fso.FolderExists(strBackupDir) Then
	Err.Clear
	fso.CreateFolder strBackupDir

	If Err.Number <> 0 Then
		MsgBox "创建备份目录失败：" & Err.Description
		Err.Clear
		Set fso = Nothing
		Exit Sub
	End If
End If

strDate = Year(Now) & Right("0" & Month(Now), 2) & Right("0" & Day(Now), 2) & "_" & Right("0" & Hour(Now), 2) & Right("0" & Minute(Now), 2) & Right("0" & Second(Now), 2)
strBackupFile = strBackupDir & strDBName & "_" & strDate & ".bak"

Err.Clear
Set conn = CreateObject("ADODB.Connection")
conn.Open "Provider=SQLOLEDB;Data Source=.\WINCC;Initial Catalog=master;Integrated Security=SSPI;"

If Err.Number <> 0 Then
	MsgBox "数据库连接失败：" & Err.Description
	Err.Clear
	Set conn = Nothing
	Set fso = Nothing
	Exit Sub
End If

strSQL = "BACKUP DATABASE [" & strDBName & "] TO DISK = N'" & strBackupFile & "' WITH INIT, NAME = N'" & strDBName & "-Full Backup', SKIP, NOREWIND, NOUNLOAD, STATS = 10"

Err.Clear
conn.Execute strSQL

If Err.Number <> 0 Then
	MsgBox "数据库备份失败：" & Err.Description
	Err.Clear
Else
	If fso.FileExists(strBackupFile) Then
		backupOK = True
	Else
		MsgBox "数据库备份命令已执行，但未找到备份文件：" & strBackupFile
	End If
End If

If Not conn Is Nothing Then
	If conn.State = 1 Then conn.Close
	Set conn = Nothing
End If

Set fso = Nothing

If backupOK Then
	SmartTags("数据库备份") = Now
	MsgBox "数据库备份成功：" & strBackupFile
End If

'End Sub