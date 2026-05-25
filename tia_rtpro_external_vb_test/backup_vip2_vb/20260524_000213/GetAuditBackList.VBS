'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

On Error Resume Next

Dim fso
Dim folder
Dim file
Dim strPath
Dim MSF
Dim Rowidx
Dim fileCount

fileCount = 0

Set MSF = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("MSF3")

With MSF
	.Cols = 2
	.Rows = 1
	.RowHeight(0) = 400
	.ColWidth(0) = 1000
	.ColWidth(1) = 4000
	.TextMatrix(0, 0) = "编号"
	.TextMatrix(0, 1) = "路径"
End With

strPath = "D:\SQL数据库备份"

Set fso = CreateObject("Scripting.FileSystemObject")

If Not fso.FolderExists(strPath) Then
	MsgBox "备份文件夹不存在：" & strPath
	Set fso = Nothing
	Exit Sub
End If

Set folder = fso.GetFolder(strPath)

For Each file In folder.Files
	fileCount = fileCount + 1

	MSF.Rows = MSF.Rows + 1
	Rowidx = MSF.Rows - 1

	MSF.RowHeight(Rowidx) = 400
	MSF.TextMatrix(Rowidx, 0) = fileCount
	MSF.TextMatrix(Rowidx, 1) = strPath & "\" & file.Name
Next

If fileCount = 0 Then
	MSF.Rows = 2
	MSF.RowHeight(1) = 400
	MSF.TextMatrix(1, 0) = ""
	MSF.TextMatrix(1, 1) = "未找到备份文件"
End If

Set folder = Nothing
Set fso = Nothing

If Err.Number <> 0 Then
	MsgBox Err.Description
	Err.Clear
End If