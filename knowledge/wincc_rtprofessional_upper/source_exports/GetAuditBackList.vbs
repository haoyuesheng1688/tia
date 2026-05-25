

Sub GetAuditBackList()
'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：
On Error  Resume Next
Dim fso, folder, file, strPath, outFile
Dim createTime, modifyTime
Dim MSF
Set MSF =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("MSF3")
With MSF
 '.visible=false
 .Cols = 2
 .rows = 1
 .rowheight(0) = 400
 .colwidth(0)=1000
 .colwidth(1)=4000 
 .textmatrix(0,0) = "编号"
 .textmatrix(0,1) = "路径"
End With




' ========== 这里改你要遍历的文件夹路径 ==========
strPath = "D:\SQL数据库备份"
' ==============================================

Set fso = CreateObject("Scripting.FileSystemObject")
Set folder = fso.GetFolder(strPath)

For Each file In folder.Files
    ' 文件名
    ' 文件创建时间、最后修改时间
    'createTime = file.DateCreated
    'modifyTime = file.DateLastModified
    MSF.rows =MSF.rows + 1
    Dim Rowidx
    Rowidx =MSF.rows
    MSF.rowheight(Rowidx-1 )=400
	MSF.TextMatrix(Rowidx-1,0) =Rowidx-1
	MSF.TextMatrix(Rowidx-1,1) =strPath & "\" & file.Name
Next
 'MSF.Visible=True

If Err.Number<>0 Then
	MsgBox( Err.Description)
End If
End Sub