

Sub MSF2_CSV()
'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：



'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

Dim MSF 
Dim i,j
Set MSF = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("MSF2")

Dim DTP1,DTP1_1,DTP2,DTP2_1
Set DTP1 =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1")
Set DTP1_1 =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1_1")
Set DTP2 =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2")
Set DTP2_1 =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2_1")

Dim CsvName 
CsvName = Year(DTP1.VALUE)  & Right("0" & Month(DTP1.VALUE),2)  & Right("0" & Day(DTP1.VALUE),2)  &  Right("0" & Hour(DTP1_1.VALUE),2) & Right("0" & Minute(DTP1_1.VALUE),2) & Right("0" & Second(DTP1_1.VALUE),2)
CsvName = CsvName & "_" & Year(DTP2.VALUE)  &  Right("0" & Month(DTP2.VALUE),2)  & Right("0" & Day(DTP2.VALUE),2)  &  Right("0" & Hour(DTP2_1.VALUE),2) & Right("0" & Minute(DTP2_1.VALUE),2) & Right("0" & Second(DTP2_1.VALUE),2)
CsvName = CsvName & ".csv"
Dim pathname
Dim fs ,file

Set fs = CreateObject("Scripting.FileSystemObject")
pathname = "D:\自定义导出数据" 
If Not fs.FolderExists(pathname) Then
	fs.CreateFolder(pathname)
End If
pathname = "D:\自定义导出数据\归档数据" 
If Not fs.FolderExists(pathname) Then
	fs.CreateFolder(pathname)
End If
Set  file = fs.CreateTextFile(pathname & "\" & CsvName,True)
Dim src 
For i=0 To MSF.rows-1
	src=  MSF.TextMatrix(i, 0)
	For j = 1 To 10
	src = src & "," & MSF.TextMatrix(i, j)
	Next
	file.WriteLine src
Next 


file.Close

Set file = Nothing
Set fs = Nothing


MsgBox "数据记录导出成功 : " &  pathname & "\" & CsvName
If Err.Number<>0 Then
	MsgBox( Err.Description)
End If


End Sub