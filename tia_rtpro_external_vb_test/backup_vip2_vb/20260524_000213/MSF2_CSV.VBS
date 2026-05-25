

’Sub MSF2_CSV()
'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

On Error Resume Next

Dim MSF
Dim i, j
Dim objDTP1, objDTP1_1, objDTP2, objDTP2_1
Dim CsvName, pathname, fullFileName
Dim fs, file
Dim src, cellText
Dim exportOK

exportOK = False

Set MSF = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("MSF2")

Set objDTP1 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1")
Set objDTP1_1 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1_1")
Set objDTP2 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2")
Set objDTP2_1 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2_1")

CsvName = Year(objDTP1.Value) & Right("0" & Month(objDTP1.Value), 2) & Right("0" & Day(objDTP1.Value), 2) & Right("0" & Hour(objDTP1_1.Value), 2) & Right("0" & Minute(objDTP1_1.Value), 2) & Right("0" & Second(objDTP1_1.Value), 2)
CsvName = CsvName & "_" & Year(objDTP2.Value) & Right("0" & Month(objDTP2.Value), 2) & Right("0" & Day(objDTP2.Value), 2) & Right("0" & Hour(objDTP2_1.Value), 2) & Right("0" & Minute(objDTP2_1.Value), 2) & Right("0" & Second(objDTP2_1.Value), 2)
CsvName = CsvName & ".csv"

Set fs = CreateObject("Scripting.FileSystemObject")

pathname = "D:\自定义导出数据"
If Not fs.FolderExists(pathname) Then
	fs.CreateFolder(pathname)
End If

pathname = "D:\自定义导出数据\归档数据"
If Not fs.FolderExists(pathname) Then
	fs.CreateFolder(pathname)
End If

fullFileName = pathname & "\" & CsvName

Err.Clear
Set file = fs.CreateTextFile(fullFileName, True, True)

If Err.Number <> 0 Then
	MsgBox "数据记录 CSV 创建失败：" & Err.Description
Else
	If MSF.Rows > 0 And MSF.Cols > 0 Then
		For i = 0 To MSF.Rows - 1
			src = ""

			For j = 0 To MSF.Cols - 1
				cellText = CStr(MSF.TextMatrix(i, j))
				cellText = Replace(cellText, """", """""")
				cellText = Replace(Replace(cellText, vbCr, " "), vbLf, " ")

				If j = 0 Then
					src = """" & cellText & """"
				Else
					src = src & "," & """" & cellText & """"
				End If
			Next

			file.WriteLine src
		Next

		exportOK = True
	Else
		file.WriteLine "无数据"
		exportOK = True
	End If

	file.Close
End If

If Not file Is Nothing Then
	Set file = Nothing
End If

If Not fs Is Nothing Then
	Set fs = Nothing
End If

If exportOK Then
	MsgBox "数据记录导出成功 : " & fullFileName
Else
	If Err.Number <> 0 Then
		MsgBox Err.Description
		Err.Clear
	End If
End If



‘End Sub