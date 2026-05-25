

Sub MSF1_CSV()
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
Dim conn
Dim comm
Dim record

Dim ST,ET
Dim i 
Dim pathname
Dim fs ,file
On Error Resume Next

Dim DTP1,DTP1_1,DTP2,DTP2_1
Set DTP1 =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1")
Set DTP1_1 =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1_1")
Set DTP2 =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2")
Set DTP2_1 =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2_1")

DTP1 = DTP1.VALUE
DTP1_1 = DTP1_1.VALUE
DTP2 = DTP2.VALUE
DTP2_1 = DTP2_1.VALUE
ST =  Year(DTP1) & "-" & Month(DTP1) & "-" & Day(DTP1) & " " & Hour(DTP1_1) & ":" & Minute(DTP1_1) & ":" & Second(DTP1_1)
ET =  Year(DTP2) & "-" & Month(DTP2) & "-" & Day(DTP2) & " " & Hour(DTP2_1) & ":" & Minute(DTP2_1) & ":" & Second(DTP2_1)

Dim CsvName 
CsvName = Year(DTP1)  & Right("0" & Month(DTP1),2)  & Right("0" & Day(DTP1),2)  &  Right("0" & Hour(DTP1_1),2) & Right("0" & Minute(DTP1_1),2) & Right("0" & Second(DTP1_1),2)
CsvName = CsvName & "_" & Year(DTP2)  &  Right("0" & Month(DTP2),2)  & Right("0" & Day(DTP2),2)  &  Right("0" & Hour(DTP2_1),2) & Right("0" & Minute(DTP2_1),2) & Right("0" & Second(DTP2_1),2)
CsvName = CsvName & ".csv"


Set conn = CreateObject("ADODB.Connection")
Set comm = CreateObject("ADODB.Command")	
Set record = CreateObject("ADODB.RecordSet")	
conn.Open "Driver={SQL Server};Server=.\WINCC" & ";Database=Audit;"
conn.CursorLocation=3
Set comm.activeConnection = conn
comm.commandtext = "select * from tb1 WHERE DT between '"& ST &"' and '"& ET &"'"
Set record = comm.execute


Set fs = CreateObject("Scripting.FileSystemObject")
pathname = "D:\自定义导出数据"
If Not fs.FolderExists(pathname) Then
	fs.CreateFolder(pathname)
End If
pathname = "D:\自定义导出数据\操作日志"
If Not fs.FolderExists(pathname) Then
	fs.CreateFolder(pathname)
End If
Set  file = fs.CreateTextFile(pathname & "\" & CsvName,True)
file.WriteLine "编号,时间,用户,操作对象,描述"

If record.recordCount >0 Then
	record.movefirst
Dim src

'MsgBox "1"
For i = 0 To record.recordcount-1
	src = record.fields(0).value & ","	& record.fields(1).value & ","	& record.fields(2).value & ","	& record.fields(3).value & ","	& record.fields(4).value
	'MsgBox "2"
	file.WriteLine src	
	'MsgBox "3"
	record.movenext
Next
End If

Set record = Nothing
Set comm = Nothing
conn.close
Set conn =Nothing

file.Close

Set file = Nothing
Set fs = Nothing

MsgBox "导出成功:" & pathname & "\" & CsvName
If Err.Number<>0 Then
	MsgBox( Err.Description)
End If


End Sub