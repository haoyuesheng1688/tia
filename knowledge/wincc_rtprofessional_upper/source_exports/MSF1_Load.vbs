

Sub MSF1_Load()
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
Dim DTP1,DTP2,DTP1_1,DTP2_1
Dim ST,ET
Dim i 
On Error Resume Next
Set MSF = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("MSF1")
Set DTP1 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1")
Set DTP2 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2")
Set DTP1_1 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1_1")
Set DTP2_1 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2_1")

DTP1 = DTP1.VALUE
DTP1_1 = DTP1_1.VALUE
DTP2 = DTP2.VALUE
DTP2_1 = DTP2_1.VALUE
ST =  Year(DTP1) & "-" & Month(DTP1) & "-" & Day(DTP1) & " " & Hour(DTP1_1) & ":" & Minute(DTP1_1) & ":" & Second(DTP1_1)
ET =  Year(DTP2) & "-" & Month(DTP2) & "-" & Day(DTP2) & " " & Hour(DTP2_1) & ":" & Minute(DTP2_1) & ":" & Second(DTP2_1)

With MSF
	'设置列数和行数
	.Cols = 5
	.Rows = 1
	'设置第一行高
	.rowheight(0) = 400
	'设置列宽
	.ColWidth(0) =1000
	.ColWidth(1) =2000
	.ColWidth(2) =2000
	.ColWidth(3) =2000
	.ColWidth(4) =10500
	'设置内容
	.TextMatrix(0, 0)="编号"
	.TextMatrix(0, 1)="时间"
	.TextMatrix(0, 2)="用户"
	.TextMatrix(0, 3)="操作对象"
	.TextMatrix(0, 4)="描述"	
End With
Set conn = CreateObject("ADODB.Connection")
Set comm = CreateObject("ADODB.Command")	
Set record = CreateObject("ADODB.RecordSet")	
conn.Open "Driver={SQL Server};Server=.\WINCC" & ";Database=Audit;"
conn.CursorLocation=3
Set comm.activeConnection = conn
comm.commandtext = "select * from tb1 WHERE DT between '"& ST &"' and '"& ET &"'"
Set record = comm.execute

If record.recordCount >0 Then
MSF.rows = record.recordCount +1
record.movefirst
For i = 0 To record.recordcount-1
	MSF.rowheight(i+1) =400
	MSF.TextMatrix(i+1, 0)=record.fields(0).value
	MSF.TextMatrix(i+1, 1)=record.fields(1).value
	MSF.TextMatrix(i+1, 2)=record.fields(2).value
	MSF.TextMatrix(i+1, 3)=record.fields(3).value
	MSF.TextMatrix(i+1, 4)=record.fields(4).value	
	record.movenext
Next
End If

Set record = Nothing
Set comm = Nothing
conn.close
Set conn =Nothing

If Err.Number<>0 Then
	MsgBox( Err.Description)
End If

End Sub