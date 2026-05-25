

Sub Alarm_Auto_CSV()
'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

On Error  Resume Next

Dim st,et
st =SmartTags("last_back_date_2").Value
et = Now

If DateDiff("d",st,et) < SmartTags("back_days") Then
	Exit Sub
End If


Dim DTP1,DTP2
'获取查询时间段
DTP1=st
DTP2=et
st = DateAdd("h",-8,DTP1)
st = Year(st) & "-" & Month(st) & "-" & Day(st) & " " & Hour(st) & ":" & Minute(st) & ":" & Second(st)
et = DateAdd("h",-8,DTP2)
et = Year(et) & "-" & Month(et) & "-" & Day(et) & " " & Hour(et) & ":" & Minute(et) & ":" & Second(et)
'创建数据库连接
Dim i,j
Dim conn,comm,record,sql
Set conn = CreateObject("ADODB.Connection")
conn.CursorLocation = 3 
conn.Open "Provider=WINCCOLEDBProvider.1;catalog=" & SmartTags("@DatasourceNameRT") & ";Data Source=.\WinCC"


Set comm = CreateObject("ADODB.Command")
Set record = CreateObject("ADODB.RecordSet")
Set comm.ActiveConnection = conn
'查询语句

sql = "ALARMVIEWEX:SELECT * FROM ALGVIEWEXCHS WHERE DateTime> '"& st &"' AND DateTime < '"& et &"'"

comm.CommandText = sql

Set record = comm.Execute
Dim rsCount 
rsCount= record.recordcount


Dim strList()
ReDim strList(rsCount-1)
If rsCount > 0 Then
	record.movefirst
	For i=0 To rsCount -1	
		
		strList(i)=i+1 & "," & DateAdd("h",8,record.fields("DateTime").value) & "," & record.fields("Text1").value
		record.movenext	
	Next
End If

If Not record Is Nothing Then
    If record.State = 1 Then record.Close
    Set record = Nothing
End If
Set comm = Nothing
If Not conn Is Nothing Then
    If conn.State = 1 Then conn.Close
    Set conn = Nothing
End If



Dim CsvName
CsvName = Year(DTP1)  & Right("0" & Month(DTP1),2)  & Right("0" & Day(DTP1),2)  &  Right("0" & Hour(DTP1),2) & Right("0" & Minute(DTP1),2) & Right("0" & Second(DTP1),2)
CsvName = CsvName & "_" & Year(DTP2)  &  Right("0" & Month(DTP2),2)  & Right("0" & Day(DTP2),2)  &  Right("0" & Hour(DTP2),2) & Right("0" & Minute(DTP2),2) & Right("0" & Second(DTP2),2)
CsvName = CsvName & ".csv"
Dim pathname
Dim fs ,file

Set fs = CreateObject("Scripting.FileSystemObject")
pathname = "D:\自动导出数据" 
If Not fs.FolderExists(pathname) Then
	fs.CreateFolder(pathname)
End If
pathname = "D:\自动导出数据\报警数据" 
If Not fs.FolderExists(pathname) Then
	fs.CreateFolder(pathname)
End If
Set  file = fs.CreateTextFile(pathname & "\" & CsvName,True)
file.WriteLine  "编号,时间,报警信息"
Dim src 

For i=0 To UBound(strList)
	file.WriteLine strList(i)
Next 



file.Close

Set file = Nothing
Set fs = Nothing




SmartTags("last_back_date_2") = DTP2

If Err.Number<> 0 Then
	MsgBox Err.Description
End If
End Sub