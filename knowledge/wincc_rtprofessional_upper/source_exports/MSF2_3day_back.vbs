

Sub MSF2_3day_back()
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

On Error  Resume Next
Dim DTP1,DTP1_1,DTP2,DTP2_1,MSF,infoText,ST,ET,infoStr
Dim i,iLen

Set DTP1 =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1")
Set DTP1_1 =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1_1")
Set DTP2 =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2")
Set DTP2_1 =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2_1")
Set MSF =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("MSF2")
Set infoText =HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("infoText")
infoText.Visible = True
infoStr = Now & vbCrLf & ":" & "控件加载完成"
infoText.text = infoStr
'添加要查询的变量名称
Dim TagName(8)
TagName(0) = "DATA1\进风温度"
TagName(1) = "DATA1\出风温度"
TagName(2) = "DATA1\尾气温度"
TagName(3) = "DATA1\进风高效压差"
TagName(4) = "DATA1\出风高效压差"
TagName(5) = "DATA1\布袋压差"
TagName(6) = "DATA1\塔内压力"
TagName(7) = "DATA1\管道压力"
TagName(8) = "DATA1\露点温度"

iLen =UBound(TagName)

'初始化MSF表格
With MSF
 .visible=false
 .Cols = 3+ iLen
 .rows = 1
 .rowheight(0) = 400
 .colwidth(0)=1000
 .colwidth(1)=2000 
 .textmatrix(0,0) = "编号"
 .textmatrix(0,1) = "时间"
End With
	
For i = 0 To iLen
	 MSF.colwidth(i+2)=1600
Next
For i = 0 To iLen
	 MSF.textmatrix(0,i+2) =Replace( TagName(i),"DATA1\","")
Next

'获取查询时间段
DTP1=DateAdd("d",-3,Now)
DTP1_1=DateAdd("d",-3,Now)
DTP2=Now
DTP2_1=Now
DTP1 = Year(DTP1) & "-" & Month(DTP1) & "-" & Day(DTP1) & " " & Hour(DTP1_1) & ":" & Minute(DTP1_1) & ":" & Second(DTP1_1)
DTP1 = DateAdd("h",-8,DTP1)
ST = Year(DTP1) & "-" & Month(DTP1) & "-" & Day(DTP1) & " " & Hour(DTP1) & ":" & Minute(DTP1) & ":" & Second(DTP1)
DTP2 = Year(DTP2) & "-" & Month(DTP2) & "-" & Day(DTP2) & " " & Hour(DTP2_1) & ":" & Minute(DTP2_1) & ":" & Second(DTP2_1)
DTP2 = DateAdd("h",-8,DTP2)
ET = Year(DTP2) & "-" & Month(DTP2) & "-" & Day(DTP2) & " " & Hour(DTP2) & ":" & Minute(DTP2) & ":" & Second(DTP2)
infoStr = infoStr & vbCrLf & Now & vbCrLf & ":" & "查询时间" & ST & "-" & ET
infoText.text = infoStr
'创建数据库连接
Dim conn,comm,record,sql
Set conn = CreateObject("ADODB.Connection")
conn.CursorLocation = 3 
conn.Open "Provider=WINCCOLEDBProvider.1;catalog=" & SmartTags("@DatasourceNameRT") & ";Data Source=.\WinCC"
infoStr = infoStr & vbCrLf & Now & vbCrLf &  ":" & "数据库连接成功"
infoText.text = infoStr

Set comm = CreateObject("ADODB.Command")
Set record = CreateObject("ADODB.RecordSet")
Set comm.ActiveConnection = conn
'查询语句
For i = 0 To iLen
	If i = 0 Then
		sql =  "'"& TagName(i) &"'"
	Else 
		sql =sql & ";" &   "'"& TagName(i) &"'"
	End If
Next
sql = "Tag:R,(" & sql & "),'"& ST &"','"& ET &"'" 
comm.CommandText = sql
infoStr = infoStr & vbCrLf & Now & vbCrLf &  ":" & "查询语句:" & sql
infoStr = Replace (infoStr,";",";" & vbCrLf)
infoText.text = infoStr
Set record = comm.Execute
Dim rsCount 
rsCount= record.recordcount
infoStr = infoStr & vbCrLf & Now & vbCrLf &  ":" & "查询到" & rsCount & "条数据"
infoText.text = infoStr

If rsCount > 0 Then
	record.movefirst
	Dim fCount 
	fCount = record.fields.count
	'MsgBox fCount
	'遍历列名
	'For i =0 To fCount -1
		'MsgBox record.fields(i).name	
	'Next
	
	'获取记录变量ID
	'MsgBox record.fields("ValueID").value
	'获取记录时间
	'MsgBox record.fields("Timestamp").value
	'获取记录值
	'MsgBox record.fields("RealValue").value
	'获取Quality
	'MsgBox record.fields("Quality").value
	'获取Flags
	'MsgBox record.fields("Flags").value
	
	Dim sRn,indx,Rowidx,Colidx,TagID,RowCount,ColNo,ColTime,ColValue
	RowCount = MSF.rows
	For i = 0 To rsCount -1
		TagID =record.fields("ValueID").value
		ColTime =DateAdd("h",8, record.fields("Timestamp").value)
		ColValue = Round(record.fields("RealValue").value,2)
		If TagID <> sRn Then	
			sRn = TagID
			Colidx = Colidx +1
			Rowidx =0   
			  infoStr = infoStr & vbCrLf & Now & vbCrLf &  ":" & "加载第" & Colidx & "列数据" & i+1 & "/" & rsCount
			  infoText.text = infoStr
		End If
		If Colidx = 1 Then
			ColNo = ColNo +1
			RowCount = RowCount +1
			MSF.rows =RowCount	
			MSF.rowheight(Rowidx +1 )=400
			MSF.TextMatrix(Rowidx +1,0) = ColNo
			MSF.TextMatrix(Rowidx +1,1) =ColTime
			MSF.TextMatrix(Rowidx +1,1+Colidx)=ColValue
			Rowidx = Rowidx +1
		Else
			If Rowidx+1 < RowCount  Then
				MSF.TextMatrix(Rowidx +1,1+Colidx)=ColValue
				Rowidx = Rowidx +1
			End If
		End If
		record.movenext
	Next
	infoStr = infoStr & vbCrLf & Now & vbCrLf &  ":" & "数据加载完成"
	infoText.text = infoStr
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
MSF.Visible = True


Dim CsvName,j
CsvName = Year(DTP1)  & Right("0" & Month(DTP1),2)  & Right("0" & Day(DTP1),2)  &  Right("0" & Hour(DTP1_1),2) & Right("0" & Minute(DTP1_1),2) & Right("0" & Second(DTP1_1),2)
CsvName = CsvName & "_" & Year(DTP2)  &  Right("0" & Month(DTP2),2)  & Right("0" & Day(DTP2),2)  &  Right("0" & Hour(DTP2_1),2) & Right("0" & Minute(DTP2_1),2) & Right("0" & Second(DTP2_1),2)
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