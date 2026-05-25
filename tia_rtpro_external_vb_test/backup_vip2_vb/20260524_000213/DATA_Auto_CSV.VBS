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

On Error Resume Next

Dim st, et, DTP1, DTP2
Dim i, j
Dim conn, comm, record, sql
Dim rsCount, ListCount
Dim TagName(8), iLen
Dim CsvName, pathname
Dim fs, file
Dim title, src
Dim strList()
Dim fCount
Dim sRn, indx, Rowidx, Colidx, TagID, RowCount, ColNo, ColTime, ColValue
Dim exportOK

exportOK = False

st = SmartTags("last_back_date").Value
et = Now

If DateDiff("d", st, et) < SmartTags("back_days") Then
	Exit Sub
End If

'添加要查询的变量名称
TagName(0) = "DATA1\进风温度"
TagName(1) = "DATA1\出风温度"
TagName(2) = "DATA1\尾气温度"
TagName(3) = "DATA1\进风高效压差"
TagName(4) = "DATA1\出风高效压差"
TagName(5) = "DATA1\布袋压差"
TagName(6) = "DATA1\塔内压力"
TagName(7) = "DATA1\管道压力"
TagName(8) = "DATA1\露点温度"
iLen = UBound(TagName)

'获取查询时间段
DTP1 = st
DTP2 = et

st = DateAdd("h", -8, DTP1)
st = Year(st) & "-" & Right("0" & Month(st), 2) & "-" & Right("0" & Day(st), 2) & " " & Right("0" & Hour(st), 2) & ":" & Right("0" & Minute(st), 2) & ":" & Right("0" & Second(st), 2)

et = DateAdd("h", -8, DTP2)
et = Year(et) & "-" & Right("0" & Month(et), 2) & "-" & Right("0" & Day(et), 2) & " " & Right("0" & Hour(et), 2) & ":" & Right("0" & Minute(et), 2) & ":" & Right("0" & Second(et), 2)

'创建数据库连接
Err.Clear
Set conn = CreateObject("ADODB.Connection")
conn.CursorLocation = 3
conn.Open "Provider=WINCCOLEDBProvider.1;catalog=" & SmartTags("@DatasourceNameRT") & ";Data Source=.\WinCC"

If Err.Number <> 0 Then
	Exit Sub
End If

Set comm = CreateObject("ADODB.Command")
Set record = CreateObject("ADODB.RecordSet")
Set comm.ActiveConnection = conn

'查询语句
sql = ""
For i = 0 To iLen
	If i = 0 Then
		sql = "'" & TagName(i) & "'"
	Else
		sql = sql & ";" & "'" & TagName(i) & "'"
	End If
Next

sql = "Tag:R,(" & sql & "),'" & st & "','" & et & "'"
comm.CommandText = sql

Err.Clear
Set record = comm.Execute

If Err.Number = 0 Then
	rsCount = record.RecordCount

	If rsCount > 0 Then
		ListCount = Int(rsCount / (iLen + 1))

		If ListCount > 0 Then
			ReDim strList(ListCount - 1)

			record.MoveFirst
			fCount = record.Fields.Count

			sRn = ""
			Rowidx = 0
			Colidx = 0
			ColNo = 0

			For i = 0 To rsCount - 1
				TagID = record.Fields("ValueID").Value
				ColTime = DateAdd("h", 8, record.Fields("Timestamp").Value)
				ColValue = Round(record.Fields("RealValue").Value, 2)

				If TagID <> sRn Then
					sRn = TagID
					Colidx = Colidx + 1
					Rowidx = 0
				End If

				If Rowidx < ListCount Then
					If Colidx = 1 Then
						ColNo = ColNo + 1
						strList(Rowidx) = ColNo & "," & ColTime & "," & ColValue
					Else
						strList(Rowidx) = strList(Rowidx) & "," & ColValue
					End If
				End If

				Rowidx = Rowidx + 1
				record.MoveNext
			Next

			'生成 CSV 文件名
			CsvName = Year(DTP1) & Right("0" & Month(DTP1), 2) & Right("0" & Day(DTP1), 2) & Right("0" & Hour(DTP1), 2) & Right("0" & Minute(DTP1), 2) & Right("0" & Second(DTP1), 2)
			CsvName = CsvName & "_" & Year(DTP2) & Right("0" & Month(DTP2), 2) & Right("0" & Day(DTP2), 2) & Right("0" & Hour(DTP2), 2) & Right("0" & Minute(DTP2), 2) & Right("0" & Second(DTP2), 2)
			CsvName = CsvName & ".csv"

			Set fs = CreateObject("Scripting.FileSystemObject")

			pathname = "D:\自动导出数据"
			If Not fs.FolderExists(pathname) Then
				fs.CreateFolder(pathname)
			End If

			pathname = "D:\自动导出数据\归档数据"
			If Not fs.FolderExists(pathname) Then
				fs.CreateFolder(pathname)
			End If

			Err.Clear
			Set file = fs.CreateTextFile(pathname & "\" & CsvName, True, True)

			If Err.Number = 0 Then
				title = "序号," & "时间"
				For i = 0 To iLen
					title = title & "," & Replace(TagName(i), "DATA1\", "")
				Next

				file.WriteLine title

				For i = 0 To ListCount - 1
					file.WriteLine strList(i)
				Next

				file.Close
				exportOK = True
			End If
		End If
	End If
End If

If Not file Is Nothing Then
	Set file = Nothing
End If

If Not fs Is Nothing Then
	Set fs = Nothing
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

'只有导出成功后，才推进 last_back_date，避免导出失败导致数据段被跳过
If exportOK Then
	SmartTags("last_back_date") = DTP2
End If
