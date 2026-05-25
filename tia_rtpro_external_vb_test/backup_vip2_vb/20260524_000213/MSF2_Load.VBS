

'Sub MSF2_Load()
'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：

On Error Resume Next

Dim objDTP1, objDTP1_1, objDTP2, objDTP2_1
Dim MSF, infoText, infoStr
Dim dtStartDate, dtStartTime, dtEndDate, dtEndTime
Dim stQuery, etQuery
Dim i, iLen
Dim TagName(8)

Set objDTP1 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1")
Set objDTP1_1 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP1_1")
Set objDTP2 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2")
Set objDTP2_1 = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("DTP2_1")
Set MSF = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("MSF2")
Set infoText = HMIRuntime.Screens("Main").ScreenItems("画面窗口_1").Screen.ScreenItems("infoText")

infoText.Visible = True
infoStr = Now & vbCrLf & ": 控件加载完成"
infoText.Text = infoStr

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

With MSF
	.Visible = False
	.Cols = iLen + 3
	.Rows = 1
	.RowHeight(0) = 400
	.ColWidth(0) = 1000
	.ColWidth(1) = 2000
	.TextMatrix(0, 0) = "编号"
	.TextMatrix(0, 1) = "时间"
End With

For i = 0 To iLen
	MSF.ColWidth(i + 2) = 1600
	MSF.TextMatrix(0, i + 2) = Replace(TagName(i), "DATA1\", "")
Next

dtStartDate = objDTP1.Value
dtStartTime = objDTP1_1.Value
dtEndDate = objDTP2.Value
dtEndTime = objDTP2_1.Value

stQuery = Year(dtStartDate) & "-" & Right("0" & Month(dtStartDate), 2) & "-" & Right("0" & Day(dtStartDate), 2) & " " & Right("0" & Hour(dtStartTime), 2) & ":" & Right("0" & Minute(dtStartTime), 2) & ":" & Right("0" & Second(dtStartTime), 2)
etQuery = Year(dtEndDate) & "-" & Right("0" & Month(dtEndDate), 2) & "-" & Right("0" & Day(dtEndDate), 2) & " " & Right("0" & Hour(dtEndTime), 2) & ":" & Right("0" & Minute(dtEndTime), 2) & ":" & Right("0" & Second(dtEndTime), 2)

stQuery = DateAdd("h", -8, stQuery)
etQuery = DateAdd("h", -8, etQuery)

stQuery = Year(stQuery) & "-" & Right("0" & Month(stQuery), 2) & "-" & Right("0" & Day(stQuery), 2) & " " & Right("0" & Hour(stQuery), 2) & ":" & Right("0" & Minute(stQuery), 2) & ":" & Right("0" & Second(stQuery), 2)
etQuery = Year(etQuery) & "-" & Right("0" & Month(etQuery), 2) & "-" & Right("0" & Day(etQuery), 2) & " " & Right("0" & Hour(etQuery), 2) & ":" & Right("0" & Minute(etQuery), 2) & ":" & Right("0" & Second(etQuery), 2)

infoStr = infoStr & vbCrLf & Now & vbCrLf & ": 查询时间 " & stQuery & " - " & etQuery
infoText.Text = infoStr

Dim conn, comm, record, sql
Dim rsCount
Dim sRn, Rowidx, Colidx, TagID, RowCount, ColNo, ColTime, ColValue

Err.Clear
Set conn = CreateObject("ADODB.Connection")
conn.CursorLocation = 3
conn.Open "Provider=WINCCOLEDBProvider.1;catalog=" & SmartTags("@DatasourceNameRT") & ";Data Source=.\WinCC"

If Err.Number <> 0 Then
	infoStr = infoStr & vbCrLf & Now & vbCrLf & ": 数据库连接失败 - " & Err.Description
	infoText.Text = infoStr
	MSF.Visible = True
	Err.Clear
	Exit Sub
End If

infoStr = infoStr & vbCrLf & Now & vbCrLf & ": 数据库连接成功"
infoText.Text = infoStr

Set comm = CreateObject("ADODB.Command")
Set record = CreateObject("ADODB.RecordSet")
Set comm.ActiveConnection = conn

sql = ""
For i = 0 To iLen
	If i = 0 Then
		sql = "'" & TagName(i) & "'"
	Else
		sql = sql & ";" & "'" & TagName(i) & "'"
	End If
Next

sql = "Tag:R,(" & sql & "),'" & stQuery & "','" & etQuery & "'"
comm.CommandText = sql

infoStr = infoStr & vbCrLf & Now & vbCrLf & ": 开始查询归档数据"
infoText.Text = infoStr

Err.Clear
Set record = comm.Execute

If Err.Number <> 0 Then
	infoStr = infoStr & vbCrLf & Now & vbCrLf & ": 查询失败 - " & Err.Description
	infoText.Text = infoStr
	Err.Clear
Else
	rsCount = record.RecordCount
	infoStr = infoStr & vbCrLf & Now & vbCrLf & ": 查询到 " & rsCount & " 条数据"
	infoText.Text = infoStr

	If rsCount > 0 Then
		record.MoveFirst

		sRn = ""
		Rowidx = 0
		Colidx = 0
		RowCount = 1
		ColNo = 0

		For i = 0 To rsCount - 1
			TagID = record.Fields("ValueID").Value
			ColTime = DateAdd("h", 8, record.Fields("Timestamp").Value)
			ColValue = Round(record.Fields("RealValue").Value, 2)

			If TagID <> sRn Then
				sRn = TagID
				Colidx = Colidx + 1
				Rowidx = 0

				infoStr = infoStr & vbCrLf & Now & vbCrLf & ": 加载第 " & Colidx & " 列数据 " & i + 1 & "/" & rsCount
				infoText.Text = infoStr
			End If

			If Colidx = 1 Then
				ColNo = ColNo + 1
				RowCount = RowCount + 1
				MSF.Rows = RowCount
				MSF.RowHeight(Rowidx + 1) = 400
				MSF.TextMatrix(Rowidx + 1, 0) = ColNo
				MSF.TextMatrix(Rowidx + 1, 1) = ColTime
				MSF.TextMatrix(Rowidx + 1, 1 + Colidx) = ColValue
				Rowidx = Rowidx + 1
			Else
				If Rowidx + 1 < RowCount Then
					MSF.TextMatrix(Rowidx + 1, 1 + Colidx) = ColValue
					Rowidx = Rowidx + 1
				End If
			End If

			record.MoveNext
		Next

		infoStr = infoStr & vbCrLf & Now & vbCrLf & ": 数据加载完成"
		infoText.Text = infoStr
	Else
		MSF.Rows = 2
		MSF.RowHeight(1) = 400
		MSF.TextMatrix(1, 0) = ""
		MSF.TextMatrix(1, 1) = "当前时间范围内无归档数据"
	End If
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

If Err.Number <> 0 Then
	MsgBox Err.Description
	Err.Clear
End If


'End Sub