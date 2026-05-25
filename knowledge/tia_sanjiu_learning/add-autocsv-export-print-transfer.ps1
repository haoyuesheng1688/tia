$ErrorActionPreference = 'Stop'

$root = 'D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517'
$scriptDir = Join-Path $root 'imports\vbscripts'
$screenDir = Join-Path $root 'imports\screens'
$templateScript = Join-Path $scriptDir 'vbscript_ReadFile_AutoCSV_DATA1.xml'

function Save-VbScriptXml {
    param([string]$Name, [string]$Code)

    [xml]$doc = Get-Content -LiteralPath $templateScript -Raw -Encoding UTF8
    $doc.SelectSingleNode('//Hmi.RuntimeScripting.VBScript/AttributeList/Name').InnerText = $Name
    $doc.SelectSingleNode('//Hmi.RuntimeScripting.VBScript/AttributeList/Code').InnerText = $Code
    $out = Join-Path $scriptDir ("vbscript_{0}.xml" -f $Name)

    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $writer = [System.Xml.XmlWriter]::Create($out, $settings)
    try { $doc.Save($writer) } finally { $writer.Close() }
    "SCRIPT=$out"
}

function New-CsvExportCode {
    param([string]$SourcePath, [string]$Prefix, [string]$Header)

    $tagStart = -join ([char[]](0x5F00,0x59CB,0x65F6,0x95F4))
    $tagEnd = -join ([char[]](0x7ED3,0x675F,0x65F6,0x95F4))
    $tagUseTime = -join ([char[]](0x542F,0x7528,0x65F6,0x95F4,0x6BB5,0x641C,0x7D22))

@"
Dim Path
Dim OutDir
Dim OutPath
Dim ExportRoot
Dim fs
Dim fileIn
Dim fileOut
Dim field
Dim lines
Dim line
Dim parts
Dim rowTime
Dim stime
Dim etime
Dim useTime
Dim okTime
Dim i
Dim copied
Dim ts
Dim SizeOfFile

Path = "$SourcePath"
ExportRoot = "\Storage Card USB\UserExport"
OutDir = ExportRoot & "\CSV"

Set fs = CreateObject("FileCtl.FileSystem")
Err.Clear
fs.MkDir ExportRoot
Err.Clear
fs.MkDir OutDir
Err.Clear

ts = Year(Now) & Right("0" & Month(Now), 2) & Right("0" & Day(Now), 2) & "_" & Right("0" & Hour(Now), 2) & Right("0" & Minute(Now), 2) & Right("0" & Second(Now), 2)
OutPath = OutDir & "\${Prefix}_QueryExport_" & ts & ".csv"

If SmartTags("$tagStart") < SmartTags("$tagEnd") Then
	stime = SmartTags("$tagStart")
	etime = SmartTags("$tagEnd")
Else
	etime = SmartTags("$tagStart")
	stime = SmartTags("$tagEnd")
End If
useTime = SmartTags("$tagUseTime")

Set fileIn = CreateObject("FileCtl.file")
Err.Clear
fileIn.Open Path, 1, 1
If Err.Number <> 0 Then
	Err.Clear
	Set fileIn = Nothing
	Set fs = Nothing
	Exit Sub
End If

SizeOfFile = fileIn.LOF
If SizeOfFile < 1 Then
	fileIn.Close
	Set fileIn = Nothing
	Set fs = Nothing
	Exit Sub
End If

field = CStr(fileIn.InputB(SizeOfFile))
fileIn.Close
Set fileIn = Nothing

Set fileOut = CreateObject("FileCtl.file")
Err.Clear
fileOut.Open OutPath, 2, 1
If Err.Number <> 0 Then
	Err.Clear
	Set fileOut = Nothing
	Set fs = Nothing
	Exit Sub
End If

fileOut.LinePrint "$Header"
lines = Split(field, vbCrLf)
copied = 0

For i = 1 To UBound(lines)
	line = Replace(lines(i), Chr(34), "")
	If Len(line) > 0 Then
		parts = Split(line, ",")
		If UBound(parts) >= 1 Then
			rowTime = parts(1)
			okTime = True
			If useTime Then
				okTime = False
				If IsDate(rowTime) Then
					If DateDiff("s", stime, CDate(rowTime)) >= 0 And DateDiff("s", CDate(rowTime), etime) >= 0 Then
						okTime = True
					End If
				End If
			End If
			If okTime Then
				fileOut.LinePrint lines(i)
				copied = copied + 1
			End If
		End If
	End If
Next

fileOut.Close
Set fileOut = Nothing
Set fs = Nothing
"@
}

$transferCode = @'
Dim fs
Dim srcRoot
Dim dstRoot
Dim dstBase
Dim ts
Dim dirs(999)
Dim rels(999)
Dim head
Dim tail
Dim cur
Dim rel
Dim dst
Dim item
Dim copied
Dim errors

srcRoot = "\Storage Card USB"
dstBase = "\\192.168.10.50\Shared-A"
ts = Year(Now) & Right("0" & Month(Now), 2) & Right("0" & Day(Now), 2) & "_" & Right("0" & Hour(Now), 2) & Right("0" & Minute(Now), 2) & Right("0" & Second(Now), 2)
dstRoot = dstBase & "\StorageCardUSB_" & ts

Set fs = CreateObject("FileCtl.FileSystem")
On Error Resume Next
fs.MkDir dstRoot
If Err.Number <> 0 Then
	Err.Clear
	Set fs = Nothing
	Exit Sub
End If

head = 0
tail = 0
dirs(0) = srcRoot
rels(0) = ""
copied = 0
errors = 0

Do While head <= tail
	cur = dirs(head)
	rel = rels(head)
	head = head + 1

	If rel = "" Then
		dst = dstRoot
	Else
		dst = dstRoot & "\" & rel
		fs.MkDir dst
		Err.Clear
	End If

	item = fs.Dir(cur & "\*.*")
	Do While item <> ""
		fs.FileCopy cur & "\" & item, dst & "\" & item
		If Err.Number = 0 Then
			copied = copied + 1
		Else
			errors = errors + 1
			Err.Clear
		End If
		item = fs.Dir()
	Loop

	item = fs.Dir(cur & "\*.*", 16)
	Do While item <> ""
		If item <> "." And item <> ".." Then
			If tail < 998 Then
				tail = tail + 1
				dirs(tail) = cur & "\" & item
				If rel = "" Then
					rels(tail) = item
				Else
					rels(tail) = rel & "\" & item
				End If
			End If
		End If
		item = fs.Dir()
	Loop
Loop

On Error GoTo 0
Set fs = Nothing
'@

Save-VbScriptXml -Name 'AutoCSV_ExportCSV_DATA1' -Code (New-CsvExportCode -SourcePath '\Storage Card USB\AutoCSV\DATA1_CSV\DATA1_Query.csv' -Prefix 'DATA1' -Header 'Tag,Time,Value')
Save-VbScriptXml -Name 'AutoCSV_ExportCSV_Audit' -Code (New-CsvExportCode -SourcePath '\Storage Card USB\AutoCSV\Audit_CSV\Audit_Query.csv' -Prefix 'Audit' -Header 'No,Time,User,Object,Description')
Save-VbScriptXml -Name 'AutoCSV_ExportCSV_Alarm' -Code (New-CsvExportCode -SourcePath '\Storage Card USB\AutoCSV\Alarm_CSV\Alarm_Query.csv' -Prefix 'Alarm' -Header 'No,Time,Source,Object,Description')
Save-VbScriptXml -Name 'AutoCSV_TransferUSB_All' -Code $transferCode

function Set-ButtonText {
    param($Button, [string]$Text)
    foreach ($name in @('TextOff','TextOn')) {
        $nodes = @($Button.SelectNodes("ObjectList/MultilingualText[@CompositionName='$name']/ObjectList/MultilingualTextItem/AttributeList/Text/body/p"))
        foreach ($n in $nodes) { $n.InnerText = $Text }
    }
}

function Set-ButtonEvent {
    param($Doc, $Button, [string]$ActionName, [string]$ActionType)
    $list = $Button.SelectSingleNode('ObjectList/Hmi.Event.Event/ObjectList/Hmi.Event.FunctionListEventHandler/ObjectList')
    if (-not $list) { throw 'Button event handler not found' }
    $list.RemoveAll()
    $entry = $Doc.CreateElement('Hmi.Event.FunctionListEntry')
    $entry.SetAttribute('ID', 'TMP1')
    $entry.SetAttribute('CompositionName', 'FunctionListEntries')
    $attrs = $Doc.CreateElement('AttributeList')
    $name = $Doc.CreateElement('Name')
    $name.InnerText = $ActionName
    $type = $Doc.CreateElement('Type')
    $type.InnerText = $ActionType
    [void]$attrs.AppendChild($name)
    [void]$attrs.AppendChild($type)
    [void]$entry.AppendChild($attrs)
    [void]$list.AppendChild($entry)
}

function Reassign-Ids {
    param($Node, [string]$Prefix)
    $all = @()
    if ($Node.Attributes['ID']) { $all += $Node }
    $all += @($Node.SelectNodes('.//*[@ID]'))
    $i = 1
    foreach ($n in $all) {
        $n.SetAttribute('ID', ("{0}{1:X}" -f $Prefix, $i))
        $i++
    }
}

function Add-ButtonsToScreen {
    param([string]$ScreenFile, [string]$ScreenPrefix, [string]$CsvScript)

    [xml]$doc = Get-Content -LiteralPath $ScreenFile -Raw -Encoding UTF8
    $layer = $doc.SelectSingleNode('//Hmi.Screen.ScreenLayer[AttributeList/Index="0"]/ObjectList')
    if (-not $layer) { throw "Layer not found: $ScreenFile" }
    $template = $doc.SelectSingleNode('//Hmi.Screen.Button[.//Hmi.Event.FunctionListEntry/AttributeList/Name[contains(text(),"ReadFile_AutoCSV")]]')
    if (-not $template) { throw "Button template not found: $ScreenFile" }

    $old = @($doc.SelectNodes("//Hmi.Screen.Button[starts-with(AttributeList/ObjectName,'${ScreenPrefix}_AutoCSV_Action_')]"))
    foreach ($b in $old) { [void]$b.ParentNode.RemoveChild($b) }

    $textCsv = (-join ([char[]](0x5BFC,0x51FA))) + 'CSV'
    $textPdf = (-join ([char[]](0x5BFC,0x51FA))) + 'PDF'
    $textPrint = -join ([char[]](0x6253,0x5370,0x67E5,0x8BE2))
    $textSend = (-join ([char[]](0x4F20,0x9001))) + 'U' + (-join ([char[]](0x76D8)))

    $defs = @(
        @{Text=$textCsv; Left='500'; Action=$CsvScript; Type='VBScript'; Suffix='C'},
        @{Text=$textPdf; Left='630'; Action='PrintScreen'; Type='SystemFunction'; Suffix='D'},
        @{Text=$textPrint; Left='760'; Action='PrintScreen'; Type='SystemFunction'; Suffix='P'},
        @{Text=$textSend; Left='890'; Action='AutoCSV_TransferUSB_All'; Type='VBScript'; Suffix='S'}
    )

    foreach ($d in $defs) {
        $btn = $template.CloneNode($true)
        Reassign-Ids -Node $btn -Prefix ("{0}{1}" -f $ScreenPrefix.Replace('C','E'), $d.Suffix)
        $btn.SelectSingleNode('AttributeList/ObjectName').InnerText = "${ScreenPrefix}_AutoCSV_Action_$($d.Suffix)"
        $btn.SelectSingleNode('AttributeList/Left').InnerText = $d.Left
        $btn.SelectSingleNode('AttributeList/Top').InnerText = '660'
        $btn.SelectSingleNode('AttributeList/Width').InnerText = '120'
        $btn.SelectSingleNode('AttributeList/Height').InnerText = '36'
        Set-ButtonText -Button $btn -Text $d.Text
        Set-ButtonEvent -Doc $doc -Button $btn -ActionName $d.Action -ActionType $d.Type
        Reassign-Ids -Node $btn -Prefix ("{0}{1}" -f $ScreenPrefix.Replace('C','E'), $d.Suffix)
        [void]$layer.AppendChild($btn)
    }

    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $writer = [System.Xml.XmlWriter]::Create($ScreenFile, $settings)
    try { $doc.Save($writer) } finally { $writer.Close() }

    [pscustomobject]@{
        Screen = $ScreenPrefix
        File = Split-Path $ScreenFile -Leaf
        ActionButtons = @($doc.SelectNodes("//Hmi.Screen.Button[starts-with(AttributeList/ObjectName,'${ScreenPrefix}_AutoCSV_Action_')]")).Count
    }
}

$c7 = Get-ChildItem -LiteralPath $screenDir -Filter 'screen_C7_*.xml' | Select-Object -First 1
$c8 = Get-ChildItem -LiteralPath $screenDir -Filter 'screen_C8_*.xml' | Select-Object -First 1
$c9 = Get-ChildItem -LiteralPath $screenDir -Filter 'screen_C9_*.xml' | Select-Object -First 1
Add-ButtonsToScreen -ScreenFile $c7.FullName -ScreenPrefix 'C7' -CsvScript 'AutoCSV_ExportCSV_DATA1'
Add-ButtonsToScreen -ScreenFile $c8.FullName -ScreenPrefix 'C8' -CsvScript 'AutoCSV_ExportCSV_Audit'
Add-ButtonsToScreen -ScreenFile $c9.FullName -ScreenPrefix 'C9' -CsvScript 'AutoCSV_ExportCSV_Alarm'
