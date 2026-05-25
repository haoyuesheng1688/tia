param(
    [string]$SourceRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\export_before_button_reminders_20260519_c\exports",
    [string]$ImportRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports_button_reminders_20260519"
)

$ErrorActionPreference = "Stop"

function Save-XmlUtf8 {
    param([xml]$Xml, [string]$Path)
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $settings.Indent = $true
    $settings.NewLineChars = "`r`n"
    $writer = [System.Xml.XmlWriter]::Create($Path, $settings)
    try { $Xml.Save($writer) } finally { $writer.Close() }
}

function Get-CodeNode {
    param([xml]$Xml)
    $node = $Xml.SelectSingleNode("//*[local-name()='Code']")
    if (-not $node) { throw "Code node not found." }
    return $node
}

function Add-CsvReminder {
    param(
        [string]$SourceFile,
        [string]$DestFile,
        [string]$StatusTag
    )

    [xml]$xml = Get-Content -LiteralPath $SourceFile -Raw -Encoding UTF8
    $codeNode = Get-CodeNode -Xml $xml
    $code = $codeNode.InnerText

    if ($code -notmatch "(?m)^Dim msg$") {
        $code = $code -replace "(?m)^Dim SizeOfFile\s*$", "Dim SizeOfFile`r`nDim msg"
    }

    $startBlock = @"
msg = "导出CSV保存路径: " & OutPath
SmartTags("$StatusTag") = msg
On Error Resume Next
ShowSystemAlarm msg
Err.Clear
On Error GoTo 0
"@

    if ($code -notmatch "导出CSV保存路径") {
        $code = $code -replace '(?m)^(OutPath = OutDir & .+\.csv")\s*$', "`$1`r`n`r`n$startBlock"
    }

    $doneBlock = @"
msg = "CSV导出完成: " & OutPath
SmartTags("$StatusTag") = msg
On Error Resume Next
ShowSystemAlarm msg
Err.Clear
On Error GoTo 0
"@

    if ($code -notmatch "CSV导出完成") {
        $code = $code -replace "(?m)^fileOut\.Close\s*$", "$doneBlock`r`nfileOut.Close"
    }

    $codeNode.InnerText = $code
    Save-XmlUtf8 -Xml $xml -Path $DestFile
}

function Add-TransferReminder {
    param([string]$SourceFile, [string]$DestFile)

    [xml]$xml = Get-Content -LiteralPath $SourceFile -Raw -Encoding UTF8
    $codeNode = Get-CodeNode -Xml $xml
    $code = $codeNode.InnerText

    if ($code -notmatch "(?m)^Dim msg$") {
        $code = $code -replace "(?m)^Dim errors\s*$", "Dim errors`r`nDim msg"
    }

    $startBlock = @"
msg = "传送U盘目标: \Storage Card USB -> \\192.168.10.50\Shared-A"
SmartTags("执行说明") = msg
On Error Resume Next
ShowSystemAlarm msg
Err.Clear
On Error GoTo 0
"@

    if ($code -notmatch "传送U盘目标") {
        $code = $code -replace '(?m)^(dstRoot = dstBase & .+)$', "`$1`r`n`r`n$startBlock"
    }

    $failBlock = @"
	SmartTags("执行说明") = "传送U盘失败: 无法创建 " & dstRoot
	On Error Resume Next
	ShowSystemAlarm SmartTags("执行说明")
	Err.Clear
	On Error GoTo 0
"@

    if ($code -notmatch "传送U盘失败") {
        $code = $code -replace '(?m)^If Err\.Number <> 0 Then\s*\r?\n\tErr\.Clear', "If Err.Number <> 0 Then`r`n$failBlock`r`n`tErr.Clear"
    }

    $doneBlock = @"
msg = "传送U盘完成: " & dstRoot & " 文件=" & copied & " 错误=" & errors
SmartTags("执行说明") = msg
On Error Resume Next
ShowSystemAlarm msg
Err.Clear
On Error GoTo 0
"@

    if ($code -notmatch "传送U盘完成") {
        $code = $code -replace "(?m)^On Error GoTo 0\s*\r?\nSet fs = Nothing", "$doneBlock`r`nOn Error GoTo 0`r`nSet fs = Nothing"
    }

    $codeNode.InnerText = $code
    Save-XmlUtf8 -Xml $xml -Path $DestFile
}

function New-PdfReminderScript {
    param(
        [string]$TemplateFile,
        [string]$DestFile,
        [string]$ScriptName,
        [string]$Prefix,
        [string]$StatusTag
    )

    [xml]$xml = Get-Content -LiteralPath $TemplateFile -Raw -Encoding UTF8
    $codeNode = Get-CodeNode -Xml $xml
    $nameNode = $xml.SelectSingleNode("//*[local-name()='AttributeList']/*[local-name()='Name']")
    if (-not $nameNode) { throw "Name node not found in $TemplateFile" }
    $nameNode.InnerText = $ScriptName
    $codeNode.InnerText = @"
Dim ts
Dim path
Dim msg

ts = Year(Now) & Right("0" & Month(Now), 2) & Right("0" & Day(Now), 2) & "_" & Right("0" & Hour(Now), 2) & Right("0" & Minute(Now), 2) & Right("0" & Second(Now), 2)
path = "\Storage Card USB\UserExport\PDF\$Prefix" & "_QueryExport_" & ts & ".pdf"
msg = "导出PDF保存路径: " & path
SmartTags("$StatusTag") = msg
On Error Resume Next
ShowSystemAlarm msg
Err.Clear
On Error GoTo 0
"@
    Save-XmlUtf8 -Xml $xml -Path $DestFile
}

function Add-PdfReminderToScreen {
    param(
        [string]$SourceFile,
        [string]$DestFile,
        [string]$ScriptName,
        [string]$EntryId
    )

    [xml]$xml = Get-Content -LiteralPath $SourceFile -Raw -Encoding UTF8
    $entries = $xml.SelectNodes("//*[local-name()='Hmi.Event.FunctionListEntry']")
    $target = $null
    foreach ($entry in $entries) {
        $name = $entry.SelectSingleNode("./*[local-name()='AttributeList']/*[local-name()='Name']")
        $type = $entry.SelectSingleNode("./*[local-name()='AttributeList']/*[local-name()='Type']")
        if ($name -and $type -and $name.InnerText -eq "PrintScreen" -and $type.InnerText -eq "SystemFunction") {
            $target = $entry
            break
        }
    }
    if (-not $target) { throw "First PrintScreen entry not found in $SourceFile" }

    $already = $false
    foreach ($entry in $entries) {
        $name = $entry.SelectSingleNode("./*[local-name()='AttributeList']/*[local-name()='Name']")
        if ($name -and $name.InnerText -eq $ScriptName) { $already = $true; break }
    }
    if (-not $already) {
        $new = $target.Clone()
        $new.SetAttribute("ID", $EntryId)
        $new.SelectSingleNode("./*[local-name()='AttributeList']/*[local-name()='Name']").InnerText = $ScriptName
        $new.SelectSingleNode("./*[local-name()='AttributeList']/*[local-name()='Type']").InnerText = "VBScript"
        [void]$target.ParentNode.InsertBefore($new, $target)
    }

    Save-XmlUtf8 -Xml $xml -Path $DestFile
}

$vbSrc = Join-Path $SourceRoot "vbscripts"
$screenSrc = Join-Path $SourceRoot "screens"
$vbDst = Join-Path $ImportRoot "vbscripts"
$screenDst = Join-Path $ImportRoot "screens"
$tagDst = Join-Path $ImportRoot "tag_tables"
New-Item -ItemType Directory -Force -Path $vbDst, $screenDst, $tagDst | Out-Null

Add-CsvReminder -SourceFile (Join-Path $vbSrc "vbscript_AutoCSV_ExportCSV_DATA1.xml") -DestFile (Join-Path $vbDst "vbscript_AutoCSV_ExportCSV_DATA1.xml") -StatusTag "data_执行说明"
Add-CsvReminder -SourceFile (Join-Path $vbSrc "vbscript_AutoCSV_ExportCSV_Audit.xml") -DestFile (Join-Path $vbDst "vbscript_AutoCSV_ExportCSV_Audit.xml") -StatusTag "执行说明"
Add-CsvReminder -SourceFile (Join-Path $vbSrc "vbscript_AutoCSV_ExportCSV_Alarm.xml") -DestFile (Join-Path $vbDst "vbscript_AutoCSV_ExportCSV_Alarm.xml") -StatusTag "执行说明"
Add-TransferReminder -SourceFile (Join-Path $vbSrc "vbscript_AutoCSV_TransferUSB_All.xml") -DestFile (Join-Path $vbDst "vbscript_AutoCSV_TransferUSB_All.xml")

$template = Join-Path $vbSrc "vbscript_AutoCSV_ExportCSV_Audit.xml"
New-PdfReminderScript -TemplateFile $template -DestFile (Join-Path $vbDst "vbscript_AutoCSV_ShowPDFInfo_DATA1.xml") -ScriptName "AutoCSV_ShowPDFInfo_DATA1" -Prefix "DATA1" -StatusTag "data_执行说明"
New-PdfReminderScript -TemplateFile $template -DestFile (Join-Path $vbDst "vbscript_AutoCSV_ShowPDFInfo_Audit.xml") -ScriptName "AutoCSV_ShowPDFInfo_Audit" -Prefix "Audit" -StatusTag "执行说明"
New-PdfReminderScript -TemplateFile $template -DestFile (Join-Path $vbDst "vbscript_AutoCSV_ShowPDFInfo_Alarm.xml") -ScriptName "AutoCSV_ShowPDFInfo_Alarm" -Prefix "Alarm" -StatusTag "执行说明"

Add-PdfReminderToScreen -SourceFile (Join-Path $screenSrc "screen_C7_AutoCSV查询.xml") -DestFile (Join-Path $screenDst "screen_C7_AutoCSV查询.xml") -ScriptName "AutoCSV_ShowPDFInfo_DATA1" -EntryId "PDFREM_DATA1_20260519"
Add-PdfReminderToScreen -SourceFile (Join-Path $screenSrc "screen_C8_AutoCSV操作日志.xml") -DestFile (Join-Path $screenDst "screen_C8_AutoCSV操作日志.xml") -ScriptName "AutoCSV_ShowPDFInfo_Audit" -EntryId "PDFREM_AUDIT_20260519"
Add-PdfReminderToScreen -SourceFile (Join-Path $screenSrc "screen_C9_AutoCSV报警记录.xml") -DestFile (Join-Path $screenDst "screen_C9_AutoCSV报警记录.xml") -ScriptName "AutoCSV_ShowPDFInfo_Alarm" -EntryId "PDFREM_ALARM_20260519"

Get-ChildItem -LiteralPath $ImportRoot -Recurse -File | ForEach-Object { $_.FullName }

