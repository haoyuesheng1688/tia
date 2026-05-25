param(
    [string]$SourceRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517",
    [string]$ImportRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports_audit_csv_chinese_20260519"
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

$vbDst = Join-Path $ImportRoot "vbscripts"
$screenDst = Join-Path $ImportRoot "screens"
$tagDst = Join-Path $ImportRoot "tag_tables"
New-Item -ItemType Directory -Force -Path $vbDst, $screenDst, $tagDst | Out-Null

$autoSegmentSrc = Join-Path $SourceRoot "export_before_button_reminders_20260519_c\exports\vbscripts\vbscript_AutoSegment_CSV.xml"
$auditExportSrc = Join-Path $SourceRoot "imports_button_reminders_20260519\vbscripts\vbscript_AutoCSV_ExportCSV_Audit.xml"

[xml]$autoXml = Get-Content -LiteralPath $autoSegmentSrc -Raw -Encoding UTF8
$codeNode = Get-CodeNode -Xml $autoXml
$code = $codeNode.InnerText

$code = $code.Replace('queryFile.LinePrint "No,Time,User,Object,Description"', 'queryFile.LinePrint "编号,时间,用户,操作对象,描述"')
$code = $code.Replace('outFile.LinePrint "No,Time,User,Object,Description"', 'outFile.LinePrint "编号,时间,用户,操作对象,描述"')

$mappingPattern = '(?s)\s*If s3 = ".*?" Then s3 = "System".*?s5 = Replace\(s5, ".*?", "SV_PM_SCREEN_NO"\)\s*'
$code = [regex]::Replace($code, $mappingPattern, "`r`n")

$codeNode.InnerText = $code
Save-XmlUtf8 -Xml $autoXml -Path (Join-Path $vbDst "vbscript_AutoSegment_CSV.xml")

[xml]$exportXml = Get-Content -LiteralPath $auditExportSrc -Raw -Encoding UTF8
$exportCodeNode = Get-CodeNode -Xml $exportXml
$exportCode = $exportCodeNode.InnerText

$exportCode = $exportCode.Replace('fileOut.Open OutPath, 2, 1', 'fileOut.Open OutPath, 2, 2')
$exportCode = $exportCode.Replace('fileOut.LinePrint "No,Time,User,Object,Description"', 'fileOut.LinePrint "编号,时间,用户,操作对象,描述"')

$exportCodeNode.InnerText = $exportCode
Save-XmlUtf8 -Xml $exportXml -Path (Join-Path $vbDst "vbscript_AutoCSV_ExportCSV_Audit.xml")

Get-ChildItem -LiteralPath $ImportRoot -Recurse -File | ForEach-Object { $_.FullName }

