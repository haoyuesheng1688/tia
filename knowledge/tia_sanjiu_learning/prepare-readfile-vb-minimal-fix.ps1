param(
    [string]$SourceDir = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\current_vb_export_20260514\exports\vbscripts",
    [string]$OutputDir = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\current_vb_minimal_fix_20260514\imports"
)

$ErrorActionPreference = "Stop"
New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null

function Set-VbCode {
    param(
        [string]$SourceFile,
        [string]$OutputFile,
        [string]$Code
    )

    [xml]$xml = Get-Content -LiteralPath $SourceFile -Raw -Encoding UTF8
    $node = $xml.SelectSingleNode("//Code")
    if (-not $node) { throw "Code node not found: $SourceFile" }
    $node.InnerText = $Code.Trim()
    $xml.Save($OutputFile)
}

$auditXml = Join-Path $SourceDir "vbscript_ReadFile_Audit.xml"
[xml]$auditDoc = Get-Content -LiteralPath $auditXml -Raw -Encoding UTF8
$auditCode = $auditDoc.SelectSingleNode("//Code").InnerText

$auditLines = New-Object System.Collections.Generic.List[string]
$sourceLines = $auditCode -split "`r?`n"
$inAuditNoData = $false
for ($idx = 0; $idx -lt $sourceLines.Count; $idx++) {
    if ($sourceLines[$idx].Trim() -eq 'If Lines <1 Then') {
        $inAuditNoData = $true
    }
    if ($inAuditNoData -and $sourceLines[$idx].Trim() -eq 'Exit Sub') {
        $auditLines.Add('	For j = 1 To 15')
        $auditLines.Add('		SmartTags("Audit_编号" & j )=""')
        $auditLines.Add('		SmartTags("Audit_时间" & j )=""')
        $auditLines.Add('		SmartTags("Audit_用户" & j )=""')
        $auditLines.Add('		SmartTags("Audit_对象" & j )=""')
        $auditLines.Add('		SmartTags("Audit_描述" & j )=""')
        $auditLines.Add('	Next')
        $auditLines.Add('	fs.Close')
        $auditLines.Add('	Set fs = Nothing')
        $inAuditNoData = $false
    }
    $auditLines.Add($sourceLines[$idx])
}
$auditCode = $auditLines -join "`r`n"

Set-VbCode `
    -SourceFile $auditXml `
    -OutputFile (Join-Path $OutputDir "vbscript_ReadFile_Audit.xml") `
    -Code $auditCode

$dataXml = Join-Path $SourceDir "vbscript_ReadFile_DATA1.xml"
[xml]$dataDoc = Get-Content -LiteralPath $dataXml -Raw -Encoding UTF8
$dataCode = $dataDoc.SelectSingleNode("//Code").InnerText

$runOld = @'
If SmartTags("VBS_Run")=1 Then
	'Exit Sub
Else
	SmartTags("VBS_Run")=1
End If
'@
$runNew = @'
If SmartTags("VBS_Run")=1 Then
	Exit Sub
Else
	SmartTags("VBS_Run")=1
End If
'@
$dataCode = $dataCode.Replace($runOld.Trim(), $runNew.Trim())

$dataCode = $dataCode.Replace("If startLines+i < Find1 Then", "If startLines+i <= Find1 Then")

$dataLines = New-Object System.Collections.Generic.List[string]
$sourceLines = $dataCode -split "`r?`n"
$inDataNoData = $false
$inDataNoMatch = $false
for ($idx = 0; $idx -lt $sourceLines.Count; $idx++) {
    if ($sourceLines[$idx].Trim() -eq 'If Lines <1 Then') {
        $inDataNoData = $true
    }
    if ($sourceLines[$idx].Trim() -eq 'If Find1 <1 Then') {
        $inDataNoMatch = $true
    }
    if (($inDataNoData -or $inDataNoMatch) -and $sourceLines[$idx].Trim() -eq 'Exit Sub') {
        $dataLines.Add('	SmartTags("VBS_Run")=0')
        $dataLines.Add('	fs.Close')
        $dataLines.Add('	Set fs = Nothing')
        $inDataNoData = $false
        $inDataNoMatch = $false
    }
    $dataLines.Add($sourceLines[$idx])
}
$dataCode = $dataLines -join "`r`n"

Set-VbCode `
    -SourceFile $dataXml `
    -OutputFile (Join-Path $OutputDir "vbscript_ReadFile_DATA1.xml") `
    -Code $dataCode

"IMPORT_DIR=$OutputDir"
