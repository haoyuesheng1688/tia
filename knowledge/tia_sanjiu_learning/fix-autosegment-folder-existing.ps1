$ErrorActionPreference = 'Stop'

$root = 'D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517'
$scriptPath = Join-Path $root 'imports\vbscripts\vbscript_AutoSegment_CSV.xml'

[xml]$doc = Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8
$codeNode = $doc.SelectSingleNode('//Hmi.RuntimeScripting.VBScript/AttributeList/Code')
$code = $codeNode.InnerText

$old = @'
' Create folders. FileCtl.FileSystem is used for folder operations in TP Comfort Runtime.
Dim fso
Set fso = CreateObject("FileCtl.FileSystem")
fso.MkDir BasePath
fso.MkDir DataDir
fso.MkDir AuditDir
fso.MkDir AlarmDir
fso.MkDir MarkerDir
Set fso = Nothing
'@

$new = @'
' Create folders. Existing folders are normal on the USB card.
Dim fso
Set fso = CreateObject("FileCtl.FileSystem")
On Error Resume Next
fso.MkDir BasePath
Err.Clear
fso.MkDir DataDir
Err.Clear
fso.MkDir AuditDir
Err.Clear
fso.MkDir AlarmDir
Err.Clear
fso.MkDir MarkerDir
Err.Clear
On Error GoTo 0
Set fso = Nothing
'@

if (-not $code.Contains($old)) {
    throw 'Expected MkDir block was not found.'
}

$codeNode.InnerText = $code.Replace($old, $new)

$settings = New-Object System.Xml.XmlWriterSettings
$settings.Indent = $true
$settings.Encoding = New-Object System.Text.UTF8Encoding($false)
$writer = [System.Xml.XmlWriter]::Create($scriptPath, $settings)
try { $doc.Save($writer) } finally { $writer.Close() }

"UPDATED=$scriptPath"
