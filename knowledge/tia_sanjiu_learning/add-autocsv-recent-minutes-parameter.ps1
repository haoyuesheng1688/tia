param(
    [string]$WorkRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517",
    [string]$OutputName = "imports_recent_minutes"
)

$ErrorActionPreference = "Stop"

$workspaceRoot = "D:\skills\codex\Tia"
$resolvedWorkRoot = (Resolve-Path -LiteralPath $WorkRoot).Path
if (-not $resolvedWorkRoot.StartsWith($workspaceRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "Refusing to write outside workspace: $resolvedWorkRoot"
}

$importRoot = Join-Path $resolvedWorkRoot $OutputName
$screenDir = Join-Path $importRoot "screens"
$tagDir = Join-Path $importRoot "tag_tables"
$vbDir = Join-Path $importRoot "vbscripts"

if (Test-Path -LiteralPath $importRoot) {
    $resolvedImportRoot = (Resolve-Path -LiteralPath $importRoot).Path
    if (-not $resolvedImportRoot.StartsWith($resolvedWorkRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Refusing to clear unexpected path: $resolvedImportRoot"
    }
    Remove-Item -LiteralPath $importRoot -Recurse -Force
}
New-Item -ItemType Directory -Force -Path $screenDir, $tagDir, $vbDir | Out-Null

$screenSources = @{
    "screen_C7_AutoCSV查询.xml" = Join-Path $resolvedWorkRoot "verify_current_autocsv_pages_before_minutes\exports\screens\screen_C7_AutoCSV查询.xml"
    "screen_C8_AutoCSV操作日志.xml" = Join-Path $resolvedWorkRoot "verify_current_c8_runtime_issue\exports\screens\screen_C8_AutoCSV操作日志.xml"
    "screen_C9_AutoCSV报警记录.xml" = Join-Path $resolvedWorkRoot "verify_current_c9_before_minutes\exports\screens\screen_C9_AutoCSV报警记录.xml"
}

foreach ($entry in $screenSources.GetEnumerator()) {
    if (-not (Test-Path -LiteralPath $entry.Value)) { throw "Missing screen export: $($entry.Value)" }
    Copy-Item -LiteralPath $entry.Value -Destination (Join-Path $screenDir $entry.Key) -Force
}

$tagSource = Join-Path $resolvedWorkRoot "verify_current_c8_runtime_issue\exports\tag_tables\tagtable_AutoCSV分页.xml"
if (-not (Test-Path -LiteralPath $tagSource)) {
    $tagSource = Join-Path $resolvedWorkRoot "verify_current_autocsv_pages_before_minutes\exports\tag_tables\tagtable_AutoCSV分页.xml"
}
if (-not (Test-Path -LiteralPath $tagSource)) { throw "Missing AutoCSV tag table export" }
Copy-Item -LiteralPath $tagSource -Destination (Join-Path $tagDir "tagtable_AutoCSV分页.xml") -Force

$vbSourceDir = Join-Path $resolvedWorkRoot "export_current_vbscripts_for_minutes\exports\vbscripts"
if (-not (Test-Path -LiteralPath $vbSourceDir)) {
    $vbSourceDir = Join-Path $resolvedWorkRoot "imports\vbscripts"
}
foreach ($name in "vbscript_ReadFile_AutoCSV_DATA1.xml","vbscript_ReadFile_AutoCSV_Audit.xml","vbscript_ReadFile_AutoCSV_Alarm.xml") {
    $src = Join-Path $vbSourceDir $name
    if (-not (Test-Path -LiteralPath $src)) { throw "Missing VBScript import source: $src" }
    Copy-Item -LiteralPath $src -Destination (Join-Path $vbDir $name) -Force
}

function Save-XmlUtf8 {
    param([xml]$Xml, [string]$Path)
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $writer = [System.Xml.XmlWriter]::Create($Path, $settings)
    try { $Xml.Save($writer) } finally { $writer.Close() }
}

function Get-MaxHexId {
    param([xml]$Xml)
    $max = 0
    foreach ($attr in $Xml.SelectNodes("//@ID")) {
        $value = 0
        if ([int]::TryParse($attr.Value, [System.Globalization.NumberStyles]::HexNumber, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$value)) {
            if ($value -gt $max) { $max = $value }
        }
    }
    return $max
}

function Set-NewIds {
    param([System.Xml.XmlNode]$Node, [ref]$NextId)
    if ($Node.Attributes -and $Node.Attributes["ID"]) {
        $Node.Attributes["ID"].Value = "{0:X}" -f $NextId.Value
        $NextId.Value++
    }
    foreach ($child in $Node.ChildNodes) {
        Set-NewIds -Node $child -NextId $NextId
    }
}

function Set-ChildText {
    param([System.Xml.XmlNode]$Node, [string]$Name, [string]$Value)
    $child = $Node.SelectSingleNode(".//*[local-name()='$Name']")
    if ($child) { $child.InnerText = $Value }
}

function Set-TagNameInItem {
    param([System.Xml.XmlNode]$Item, [string]$TagName)
    $tagNameNode = $Item.SelectSingleNode(".//*[local-name()='Tag']/*[local-name()='Name']")
    if (-not $tagNameNode) { throw "Cannot find linked tag node in cloned IOField" }
    $tagNameNode.InnerText = $TagName
}

function Set-AllTexts {
    param([System.Xml.XmlNode]$Item, [string]$Text)
    foreach ($textNode in $Item.SelectNodes(".//*[local-name()='Text']")) {
        $textNode.InnerXml = "<body><p>$Text</p></body>"
    }
}

function Patch-TagTable {
    param([string]$Path)
    [xml]$xml = Get-Content -LiteralPath $Path -Raw
    if ($xml.SelectSingleNode("//*[local-name()='Name' and text()='AutoCSV_查询分钟数']")) {
        Save-XmlUtf8 -Xml $xml -Path $Path
        return
    }

    $nameNode = $xml.SelectSingleNode("//*[local-name()='Name' and text()='Audit_当前页数']")
    if (-not $nameNode) { throw "Cannot find template tag Audit_当前页数" }
    $tagNode = $nameNode.ParentNode.ParentNode
    $tagParent = $tagNode.ParentNode
    $clone = $tagNode.CloneNode($true)
    $next = [ref]((Get-MaxHexId -Xml $xml) + 1)
    Set-NewIds -Node $clone -NextId $next

    $clone.SelectSingleNode(".//*[local-name()='AttributeList']/*[local-name()='Name']").InnerText = "AutoCSV_查询分钟数"
    $start = $clone.SelectSingleNode(".//*[local-name()='StartValue']")
    if ($start) { $start.InnerText = "30" }
    $tagParent.AppendChild($clone) | Out-Null
    Save-XmlUtf8 -Xml $xml -Path $Path
}

function Patch-Screen {
    param(
        [string]$Path,
        [string]$Prefix
    )

    [xml]$xml = Get-Content -LiteralPath $Path -Raw
    if ($xml.SelectSingleNode("//*[local-name()='Tag']/*[local-name()='Name' and text()='AutoCSV_查询分钟数']")) {
        Save-XmlUtf8 -Xml $xml -Path $Path
        return
    }

    $startLabel = $xml.SelectSingleNode("//*[local-name()='Hmi.Screen.TextField'][.//*[local-name()='Text' and contains(., '开始时间')]]")
    $startIo = $xml.SelectSingleNode("//*[local-name()='Hmi.Screen.IOField'][.//*[local-name()='Tag']/*[local-name()='Name' and text()='开始时间']]")
    if (-not $startLabel -or -not $startIo) { throw "Cannot find start time controls in $Path" }

    $labelClone = $startLabel.CloneNode($true)
    $ioClone = $startIo.CloneNode($true)
    $next = [ref]((Get-MaxHexId -Xml $xml) + 1)
    Set-NewIds -Node $labelClone -NextId $next
    Set-NewIds -Node $ioClone -NextId $next

    Set-AllTexts -Item $labelClone -Text "最近分钟"
    Set-ChildText -Node $labelClone -Name "ObjectName" -Value "${Prefix}_QueryMinutes_Label"
    Set-ChildText -Node $ioClone -Name "ObjectName" -Value "${Prefix}_QueryMinutes_Input"
    Set-TagNameInItem -Item $ioClone -TagName "AutoCSV_查询分钟数"

    $startLeft = [int]$startLabel.SelectSingleNode(".//*[local-name()='Left']").InnerText
    $labelTop = [int]$startLabel.SelectSingleNode(".//*[local-name()='Top']").InnerText
    $ioTop = [int]$startIo.SelectSingleNode(".//*[local-name()='Top']").InnerText
    $labelLeft = [Math]::Max(20, $startLeft - 185)
    $ioLeft = [Math]::Max(20, $startLeft - 95)

    Set-ChildText -Node $labelClone -Name "Left" -Value ([string]$labelLeft)
    Set-ChildText -Node $labelClone -Name "Top" -Value ([string]$labelTop)
    Set-ChildText -Node $labelClone -Name "Width" -Value "86"
    Set-ChildText -Node $ioClone -Name "Left" -Value ([string]$ioLeft)
    Set-ChildText -Node $ioClone -Name "Top" -Value ([string]$ioTop)
    Set-ChildText -Node $ioClone -Name "Width" -Value "70"
    Set-ChildText -Node $ioClone -Name "DataFormat" -Value "Decimal"
    Set-ChildText -Node $ioClone -Name "FieldLength" -Value "3"
    Set-ChildText -Node $ioClone -Name "FormatPattern" -Value "999"
    Set-ChildText -Node $ioClone -Name "HorizontalAlignment" -Value "Center"
    Set-ChildText -Node $ioClone -Name "Mode" -Value "InOutput"
    Set-ChildText -Node $ioClone -Name "TabIndex" -Value "8"

    $parent = $startLabel.ParentNode
    $parent.InsertBefore($labelClone, $startLabel) | Out-Null
    $parent.InsertBefore($ioClone, $startLabel) | Out-Null
    Save-XmlUtf8 -Xml $xml -Path $Path
}

function Patch-VBScript {
    param([string]$Path)
    [xml]$xml = Get-Content -LiteralPath $Path -Raw
    $codeNode = $xml.SelectSingleNode("//*[local-name()='Code']")
    if (-not $codeNode) { throw "Cannot find Code node: $Path" }
    $code = $codeNode.InnerText

    if ($code -notmatch '(?m)^\s*Dim\s+QueryMinutes\s*$') {
        $code = [regex]::Replace($code, '(?m)^(\s*Dim\s+.*stime.*(?:\r?\n))', "`$1Dim QueryMinutes`r`n", 1)
    }

    $recentBlock = @'
QueryMinutes = SmartTags("AutoCSV_查询分钟数")
If QueryMinutes < 1 Then QueryMinutes = 30
SmartTags("AutoCSV_查询分钟数") = QueryMinutes
etime = Now
stime = DateAdd("n", -QueryMinutes, etime)
SmartTags("结束时间") = etime
SmartTags("开始时间") = stime
SmartTags("启用时间段搜索") = True
'@

    $pattern = '(?s)If\s+SmartTags\("开始时间"\)\s*<\s*SmartTags\("结束时间"\)\s*Then\s*\r?\n\s*stime\s*=\s*SmartTags\("开始时间"\)\s*\r?\n\s*etime\s*=\s*SmartTags\("结束时间"\)\s*\r?\n\s*Else\s*\r?\n\s*(?:etime\s*=\s*SmartTags\("开始时间"\)\s*\r?\n\s*stime\s*=\s*SmartTags\("结束时间"\)|stime\s*=\s*SmartTags\("结束时间"\)\s*\r?\n\s*etime\s*=\s*SmartTags\("开始时间"\))\s*\r?\n\s*End\s+If'
    if ($code -notmatch $pattern) {
        throw "Cannot find start/end time block in $Path"
    }
    $code = [regex]::Replace($code, $pattern, $recentBlock, 1)

    $codeNode.InnerText = $code
    Save-XmlUtf8 -Xml $xml -Path $Path
}

Patch-TagTable -Path (Join-Path $tagDir "tagtable_AutoCSV分页.xml")

Patch-Screen -Path (Join-Path $screenDir "screen_C7_AutoCSV查询.xml") -Prefix "C7"
Patch-Screen -Path (Join-Path $screenDir "screen_C8_AutoCSV操作日志.xml") -Prefix "C8"
Patch-Screen -Path (Join-Path $screenDir "screen_C9_AutoCSV报警记录.xml") -Prefix "C9"

foreach ($name in "vbscript_ReadFile_AutoCSV_DATA1.xml","vbscript_ReadFile_AutoCSV_Audit.xml","vbscript_ReadFile_AutoCSV_Alarm.xml") {
    Patch-VBScript -Path (Join-Path $vbDir $name)
}

[pscustomobject]@{
    ImportRoot = $importRoot
    Screens = $screenDir
    TagTables = $tagDir
    VBScripts = $vbDir
}
