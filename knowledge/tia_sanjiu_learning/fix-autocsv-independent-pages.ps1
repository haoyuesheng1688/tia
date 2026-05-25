param(
    [string]$OutputRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517",
    [string]$AuditTagTemplate = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\pre_export\exports\tag_tables\tagtable_操作日志.xml"
)

$ErrorActionPreference = "Stop"
$tagDir = Join-Path $OutputRoot "imports\tag_tables"
$scriptDir = Join-Path $OutputRoot "imports\vbscripts"
$screenDir = Join-Path $OutputRoot "imports\screens"
New-Item -ItemType Directory -Force -Path $tagDir | Out-Null

[xml]$src = Get-Content -LiteralPath $AuditTagTemplate -Raw -Encoding UTF8
$doc = New-Object System.Xml.XmlDocument
$doc.LoadXml($src.OuterXml)
$doc.SelectSingleNode("//Hmi.Tag.TagTable/AttributeList/Name").InnerText = "AutoCSV分页"

$objectList = $doc.SelectSingleNode("//Hmi.Tag.TagTable/ObjectList")
$allTags = @($doc.SelectNodes("//Hmi.Tag.Tag"))
$keepNames = @("日志当前页数", "日志总页数")
foreach ($tag in $allTags) {
    $name = $tag.SelectSingleNode("AttributeList/Name").InnerText
    if ($keepNames -notcontains $name) {
        [void]$tag.ParentNode.RemoveChild($tag)
    }
}

$currentTag = $doc.SelectSingleNode("//Hmi.Tag.Tag[AttributeList/Name='日志当前页数']")
$totalTag = $doc.SelectSingleNode("//Hmi.Tag.Tag[AttributeList/Name='日志总页数']")
$templates = @(
    @($currentTag, "Audit_当前页数"),
    @($totalTag, "Audit_总页数"),
    @($currentTag, "Alarm_当前页数"),
    @($totalTag, "Alarm_总页数")
)

while ($objectList.HasChildNodes) {
    [void]$objectList.RemoveChild($objectList.FirstChild)
}

$id = 1
foreach ($item in $templates) {
    $node = $item[0].CloneNode($true)
    $node.SetAttribute("ID", ("P{0}" -f $id))
    $node.SelectSingleNode("AttributeList/Name").InnerText = $item[1]
    $nested = $node.SelectNodes(".//*[@ID]")
    foreach ($n in $nested) {
        $id += 1
        $n.SetAttribute("ID", ("P{0}" -f $id))
    }
    [void]$objectList.AppendChild($node)
    $id += 1
}

$tagOut = Join-Path $tagDir "tagtable_AutoCSV分页.xml"
$doc.Save($tagOut)

$replacements = @(
    @((Join-Path $scriptDir "vbscript_ReadFile_AutoCSV_Audit.xml"), "日志当前页数", "Audit_当前页数"),
    @((Join-Path $scriptDir "vbscript_ReadFile_AutoCSV_Audit.xml"), "日志总页数", "Audit_总页数"),
    @((Join-Path $scriptDir "vbscript_ReadFile_AutoCSV_Alarm.xml"), "日志当前页数", "Alarm_当前页数"),
    @((Join-Path $scriptDir "vbscript_ReadFile_AutoCSV_Alarm.xml"), "日志总页数", "Alarm_总页数"),
    @((Join-Path $screenDir "screen_C8_AutoCSV操作日志.xml"), "日志当前页数", "Audit_当前页数"),
    @((Join-Path $screenDir "screen_C8_AutoCSV操作日志.xml"), "日志总页数", "Audit_总页数"),
    @((Join-Path $screenDir "screen_C9_AutoCSV报警记录.xml"), "日志当前页数", "Alarm_当前页数"),
    @((Join-Path $screenDir "screen_C9_AutoCSV报警记录.xml"), "日志总页数", "Alarm_总页数")
)

foreach ($r in $replacements) {
    $path = $r[0]
    $text = Get-Content -LiteralPath $path -Raw -Encoding UTF8
    $text = $text.Replace($r[1], $r[2])
    Set-Content -LiteralPath $path -Value $text -Encoding UTF8
}

"TAG_TABLE=$tagOut"
"UPDATED=ReadFile_AutoCSV_Audit uses Audit page tags"
"UPDATED=ReadFile_AutoCSV_Alarm uses Alarm page tags"
"UPDATED=C8 uses Audit page tags"
"UPDATED=C9 uses Alarm page tags"

