param(
    [string]$WorkRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517",
    [string]$OutputName = "imports_autocsv_manual_read_buttons"
)

$ErrorActionPreference = "Stop"

$workspaceRoot = "D:\skills\codex\Tia"
$resolvedWorkRoot = (Resolve-Path -LiteralPath $WorkRoot).Path
if (-not $resolvedWorkRoot.StartsWith($workspaceRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "Refusing to write outside workspace: $resolvedWorkRoot"
}

$importRoot = Join-Path $resolvedWorkRoot $OutputName
if (Test-Path -LiteralPath $importRoot) {
    $resolvedImportRoot = (Resolve-Path -LiteralPath $importRoot).Path
    if (-not $resolvedImportRoot.StartsWith($resolvedWorkRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Refusing to clear unexpected path: $resolvedImportRoot"
    }
    Remove-Item -LiteralPath $importRoot -Recurse -Force
}

$screenDir = Join-Path $importRoot "screens"
New-Item -ItemType Directory -Force -Path $screenDir, (Join-Path $importRoot "vbscripts"), (Join-Path $importRoot "tag_tables") | Out-Null

$sources = @{
    "screen_C7_AutoCSV查询.xml" = Join-Path $resolvedWorkRoot "verify_data1_unrolled_desc\verify\screen_C7_AutoCSV查询_after_import.xml"
    "screen_C8_AutoCSV操作日志.xml" = Join-Path $resolvedWorkRoot "imports_recent_minutes\screens\screen_C8_AutoCSV操作日志.xml"
    "screen_C9_AutoCSV报警记录.xml" = Join-Path $resolvedWorkRoot "imports_data_alarm_buttons_desc_fix\screens\screen_C9_AutoCSV报警记录.xml"
}

foreach ($entry in $sources.GetEnumerator()) {
    if (-not (Test-Path -LiteralPath $entry.Value)) { throw "Missing source screen: $($entry.Value)" }
    Copy-Item -LiteralPath $entry.Value -Destination (Join-Path $screenDir $entry.Key) -Force
}

function Load-XmlUtf8 {
    param([string]$Path)
    $text = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
    $xml = New-Object System.Xml.XmlDocument
    $xml.PreserveWhitespace = $true
    $xml.LoadXml($text)
    return $xml
}

function Save-XmlUtf8 {
    param([xml]$Xml, [string]$Path)
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $writer = [System.Xml.XmlWriter]::Create($Path, $settings)
    try { $Xml.Save($writer) } finally { $writer.Close() }
}

function Remove-ReadScriptFromPageButtons {
    param([string]$Path)
    $xml = Load-XmlUtf8 -Path $Path
    $removed = 0
    foreach ($button in $xml.SelectNodes("//*[name()='Hmi.Screen.Button']")) {
        $texts = ($button.SelectNodes(".//*[local-name()='Text']") | ForEach-Object { $_.InnerText }) -join "|"
        if ($texts -match "上一页|下一页") {
            $entries = @($button.SelectNodes(".//*[name()='Hmi.Event.FunctionListEntry']"))
            foreach ($entry in $entries) {
                $type = $entry.SelectSingleNode("./*[local-name()='AttributeList']/*[local-name()='Type']")
                if ($type -and $type.InnerText -eq "VBScript") {
                    $entry.ParentNode.RemoveChild($entry) | Out-Null
                    $removed++
                }
            }
        }
    }
    if ($removed -lt 2) { throw "Expected to remove at least two page-button VBScript calls from $Path, removed=$removed" }
    Save-XmlUtf8 -Xml $xml -Path $Path
    return $removed
}

$results = @()
foreach ($file in Get-ChildItem -LiteralPath $screenDir -Filter "screen_*.xml") {
    $results += [pscustomobject]@{
        Screen = $file.Name
        Removed = Remove-ReadScriptFromPageButtons -Path $file.FullName
    }
}

[pscustomobject]@{
    ImportRoot = $importRoot
    Results = ($results | ForEach-Object { "$($_.Screen):$($_.Removed)" }) -join "; "
}
