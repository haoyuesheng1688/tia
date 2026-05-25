param(
    [string]$WorkRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517",
    [string]$OutputName = "imports_c7_page_buttons_fix"
)

$ErrorActionPreference = "Stop"

$workspaceRoot = "D:\skills\codex\Tia"
$resolvedWorkRoot = (Resolve-Path -LiteralPath $WorkRoot).Path
if (-not $resolvedWorkRoot.StartsWith($workspaceRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
    throw "Refusing to write outside workspace: $resolvedWorkRoot"
}

$sourceScreen = Join-Path $resolvedWorkRoot "verify_data_alarm_buttons_desc_fix\verify\screen_C7_AutoCSV查询_after_import.xml"
if (-not (Test-Path -LiteralPath $sourceScreen)) {
    $sourceScreen = Join-Path $resolvedWorkRoot "imports_recent_minutes\screens\screen_C7_AutoCSV查询.xml"
}
if (-not (Test-Path -LiteralPath $sourceScreen)) { throw "Missing C7 screen source" }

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
$targetScreen = Join-Path $screenDir "screen_C7_AutoCSV查询.xml"
Copy-Item -LiteralPath $sourceScreen -Destination $targetScreen -Force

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

$xml = Load-XmlUtf8 -Path $targetScreen
$changed = 0
foreach ($button in $xml.SelectNodes("//*[name()='Hmi.Screen.Button']")) {
    $text = ($button.SelectNodes(".//*[local-name()='Text']") | ForEach-Object { $_.InnerText }) -join "|"
    if ($text -match "上一页|下一页") {
        foreach ($nameNode in $button.SelectNodes(".//*[name()='Hmi.Event.FunctionListEntry']/*[local-name()='AttributeList']/*[local-name()='Name'][text()='ReadFile_AutoCSV_DATA1']")) {
            $nameNode.InnerText = "ReadFile_DATA1"
            $changed++
        }
    }
}
if ($changed -lt 2) { throw "Expected to update previous/next button functions, changed=$changed" }
Save-XmlUtf8 -Xml $xml -Path $targetScreen

[pscustomobject]@{
    ImportRoot = $importRoot
    Screen = $targetScreen
    ChangedFunctionNames = $changed
}
