param(
    [string]$ScreenDir = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports\screens"
)

$ErrorActionPreference = "Stop"

function Get-ScreenPath([string]$Prefix) {
    $path = Get-ChildItem -LiteralPath $ScreenDir -Filter ("screen_{0}*.xml" -f $Prefix) | Select-Object -First 1 -ExpandProperty FullName
    if (-not $path) { throw "Screen XML not found for prefix $Prefix" }
    return $path
}

function Get-DateFilterControls([xml]$SourceDoc) {
    $controls = New-Object System.Collections.Generic.List[System.Xml.XmlElement]
    foreach ($node in $SourceDoc.SelectNodes('//*[@CompositionName="ScreenItems"]')) {
        $xml = $node.OuterXml
        if ($xml.Contains("开始时间") -or $xml.Contains("结束时间") -or $xml.Contains("启用时间段搜索")) {
            $controls.Add($node)
        }
    }
    if ($controls.Count -lt 3) {
        throw "Expected at least 3 date filter controls in source screen, found $($controls.Count)."
    }
    return $controls
}

function Remove-ExistingDateFilterControls([xml]$TargetDoc) {
    $remove = @()
    foreach ($node in $TargetDoc.SelectNodes('//*[@CompositionName="ScreenItems"]')) {
        $xml = $node.OuterXml
        if ($xml.Contains("开始时间") -or $xml.Contains("结束时间") -or $xml.Contains("启用时间段搜索")) {
            $remove += $node
        }
    }
    foreach ($node in $remove) {
        [void]$node.ParentNode.RemoveChild($node)
    }
}

function Set-NewIds([System.Xml.XmlElement]$Node, [string]$Prefix, [ref]$Counter) {
    if ($Node.HasAttribute("ID")) {
        $Node.SetAttribute("ID", ("{0}{1:X}" -f $Prefix, $Counter.Value))
        $Counter.Value += 1
    }
    foreach ($child in $Node.SelectNodes('.//*[@ID]')) {
        $child.SetAttribute("ID", ("{0}{1:X}" -f $Prefix, $Counter.Value))
        $Counter.Value += 1
    }
}

function Add-DateFilterControls([string]$TargetPath, [System.Collections.Generic.List[System.Xml.XmlElement]]$Controls, [string]$IdPrefix) {
    [xml]$target = Get-Content -LiteralPath $TargetPath -Raw -Encoding UTF8
    Remove-ExistingDateFilterControls -TargetDoc $target

    $layer = $target.SelectSingleNode('//Hmi.Screen.ScreenLayer[AttributeList/Index="0"]/ObjectList')
    if (-not $layer) { throw "Layer 0 object list not found in $TargetPath" }

    $counter = 1
    foreach ($control in $Controls) {
        $clone = $target.ImportNode($control, $true)
        Set-NewIds -Node $clone -Prefix $IdPrefix -Counter ([ref]$counter)
        [void]$layer.AppendChild($clone)
    }

    $target.Save($TargetPath)
}

$c7Path = Get-ScreenPath -Prefix "C7"
[xml]$c7 = Get-Content -LiteralPath $c7Path -Raw -Encoding UTF8
$controls = Get-DateFilterControls -SourceDoc $c7

$c8Path = Get-ScreenPath -Prefix "C8"
$c9Path = Get-ScreenPath -Prefix "C9"
Add-DateFilterControls -TargetPath $c8Path -Controls $controls -IdPrefix "D8"
Add-DateFilterControls -TargetPath $c9Path -Controls $controls -IdPrefix "D9"

"C7_CONTROLS=$($controls.Count)"
"UPDATED=$c8Path"
"UPDATED=$c9Path"

