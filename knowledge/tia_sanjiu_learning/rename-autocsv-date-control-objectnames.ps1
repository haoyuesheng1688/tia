$ErrorActionPreference = 'Stop'

$root = 'D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports\screens'

function Rename-DateControls {
    param(
        [Parameter(Mandatory=$true)][string]$ScreenPrefix,
        [Parameter(Mandatory=$true)][string]$IdPrefix,
        [Parameter(Mandatory=$true)][string]$Filter
    )

    $file = Get-ChildItem -LiteralPath $root -Filter $Filter | Select-Object -First 1
    if (-not $file) {
        throw "Screen xml not found: $Filter"
    }

    [xml]$doc = Get-Content -LiteralPath $file.FullName -Raw -Encoding UTF8
    $screenItems = @($doc.SelectNodes('//*[@CompositionName="ScreenItems"]'))
    $renamed = 0

    foreach ($node in $screenItems) {
        $id = $node.GetAttribute('ID')
        if ($id -and $id.StartsWith($IdPrefix)) {
            $nameNode = $node.SelectSingleNode('AttributeList/ObjectName')
            if ($nameNode) {
                $renamed++
                $nameNode.InnerText = "${ScreenPrefix}_DateFilter_$renamed"
            }
        }
    }

    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $writer = [System.Xml.XmlWriter]::Create($file.FullName, $settings)
    try {
        $doc.Save($writer)
    } finally {
        $writer.Close()
    }

    $names = @($doc.SelectNodes('//*[@CompositionName="ScreenItems"]/AttributeList/ObjectName') | ForEach-Object { $_.InnerText })
    $dupes = @($names | Group-Object | Where-Object { $_.Count -gt 1 } | Select-Object -ExpandProperty Name)
    [pscustomobject]@{
        Screen = $ScreenPrefix
        File = $file.Name
        Renamed = $renamed
        DuplicateCount = $dupes.Count
        Duplicates = ($dupes -join ',')
    }
}

Rename-DateControls -ScreenPrefix 'C8' -IdPrefix 'D8' -Filter 'screen_C8_*.xml'
Rename-DateControls -ScreenPrefix 'C9' -IdPrefix 'D9' -Filter 'screen_C9_*.xml'
