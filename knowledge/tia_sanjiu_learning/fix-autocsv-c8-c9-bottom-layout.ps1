$ErrorActionPreference = 'Stop'

$screenDir = 'D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports\screens'

function Set-AttrText {
    param($Node, [string]$Name, [string]$Value)
    $n = $Node.SelectSingleNode("AttributeList/$Name")
    if ($n) { $n.InnerText = $Value }
}

function Save-Xml {
    param([xml]$Doc, [string]$Path)
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Indent = $true
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $writer = [System.Xml.XmlWriter]::Create($Path, $settings)
    try { $Doc.Save($writer) } finally { $writer.Close() }
}

function Fix-Screen {
    param([string]$Path, [string]$Prefix)

    [xml]$doc = Get-Content -LiteralPath $Path -Raw -Encoding UTF8

    # Long status field copied from C2 overlaps the date filter area.
    $status = $doc.SelectSingleNode('//Hmi.Screen.IOField[AttributeList/ObjectName="I/O 域_4"]')
    if ($status) {
        Set-AttrText $status 'Left' '635'
        Set-AttrText $status 'Top' '648'
        Set-AttrText $status 'Width' '250'
        Set-AttrText $status 'Height' '30'
    }

    $positions = @{
        "${Prefix}_DateFilter_1" = @{ Left='742'; Top='596'; Width='78'; Height='28' }
        "${Prefix}_DateFilter_2" = @{ Left='822'; Top='592'; Width='210'; Height='32' }
        "${Prefix}_DateFilter_3" = @{ Left='742'; Top='628'; Width='78'; Height='28' }
        "${Prefix}_DateFilter_4" = @{ Left='822'; Top='624'; Width='210'; Height='32' }
        "${Prefix}_DateFilter_5" = @{ Left='1044'; Top='608'; Width='46'; Height='40' }
        "${Prefix}_AutoCSV_Action_C" = @{ Left='505'; Top='690'; Width='120'; Height='36' }
        "${Prefix}_AutoCSV_Action_D" = @{ Left='635'; Top='690'; Width='120'; Height='36' }
        "${Prefix}_AutoCSV_Action_P" = @{ Left='765'; Top='690'; Width='120'; Height='36' }
        "${Prefix}_AutoCSV_Action_S" = @{ Left='895'; Top='690'; Width='120'; Height='36' }
    }

    foreach ($name in $positions.Keys) {
        $node = $doc.SelectSingleNode("//*[@CompositionName='ScreenItems' and AttributeList/ObjectName='$name']")
        if ($node) {
            foreach ($k in $positions[$name].Keys) {
                Set-AttrText $node $k $positions[$name][$k]
            }
        }
    }

    Save-Xml $doc $Path

    [pscustomobject]@{
        Screen = $Prefix
        File = Split-Path $Path -Leaf
        DateControls = @($doc.SelectNodes("//*[@CompositionName='ScreenItems' and starts-with(AttributeList/ObjectName,'${Prefix}_DateFilter_')]")).Count
        ActionButtons = @($doc.SelectNodes("//*[@CompositionName='ScreenItems' and starts-with(AttributeList/ObjectName,'${Prefix}_AutoCSV_Action_')]")).Count
    }
}

$c8 = Get-ChildItem -LiteralPath $screenDir -Filter 'screen_C8_*.xml' | Select-Object -First 1
$c9 = Get-ChildItem -LiteralPath $screenDir -Filter 'screen_C9_*.xml' | Select-Object -First 1
Fix-Screen -Path $c8.FullName -Prefix 'C8'
Fix-Screen -Path $c9.FullName -Prefix 'C9'
