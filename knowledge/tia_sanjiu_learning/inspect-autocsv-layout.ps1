$ErrorActionPreference = 'Stop'
$dir = 'D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports\screens'
$needles = @(
    -join ([char[]](0x5F00,0x59CB,0x65F6,0x95F4)),
    -join ([char[]](0x7ED3,0x675F,0x65F6,0x95F4)),
    -join ([char[]](0x542F,0x7528,0x65F6,0x95F4,0x6BB5,0x641C,0x7D22)),
    (-join ([char[]](0x5BFC,0x51FA))) + 'CSV',
    (-join ([char[]](0x5BFC,0x51FA))) + 'PDF',
    -join ([char[]](0x6253,0x5370,0x67E5,0x8BE2)),
    (-join ([char[]](0x4F20,0x9001))) + 'U' + (-join ([char[]](0x76D8)))
)

foreach ($f in Get-ChildItem -LiteralPath $dir -Filter 'screen_C[89]_*.xml') {
    [xml]$doc = Get-Content -LiteralPath $f.FullName -Raw -Encoding UTF8
    $rows = foreach ($node in $doc.SelectNodes('//*[@CompositionName="ScreenItems"]')) {
        $text = $node.InnerText
        $hit = $false
        foreach ($needle in $needles) {
            if ($text.Contains($needle)) { $hit = $true; break }
        }
        if ($hit) {
            $name = $node.SelectSingleNode('AttributeList/ObjectName')
            $left = $node.SelectSingleNode('AttributeList/Left')
            $top = $node.SelectSingleNode('AttributeList/Top')
            $width = $node.SelectSingleNode('AttributeList/Width')
            $height = $node.SelectSingleNode('AttributeList/Height')
            [pscustomobject]@{
                File = $f.Name
                ID = $node.GetAttribute('ID')
                Name = if ($name) { $name.InnerText } else { '' }
                Left = if ($left) { $left.InnerText } else { '' }
                Top = if ($top) { $top.InnerText } else { '' }
                Width = if ($width) { $width.InnerText } else { '' }
                Height = if ($height) { $height.InnerText } else { '' }
                Kind = if ($text.Contains($needles[0])) { 'Start' } elseif ($text.Contains($needles[1])) { 'End' } elseif ($text.Contains($needles[2])) { 'Enable' } else { 'Button' }
            }
        }
    }
    $rows | Sort-Object File, Top, Left | Format-Table -AutoSize
}
