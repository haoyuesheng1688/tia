param(
    [string]$ExternalVbDir = "",
    [string]$InternalScriptDir = $PSScriptRoot
)

$ErrorActionPreference = "Stop"

function Assert-Contains {
    param(
        [string]$Path,
        [string]$Pattern,
        [string]$Label
    )

    $text = [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8)
    if ($text -notmatch $Pattern) {
        throw "Missing $Label in $Path"
    }
}

$loader = Join-Path $InternalScriptDir "Load_All_External_Scripts.vbs"
$h1 = Join-Path $InternalScriptDir "haoyue1.vbs"
$h2 = Join-Path $InternalScriptDir "haoyue2.vbs"

if ([string]::IsNullOrWhiteSpace($ExternalVbDir)) {
    $loaderText = [IO.File]::ReadAllText($loader, [Text.Encoding]::UTF8)
    $match = [regex]::Match($loaderText, 'folderPath\s*=\s*"([^"]+)"')
    if (-not $match.Success) {
        throw "Cannot discover folderPath from $loader"
    }
    $ExternalVbDir = $match.Groups[1].Value
}

$external1 = Join-Path $ExternalVbDir "haoyue1.VBS"
$external2 = Join-Path $ExternalVbDir "haoyue2.VBS"

foreach ($path in @($external1, $external2, $loader, $h1, $h2)) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        throw "Missing file: $path"
    }
}

Assert-Contains -Path $external1 -Pattern '(?im)^\s*Function\s+Ext_haoyue1\s*\(\s*\)' -Label "Ext_haoyue1 Function"
Assert-Contains -Path $external1 -Pattern '(?im)^\s*End\s+Function\s*$' -Label "Ext_haoyue1 End Function"
Assert-Contains -Path $external2 -Pattern '(?im)^\s*Function\s+Ext_haoyue2\s*\(\s*\)' -Label "Ext_haoyue2 Function"
Assert-Contains -Path $external2 -Pattern '(?im)^\s*End\s+Function\s*$' -Label "Ext_haoyue2 End Function"
Assert-Contains -Path $loader -Pattern '(?im)^\s*Sub\s+Load_All_External_Scripts\s*\(\s*\)' -Label "loader Sub"
Assert-Contains -Path $loader -Pattern 'ExecuteGlobal\s+scriptCode' -Label "ExecuteGlobal call"
Assert-Contains -Path $loader -Pattern ([regex]::Escape($ExternalVbDir)) -Label "external folder path"
Assert-Contains -Path $loader -Pattern '(?im)^\s*End\s+Sub\s*$' -Label "loader End Sub"
Assert-Contains -Path $h1 -Pattern '(?im)^\s*Sub\s+haoyue1\s*\(\s*\)' -Label "haoyue1 Sub"
Assert-Contains -Path $h1 -Pattern 'Ext_haoyue1\s*\(' -Label "Ext_haoyue1 call"
Assert-Contains -Path $h2 -Pattern '(?im)^\s*Sub\s+haoyue2\s*\(\s*\)' -Label "haoyue2 Sub"
Assert-Contains -Path $h2 -Pattern 'Ext_haoyue2\s*\(' -Label "Ext_haoyue2 call"

"STATIC_VALIDATION=OK"
"EXTERNAL_DIR=$ExternalVbDir"
"INTERNAL_SCRIPT_DIR=$InternalScriptDir"
