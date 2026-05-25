param(
    [string]$VbDir = "H:\程序优化\B1-赛奥5型\B2-转换的SCL文本-VIP2\VB"
)

$ErrorActionPreference = "Stop"

function Get-FileTextDefault {
    param([string]$Path)
    return [IO.File]::ReadAllText($Path, [Text.Encoding]::Default)
}

$resolvedVbDir = Resolve-Path -LiteralPath $VbDir
$errors = New-Object System.Collections.Generic.List[string]

Get-ChildItem -LiteralPath $resolvedVbDir -Filter "*.VBS" -File | Sort-Object Name | ForEach-Object {
    $baseName = [IO.Path]::GetFileNameWithoutExtension($_.Name)
    $text = Get-FileTextDefault -Path $_.FullName
    if ($text -notmatch ("(?im)^\s*Sub\s+" + [regex]::Escape($baseName) + "\s*\(\s*\)")) {
        $errors.Add("MISSING_SUB=$($_.Name)")
    }
    if ($text -notmatch '(?im)^\s*End\s+Sub\s*$') {
        $errors.Add("MISSING_END_SUB=$($_.Name)")
    }
}

if ($errors.Count -gt 0) {
    $errors
    throw "VB wrapper validation failed."
}

"WRAPPER_VALIDATION=OK"
"VB_DIR=$resolvedVbDir"
