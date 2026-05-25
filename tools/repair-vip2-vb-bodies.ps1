param(
    [string]$VbDir = "H:\程序优化\B1-赛奥5型\B2-转换的SCL文本-VIP2\VB",
    [string]$BackupRoot = "D:\skills\codex\Tia\tia_rtpro_external_vb_test\backup_vip2_vb"
)

$ErrorActionPreference = "Stop"

function Test-SafeVbName {
    param([string]$Name)
    return $Name -match '^[A-Za-z][A-Za-z0-9_]*$'
}

function Get-FileTextDefault {
    param([string]$Path)
    return [IO.File]::ReadAllText($Path, [Text.Encoding]::Default)
}

function Set-FileTextDefault {
    param([string]$Path, [string]$Text)
    [IO.File]::WriteAllText($Path, $Text, [Text.Encoding]::Default)
}

$resolvedVbDir = Resolve-Path -LiteralPath $VbDir
$stamp = Get-Date -Format "yyyyMMdd_HHmmss"
$backupDir = Join-Path $BackupRoot $stamp
New-Item -ItemType Directory -Force -Path $backupDir | Out-Null

$report = New-Object System.Collections.Generic.List[string]
$report.Add("VB_DIR=$resolvedVbDir")
$report.Add("BACKUP_DIR=$backupDir")

Get-ChildItem -LiteralPath $resolvedVbDir -Filter "*.VBS" -File | Sort-Object Name | ForEach-Object {
    $path = $_.FullName
    $baseName = [IO.Path]::GetFileNameWithoutExtension($_.Name)

    if (-not (Test-SafeVbName -Name $baseName)) {
        $report.Add("SKIP_UNSAFE_NAME=$($_.Name)")
        return
    }

    Copy-Item -LiteralPath $path -Destination (Join-Path $backupDir $_.Name) -Force

    $text = Get-FileTextDefault -Path $path
    $normalized = $text -replace "`r`n", "`n"
    $trimmed = $normalized.Trim()

    if ($trimmed -match ("(?im)^\s*Sub\s+" + [regex]::Escape($baseName) + "\s*\(")) {
        $report.Add("ALREADY_WRAPPED=$($_.Name)")
        return
    }

    if ($trimmed -match '(?im)^\s*(Sub|Function)\s+') {
        $report.Add("SKIP_HAS_OTHER_PROCEDURE=$($_.Name)")
        return
    }

    $bodyLines = $normalized -split "`n", -1
    while ($bodyLines.Count -gt 0 -and $bodyLines[0].Trim().Length -eq 0) {
        if ($bodyLines.Count -eq 1) {
            $bodyLines = @()
            break
        }
        $bodyLines = $bodyLines[1..($bodyLines.Count - 1)]
    }
    while ($bodyLines.Count -gt 0 -and $bodyLines[$bodyLines.Count - 1].Trim().Length -eq 0) {
        if ($bodyLines.Count -eq 1) {
            $bodyLines = @()
            break
        }
        $bodyLines = $bodyLines[0..($bodyLines.Count - 2)]
    }

    $out = New-Object System.Collections.Generic.List[string]
    $out.Add("Sub $baseName()")
    if ($bodyLines.Count -gt 0) {
        foreach ($line in $bodyLines) {
            $out.Add("    " + $line)
        }
    }
    $out.Add("End Sub")
    $out.Add("")

    Set-FileTextDefault -Path $path -Text ($out -join "`r`n")
    $report.Add("WRAPPED=$($_.Name)|SUB=$baseName")
}

$reportPath = Join-Path $BackupRoot "repair_report_$stamp.txt"
New-Item -ItemType Directory -Force -Path $BackupRoot | Out-Null
$report | Set-Content -LiteralPath $reportPath -Encoding UTF8
$report
"REPORT=$reportPath"
