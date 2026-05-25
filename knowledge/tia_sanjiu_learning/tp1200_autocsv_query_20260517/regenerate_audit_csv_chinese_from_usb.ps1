param(
    [string]$UsbRoot = "K:\",
    [switch]$NoBackup
)

$ErrorActionPreference = "Stop"

$auditTrail = Join-Path $UsbRoot "AuditTrail\AuditTrail0.txt"
$auditDir = Join-Path $UsbRoot "AutoCSV\Audit_CSV"
if (-not (Test-Path -LiteralPath $auditTrail)) { throw "AuditTrail file not found: $auditTrail" }
if (-not (Test-Path -LiteralPath $auditDir)) { throw "Audit CSV folder not found: $auditDir" }

function Convert-FileNameTime {
    param([string]$Value)
    [datetime]::ParseExact($Value, "yyyyMMdd_HHmmss", [Globalization.CultureInfo]::InvariantCulture)
}

function Quote-Csv {
    param([string]$Value)
    if ($null -eq $Value) { $Value = "" }
    '"' + ($Value -replace '"', '""') + '"'
}

$rawLines = Get-Content -LiteralPath $auditTrail -Encoding Unicode
$records = New-Object System.Collections.Generic.List[object]
foreach ($line in $rawLines | Select-Object -Skip 1) {
    if ([string]::IsNullOrWhiteSpace($line)) { continue }
    $parts = $line -split "`t", 8
    if ($parts.Count -lt 6) { continue }
    $timeText = ($parts[1] -replace '^"|"$', '')
    try {
        $dt = [datetime]::Parse($timeText)
    }
    catch {
        continue
    }
    $records.Add([pscustomobject]@{
        Time = $dt
        No = ($parts[0] -replace '^"|"$', '')
        TimeText = $timeText
        User = ($parts[3] -replace '^"|"$', '')
        Object = ($parts[4] -replace '^"|"$', '')
        Description = ($parts[5] -replace '^"|"$', '')
    })
}

if (-not $NoBackup) {
    $backupDir = Join-Path (Split-Path -Parent $auditDir) ("Audit_CSV_backup_before_chinese_" + (Get-Date -Format "yyyyMMdd_HHmmss"))
    Copy-Item -LiteralPath $auditDir -Destination $backupDir -Recurse -Force
    Write-Host "BACKUP=$backupDir"
}

function Write-AuditCsv {
    param(
        [string]$Path,
        [object[]]$Rows
    )
    $out = New-Object System.Collections.Generic.List[string]
    $out.Add("sep=,")
    $out.Add("编号,时间,用户,操作对象,描述")
    foreach ($r in $Rows) {
        $out.Add((Quote-Csv $r.No) + "," + (Quote-Csv $r.TimeText) + "," + (Quote-Csv $r.User) + "," + (Quote-Csv $r.Object) + "," + (Quote-Csv $r.Description))
    }
    $gbk = [System.Text.Encoding]::GetEncoding(936)
    try {
        [System.IO.File]::WriteAllLines($Path, $out, $gbk)
        return $true
    }
    catch {
        Write-Warning ("SKIP_LOCKED=" + $Path + " | " + $_.Exception.Message)
        return $false
    }
}

$queryPath = Join-Path $auditDir "Audit_Query.csv"
[void](Write-AuditCsv -Path $queryPath -Rows $records.ToArray())

$updated = 0
$skipped = 0
Get-ChildItem -LiteralPath $auditDir -Filter "Audit_*.csv" | Where-Object { $_.Name -match '^Audit_(\d{8}_\d{6})_(\d{8}_\d{6})\.csv$' } | ForEach-Object {
    $start = Convert-FileNameTime $Matches[1]
    $end = Convert-FileNameTime $Matches[2]
    $rows = @($records | Where-Object { $_.Time -gt $start -and $_.Time -le $end })
    if (Write-AuditCsv -Path $_.FullName -Rows $rows) {
        $script:updated++
    }
    else {
        $script:skipped++
    }
}

Write-Host "QUERY=$queryPath"
Write-Host "SEGMENT_FILES_UPDATED=$updated"
Write-Host "SEGMENT_FILES_SKIPPED=$skipped"


