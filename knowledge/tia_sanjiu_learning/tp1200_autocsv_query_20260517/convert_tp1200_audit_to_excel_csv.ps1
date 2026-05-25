param(
    [string]$UsbRoot = "",
    [int]$SegmentMinutes = 3,
    [switch]$OverwriteOriginalAuditCsv
)

$ErrorActionPreference = "Stop"

function Find-UsbRoot {
    Get-PSDrive -PSProvider FileSystem | ForEach-Object {
        $root = $_.Root
        if (Test-Path -LiteralPath (Join-Path $root "AuditTrail\AuditTrail0.txt")) {
            return $root
        }
    }
    throw "未找到包含 AuditTrail\AuditTrail0.txt 的U盘。"
}

function Quote-Csv {
    param([string]$Value)
    if ($null -eq $Value) { $Value = "" }
    '"' + ($Value -replace '"', '""') + '"'
}

function DateName {
    param([datetime]$Value)
    $Value.ToString("yyyyMMdd_HHmmss")
}

if ([string]::IsNullOrWhiteSpace($UsbRoot)) {
    $UsbRoot = Find-UsbRoot
}

$auditTrail = Join-Path $UsbRoot "AuditTrail\AuditTrail0.txt"
if (-not (Test-Path -LiteralPath $auditTrail)) {
    throw "未找到原始操作日志: $auditTrail"
}

$outRoot = if ($OverwriteOriginalAuditCsv) {
    Join-Path $UsbRoot "AutoCSV\Audit_CSV"
}
else {
    Join-Path $UsbRoot "AutoCSV\Audit_CSV_Excel"
}
New-Item -ItemType Directory -Force -Path $outRoot | Out-Null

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

    # GBK/ANSI is the most reliable encoding for double-click opening CSV in Chinese Windows Excel.
    $gbk = [System.Text.Encoding]::GetEncoding(936)
    [System.IO.File]::WriteAllLines($Path, $out, $gbk)
}

$rows = @($records | Sort-Object Time)
Write-AuditCsv -Path (Join-Path $outRoot "Audit_Query.csv") -Rows $rows

$segmentCount = 0
if ($rows.Count -gt 0) {
    $start = $rows[0].Time
    $start = Get-Date -Year $start.Year -Month $start.Month -Day $start.Day -Hour $start.Hour -Minute $start.Minute -Second 0
    $endLimit = $rows[-1].Time.AddSeconds(1)

    while ($start -lt $endLimit) {
        $end = $start.AddMinutes($SegmentMinutes)
        $segRows = @($rows | Where-Object { $_.Time -ge $start -and $_.Time -lt $end })
        if ($segRows.Count -gt 0) {
            $name = "Audit_{0}_{1}.csv" -f (DateName $start), (DateName $end)
            Write-AuditCsv -Path (Join-Path $outRoot $name) -Rows $segRows
            $segmentCount++
        }
        $start = $end
    }
}

Write-Host "USB=$UsbRoot"
Write-Host "SOURCE=$auditTrail"
Write-Host "OUTPUT=$outRoot"
Write-Host "RECORDS=$($rows.Count)"
Write-Host "SEGMENTS=$segmentCount"

