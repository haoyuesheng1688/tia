param(
    [string]$StorageRoot = "C:\Storage Card USB",
    [int]$IntervalSeconds = 10,
    [int]$SegmentMinutes = 3,
    [switch]$Once
)

$ErrorActionPreference = "Stop"

function Ensure-Directory {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
        New-Item -ItemType Directory -Force -Path $Path | Out-Null
    }
}

function Escape-CsvField {
    param([AllowNull()][string]$Value)
    if ($null -eq $Value) { $Value = "" }
    '"' + ($Value -replace '"', '""') + '"'
}

function Read-UnicodeLines {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return @() }
    return @(Get-Content -LiteralPath $Path -Encoding Unicode)
}

function Write-DataQuery {
    param([string]$SourcePath, [string]$QueryPath, [string]$SegmentDir, [string]$MarkerPath, [datetime]$NowTime, [int]$SegmentMinutes)

    $rows = New-Object System.Collections.Generic.List[string]
    $rows.Add("Tag,Time,Value")
    foreach ($line in Read-UnicodeLines -Path $SourcePath) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $parts = $line.Replace('"', '').Split("`t")
        if ($parts.Count -lt 3 -or $parts[0] -eq "VarName") { continue }
        $rows.Add((Escape-CsvField $parts[0]) + "," + (Escape-CsvField $parts[1]) + "," + (Escape-CsvField $parts[2]))
    }

    $rows | Set-Content -LiteralPath $QueryPath -Encoding Unicode
    Write-SegmentCopy -QueryPath $QueryPath -SegmentDir $SegmentDir -Prefix "DATA1" -MarkerPath $MarkerPath -NowTime $NowTime -SegmentMinutes $SegmentMinutes
}

function Write-AuditQuery {
    param([string]$SourcePath, [string]$QueryPath, [string]$SegmentDir, [string]$MarkerPath, [datetime]$NowTime, [int]$SegmentMinutes)

    $rows = New-Object System.Collections.Generic.List[string]
    $rows.Add("No,Time,User,Object,Description")
    foreach ($line in Read-UnicodeLines -Path $SourcePath) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $parts = $line.Replace('"', '').Split("`t")
        if ($parts.Count -lt 6 -or $parts[0] -eq "RecordID") { continue }
        $rows.Add((Escape-CsvField $parts[0]) + "," + (Escape-CsvField $parts[1]) + "," + (Escape-CsvField $parts[3]) + "," + (Escape-CsvField $parts[4]) + "," + (Escape-CsvField $parts[5]))
    }

    $rows | Set-Content -LiteralPath $QueryPath -Encoding Unicode
    Write-SegmentCopy -QueryPath $QueryPath -SegmentDir $SegmentDir -Prefix "Audit" -MarkerPath $MarkerPath -NowTime $NowTime -SegmentMinutes $SegmentMinutes
}

function Write-AlarmQuery {
    param([string]$SourcePath, [string]$QueryPath, [string]$SegmentDir, [string]$MarkerPath, [datetime]$NowTime, [int]$SegmentMinutes)

    $rows = New-Object System.Collections.Generic.List[string]
    $rows.Add("No,Time,Source,Object,Description")
    $index = 0
    foreach ($line in Read-UnicodeLines -Path $SourcePath) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $parts = $line.Replace('"', '').Split("`t")
        if ($parts.Count -lt 5 -or $parts[0] -eq "Time_ms") { continue }

        $timeValue = ""
        foreach ($p in $parts) {
            $dt = [datetime]::MinValue
            if ([datetime]::TryParse($p, [ref]$dt)) {
                $timeValue = $p
                break
            }
        }
        if ([string]::IsNullOrWhiteSpace($timeValue)) { continue }

        $index += 1
        $source = if ($parts.Count -gt 3) { $parts[3] } else { "" }
        $object = if ($parts.Count -gt 1) { $parts[1] } else { "" }
        $desc = if ($parts.Count -gt 14) { $parts[14] } else { $line.Replace(",", " ") }
        $rows.Add((Escape-CsvField $index) + "," + (Escape-CsvField $timeValue) + "," + (Escape-CsvField $source) + "," + (Escape-CsvField $object) + "," + (Escape-CsvField $desc))
    }

    $rows | Set-Content -LiteralPath $QueryPath -Encoding Unicode
    Write-SegmentCopy -QueryPath $QueryPath -SegmentDir $SegmentDir -Prefix "Alarm" -MarkerPath $MarkerPath -NowTime $NowTime -SegmentMinutes $SegmentMinutes
}

function Write-SegmentCopy {
    param(
        [string]$QueryPath,
        [string]$SegmentDir,
        [string]$Prefix,
        [string]$MarkerPath,
        [datetime]$NowTime,
        [int]$SegmentMinutes
    )

    $startTime = $NowTime.AddMinutes(-1 * $SegmentMinutes)
    $startStamp = $startTime.ToString("yyyyMMdd_HHmmss")
    $endStamp = $NowTime.ToString("yyyyMMdd_HHmmss")
    $segmentPath = Join-Path $SegmentDir "$Prefix`_$startStamp`_$endStamp.csv"
    Copy-Item -LiteralPath $QueryPath -Destination $segmentPath -Force
    $NowTime.ToString("yyyy-MM-dd HH:mm:ss") | Set-Content -LiteralPath $MarkerPath -Encoding Unicode
}

function Invoke-AutoCsvPass {
    param([string]$StorageRoot, [int]$SegmentMinutes)

    $base = Join-Path $StorageRoot "AutoCSV"
    $dataDir = Join-Path $base "DATA1_CSV"
    $auditDir = Join-Path $base "Audit_CSV"
    $alarmDir = Join-Path $base "Alarm_CSV"
    $markerDir = Join-Path $base "Marker"
    @($base, $dataDir, $auditDir, $alarmDir, $markerDir) | ForEach-Object { Ensure-Directory $_ }

    $now = Get-Date
    "AutoCSV simulator alive $($now.ToString('yyyy-MM-dd HH:mm:ss'))" | Set-Content -LiteralPath (Join-Path $StorageRoot "AutoSegment_alive.txt") -Encoding Unicode
    @(
        "AutoCSV simulator folders ok $($now.ToString('yyyy-MM-dd HH:mm:ss'))"
        "StorageRoot=$StorageRoot"
    ) | Set-Content -LiteralPath (Join-Path $markerDir "autosegment_status.txt") -Encoding Unicode

    Write-DataQuery -SourcePath (Join-Path $StorageRoot "DATA1\DATA10.txt") -QueryPath (Join-Path $dataDir "DATA1_Query.csv") -SegmentDir $dataDir -MarkerPath (Join-Path $markerDir "last_data_time.txt") -NowTime $now -SegmentMinutes $SegmentMinutes
    Write-AuditQuery -SourcePath (Join-Path $StorageRoot "AuditTrail\AuditTrail0.txt") -QueryPath (Join-Path $auditDir "Audit_Query.csv") -SegmentDir $auditDir -MarkerPath (Join-Path $markerDir "last_audit_time.txt") -NowTime $now -SegmentMinutes $SegmentMinutes
    Write-AlarmQuery -SourcePath (Join-Path $StorageRoot "Alarm\Alarm0.txt") -QueryPath (Join-Path $alarmDir "Alarm_Query.csv") -SegmentDir $alarmDir -MarkerPath (Join-Path $markerDir "last_alarm_time.txt") -NowTime $now -SegmentMinutes $SegmentMinutes
}

do {
    Invoke-AutoCsvPass -StorageRoot $StorageRoot -SegmentMinutes $SegmentMinutes
    if ($Once) { break }
    Start-Sleep -Seconds $IntervalSeconds
} while ($true)
