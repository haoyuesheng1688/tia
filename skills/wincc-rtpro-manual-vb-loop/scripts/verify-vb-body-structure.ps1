param(
  [Parameter(Mandatory = $true)]
  [string]$SourcePath,

  [Parameter(Mandatory = $true)]
  [string]$ScriptName,

  [string[]]$RequireLine = @(),

  [string]$OutputRoot = ".\tia_rtpro_learning"
)

$ErrorActionPreference = "Stop"

$resolvedSource = Resolve-Path -LiteralPath $SourcePath
$text = [IO.File]::ReadAllText($resolvedSource, [Text.Encoding]::UTF8)
$normalized = $text -replace "`r`n", "`n"
$lines = $normalized -split "`n", -1

$subPattern = "^\s*Sub\s+$([regex]::Escape($ScriptName))\(\)\s*$"
$endPattern = "^\s*End\s+Sub\s*$"
$subIndexes = @()
$endIndexes = @()

for ($i = 0; $i -lt $lines.Count; $i++) {
  if ($lines[$i] -match $subPattern) { $subIndexes += $i }
  if ($lines[$i] -match $endPattern) { $endIndexes += $i }
}

$root = Resolve-Path -LiteralPath $OutputRoot -ErrorAction SilentlyContinue
if (-not $root) {
  New-Item -ItemType Directory -Force -Path $OutputRoot | Out-Null
  $root = Resolve-Path -LiteralPath $OutputRoot
}

$logDir = Join-Path $root "logs"
New-Item -ItemType Directory -Force -Path $logDir | Out-Null
$logPath = Join-Path $logDir "verify_vb_body_structure.txt"
if (Test-Path -LiteralPath $logPath) { Remove-Item -LiteralPath $logPath -Force }
function LogLine([string]$s) { Add-Content -LiteralPath $logPath -Value $s -Encoding UTF8 }

$ok = $true
LogLine "SourcePath=$($resolvedSource.Path)"
LogLine "ScriptName=$ScriptName"
LogLine "SubCount=$($subIndexes.Count)"
LogLine "EndSubCount=$($endIndexes.Count)"

if ($subIndexes.Count -ne 1) {
  LogLine "ERROR=Expected exactly one Sub $ScriptName() line."
  $ok = $false
}

if ($endIndexes.Count -lt 1) {
  LogLine "ERROR=Expected at least one End Sub line."
  $ok = $false
}

if ($ok) {
  $subIndex = $subIndexes[0]
  $endAfter = @($endIndexes | Where-Object { $_ -gt $subIndex })
  if ($endAfter.Count -ne 1) {
    LogLine "ERROR=Expected exactly one End Sub after Sub $ScriptName()."
    $ok = $false
  }
  else {
    $endIndex = $endAfter[0]
    LogLine "SubLine=$($subIndex + 1)"
    LogLine "EndSubLine=$($endIndex + 1)"

    $bodyLines = @()
    if ($endIndex -gt ($subIndex + 1)) {
      $bodyLines = $lines[($subIndex + 1)..($endIndex - 1)]
    }
    $body = $bodyLines -join "`n"

    if ($body -match '(?m)^\s*Sub\s+') {
      LogLine "ERROR=Body contains a nested Sub line."
      $ok = $false
    }
    if ($body -match '(?m)^\s*End\s+Sub\s*$') {
      LogLine "ERROR=Body contains an End Sub line."
      $ok = $false
    }
  }
}

foreach ($required in $RequireLine) {
  if ($text.Contains($required)) {
    LogLine "REQUIRE_OK=$required"
  }
  else {
    LogLine "ERROR=Missing required line: $required"
    $ok = $false
  }
}

LogLine "Result=$ok"
Write-Output $logPath
if (-not $ok) { exit 1 }
