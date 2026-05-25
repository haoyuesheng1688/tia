param(
    [string]$SharePath = "E:\Shared-A",
    [string]$ShareName = "Shared-A"
)

$ErrorActionPreference = "Stop"
$logDir = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\logs"
New-Item -ItemType Directory -Force -Path $logDir | Out-Null
$logPath = Join-Path $logDir "configure_shared_a_for_tp1200_admin.log"

function Log {
    param([string]$Message)
    $line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') $Message"
    Add-Content -LiteralPath $logPath -Value $line -Encoding UTF8
    Write-Host $line
}

Log "START configure $ShareName at $SharePath"

New-Item -ItemType Directory -Force -Path $SharePath | Out-Null
Log "Folder exists"

$share = Get-SmbShare -Name $ShareName -ErrorAction SilentlyContinue
if (-not $share) {
    New-SmbShare -Name $ShareName -Path $SharePath -FullAccess Everyone | Out-Null
    Log "Created SMB share"
}
else {
    Log "SMB share already exists"
}

Grant-SmbShareAccess -Name $ShareName -AccountName "Everyone" -AccessRight Full -Force | Out-Null
Grant-SmbShareAccess -Name $ShareName -AccountName "ANONYMOUS LOGON" -AccessRight Full -Force -ErrorAction SilentlyContinue | Out-Null
Log "Share permissions granted"

icacls $SharePath /grant "Everyone:(OI)(CI)F" "ANONYMOUS LOGON:(OI)(CI)F" | Out-Null
Log "NTFS permissions granted"

Set-NetFirewallRule -DisplayGroup "File and Printer Sharing" -Enabled True -Profile Any -ErrorAction SilentlyContinue
Set-NetFirewallRule -DisplayGroup "文件和打印机共享" -Enabled True -Profile Any -ErrorAction SilentlyContinue
Log "Firewall file sharing rules enabled"

try {
    Enable-WindowsOptionalFeature -Online -FeatureName SMB1Protocol-Server -All -NoRestart | Out-String | Add-Content -LiteralPath $logPath -Encoding UTF8
    Log "SMB1Protocol-Server optional feature enabled or already available"
}
catch {
    Log "WARN enabling SMB1Protocol-Server failed: $($_.Exception.Message)"
}

try {
    Set-SmbServerConfiguration -EnableSMB1Protocol $true -EnableSMB2Protocol $true -RejectUnencryptedAccess $false -Force | Out-Null
    Log "SMB server configured: SMB1 enabled, SMB2 enabled, unencrypted access allowed"
}
catch {
    Log "WARN Set-SmbServerConfiguration failed: $($_.Exception.Message)"
}

$serverParam = "HKLM:\SYSTEM\CurrentControlSet\Services\LanmanServer\Parameters"
New-ItemProperty -Path $serverParam -Name "NullSessionShares" -PropertyType MultiString -Value @($ShareName) -Force | Out-Null
New-ItemProperty -Path $serverParam -Name "RestrictNullSessAccess" -PropertyType DWord -Value 0 -Force | Out-Null
Log "LanmanServer anonymous share settings applied"

$lsa = "HKLM:\SYSTEM\CurrentControlSet\Control\Lsa"
New-ItemProperty -Path $lsa -Name "everyoneincludesanonymous" -PropertyType DWord -Value 1 -Force | Out-Null
New-ItemProperty -Path $lsa -Name "restrictanonymous" -PropertyType DWord -Value 0 -Force | Out-Null
New-ItemProperty -Path $lsa -Name "LimitBlankPasswordUse" -PropertyType DWord -Value 0 -Force | Out-Null
Log "LSA anonymous access settings applied"

$test = Join-Path $SharePath "tp1200_share_ready.txt"
"TP1200 share ready $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" | Set-Content -LiteralPath $test -Encoding ASCII
Log "Wrote readiness file $test"

Get-SmbShare -Name $ShareName | Format-List | Out-String | Add-Content -LiteralPath $logPath -Encoding UTF8
Get-SmbShareAccess -Name $ShareName | Format-Table -AutoSize | Out-String | Add-Content -LiteralPath $logPath -Encoding UTF8
Get-SmbServerConfiguration | Select-Object EnableSMB1Protocol,EnableSMB2Protocol,RejectUnencryptedAccess | Format-List | Out-String | Add-Content -LiteralPath $logPath -Encoding UTF8

Log "DONE. If TP1200 still cannot create folders, restart Windows or restart the Server service, then test again."
