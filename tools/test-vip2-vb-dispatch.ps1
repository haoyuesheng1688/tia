param(
    [string]$VbDir = "H:\程序优化\B1-赛奥5型\B2-转换的SCL文本-VIP2\VB",
    [string]$OutputRoot = "D:\skills\codex\Tia\tia_rtpro_external_vb_test\dispatch_verify",
    [int]$TimeoutSeconds = 8
)

$ErrorActionPreference = "Stop"

$resolvedVbDir = Resolve-Path -LiteralPath $VbDir
$projectRoot = Split-Path -Parent ([string]$resolvedVbDir)
$stamp = Get-Date -Format "yyyyMMdd_HHmmss"
$outDir = Join-Path $OutputRoot $stamp
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

$summary = New-Object System.Collections.Generic.List[object]

foreach ($file in Get-ChildItem -LiteralPath $resolvedVbDir -Filter "*.VBS" -File | Sort-Object Name) {
    $name = [IO.Path]::GetFileNameWithoutExtension($file.Name)
    $scriptText = [IO.File]::ReadAllText($file.FullName, [Text.Encoding]::Default)
    $scriptText = [regex]::Replace($scriptText, '(?im)^\s*MsgBox\b.*$', '    HMIRuntime.Trace "MSGBOX_SUPPRESSED" & vbCrLf')
    $escapedPath = [string]$projectRoot

    $harness = @"
Class ProjectStub
    Public Path
End Class

Class RuntimeStub
    Private projectObj

    Private Sub Class_Initialize()
        Set projectObj = New ProjectStub
        projectObj.Path = "$escapedPath"
    End Sub

    Public Property Get ActiveProject()
        Set ActiveProject = projectObj
    End Property

    Public Sub Trace(ByVal msg)
        WScript.Echo Replace(CStr(msg), vbCrLf, "")
    End Sub
End Class

Class SmartTagValue
    Private currentValue

    Public Default Property Get Value()
        Value = currentValue
    End Property

    Public Property Let Value(ByVal newValue)
        currentValue = newValue
    End Property
End Class

Dim HMIRuntime
Set HMIRuntime = New RuntimeStub
Dim SmartTagMap
Set SmartTagMap = CreateObject("Scripting.Dictionary")

Function SmartTags(ByVal tagName)
    Dim key, tag
    key = CStr(tagName)
    If Not SmartTagMap.Exists(key) Then
        Set tag = New SmartTagValue
        Select Case key
            Case "@DatasourceNameRT"
                tag.Value = "WinCC"
            Case "@CurrentUser"
                tag.Value = "CodexVerify"
            Case "back_days"
                tag.Value = 3
            Case "last_back_date"
                tag.Value = "2026-05-24"
            Case "last_back_date_1"
                tag.Value = "2026-05-24"
            Case "last_back_date_2"
                tag.Value = "2026-05-24"
            Case Else
                tag.Value = ""
        End Select
        SmartTagMap.Add key, tag
    End If
    Set SmartTags = SmartTagMap(key)
End Function

$scriptText

On Error Resume Next
Call $name()
If Err.Number <> 0 Then
    WScript.Echo "RUN_ERROR|" & Err.Number & "|" & Err.Description
    WScript.Quit 20
Else
    WScript.Echo "RUN_OK|$name"
End If
"@

    $harnessPath = Join-Path $outDir "$name.harness.vbs"
    $stdoutPath = Join-Path $outDir "$name.stdout.txt"
    $stderrPath = Join-Path $outDir "$name.stderr.txt"
    [IO.File]::WriteAllText($harnessPath, $harness, [Text.Encoding]::Unicode)

    $process = Start-Process -FilePath "cscript.exe" -ArgumentList @("//nologo", $harnessPath) -PassThru -NoNewWindow -RedirectStandardOutput $stdoutPath -RedirectStandardError $stderrPath
    $finished = $process.WaitForExit($TimeoutSeconds * 1000)
    if (-not $finished) {
        try { $process.Kill() } catch {}
        $process.WaitForExit() | Out-Null
    }
    $stdout = [IO.File]::ReadAllText($stdoutPath, [Text.Encoding]::Default)
    $stderr = [IO.File]::ReadAllText($stderrPath, [Text.Encoding]::Default)
    $lastLine = (($stdout -split "\r?\n") | Where-Object { $_.Trim().Length -gt 0 } | Select-Object -Last 1)
    $exitCode = if ($finished -and $null -ne $process.ExitCode) { $process.ExitCode } elseif ($finished) { 0 } else { -999 }
    $status = if (-not $finished) { "TIMEOUT" } elseif ($lastLine -like "RUN_OK|*") { "OK" } else { "FAIL" }
    $reason = if ($status -eq "OK") { "" } elseif (-not $finished) { "TIMEOUT_AFTER_${TimeoutSeconds}s" } elseif ($lastLine -like "RUN_ERROR|*") { $lastLine } elseif ($stderr.Trim()) { $stderr.Trim() } else { $lastLine }

    $summary.Add([pscustomobject]@{
        Name = $file.Name
        Sub = $name
        Status = $status
        ExitCode = $exitCode
        Reason = $reason
        Stdout = $stdoutPath
        Stderr = $stderrPath
    })
}

$csvPath = Join-Path $outDir "summary.csv"
$txtPath = Join-Path $outDir "summary.txt"
$summary | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8
$summary | Format-Table -AutoSize | Out-String -Width 240 | Set-Content -LiteralPath $txtPath -Encoding UTF8

$summary | Format-Table -AutoSize
"SUMMARY_CSV=$csvPath"
"SUMMARY_TXT=$txtPath"
