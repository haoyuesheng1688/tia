param(
    [string]$OutputRoot = (Join-Path $PSScriptRoot "smoke")
)

$ErrorActionPreference = "Stop"

$OutputRoot = [IO.Path]::GetFullPath($OutputRoot)
New-Item -ItemType Directory -Force -Path $OutputRoot | Out-Null

$loader = [IO.File]::ReadAllText((Join-Path $PSScriptRoot "Load_All_External_Scripts.vbs"), [Text.Encoding]::UTF8)
$haoyue1 = [IO.File]::ReadAllText((Join-Path $PSScriptRoot "haoyue1.vbs"), [Text.Encoding]::UTF8)
$haoyue2 = [IO.File]::ReadAllText((Join-Path $PSScriptRoot "haoyue2.vbs"), [Text.Encoding]::UTF8)

$harness = @"
Class RuntimeStub
    Public Sub Trace(ByVal msg)
        WScript.Echo Replace(msg, vbCrLf, "")
    End Sub
End Class

Dim HMIRuntime
Set HMIRuntime = New RuntimeStub

$loader

$haoyue1

$haoyue2

haoyue1
haoyue2
"@

$harnessPath = Join-Path $OutputRoot "run_external_vb_loader_smoke.vbs"
$stdoutPath = Join-Path $OutputRoot "run_external_vb_loader_smoke.stdout.txt"
$stderrPath = Join-Path $OutputRoot "run_external_vb_loader_smoke.stderr.txt"

[IO.File]::WriteAllText($harnessPath, $harness, [Text.Encoding]::Unicode)

$process = Start-Process -FilePath "cscript.exe" -ArgumentList @("//nologo", $harnessPath) -NoNewWindow -Wait -PassThru -RedirectStandardOutput $stdoutPath -RedirectStandardError $stderrPath
$stdout = [IO.File]::ReadAllText($stdoutPath, [Text.Encoding]::Default)
$stderr = [IO.File]::ReadAllText($stderrPath, [Text.Encoding]::Default)

if ($process.ExitCode -ne 0) {
    throw "cscript smoke failed with exit code $($process.ExitCode). STDERR=$stderr STDOUT=$stdout"
}

if ($stdout -notmatch "haoyue1 external call OK: Ext_haoyue1 OK from VIP\\VB") {
    throw "Missing haoyue1 success trace. STDOUT=$stdout"
}

if ($stdout -notmatch "haoyue2 external call OK: Ext_haoyue2 OK from VIP\\VB") {
    throw "Missing haoyue2 success trace. STDOUT=$stdout"
}

"CSCRIPT_SMOKE=OK"
"HARNESS=$harnessPath"
"STDOUT=$stdoutPath"
$stdout.Trim()
