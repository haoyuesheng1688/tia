param(
    [string]$OutputRoot = (Join-Path $PSScriptRoot "smoke")
)

$ErrorActionPreference = "Stop"

$OutputRoot = [IO.Path]::GetFullPath($OutputRoot)
New-Item -ItemType Directory -Force -Path $OutputRoot | Out-Null

$dispatcher = [IO.File]::ReadAllText((Join-Path $PSScriptRoot "Run_External_VB.vbs"), [Text.Encoding]::UTF8)

$harness = @"
Class RuntimeStub
    Public Sub Trace(ByVal msg)
        WScript.Echo Replace(msg, vbCrLf, "")
    End Sub
End Class

Dim HMIRuntime
Set HMIRuntime = New RuntimeStub

Dim CodexFunctionName

Function SmartTags(ByVal name)
    If name = "VB_FunctionName" Then
        SmartTags = CodexFunctionName
    Else
        SmartTags = ""
    End If
End Function

$dispatcher

CodexFunctionName = "haoyue1_run"
Run_External_VB

CodexFunctionName = "haoyue2_run"
Run_External_VB
"@

$harnessPath = Join-Path $OutputRoot "run_external_vb_dispatcher_smoke.vbs"
$stdoutPath = Join-Path $OutputRoot "run_external_vb_dispatcher_smoke.stdout.txt"
$stderrPath = Join-Path $OutputRoot "run_external_vb_dispatcher_smoke.stderr.txt"

[IO.File]::WriteAllText($harnessPath, $harness, [Text.Encoding]::Unicode)

$process = Start-Process -FilePath "cscript.exe" -ArgumentList @("//nologo", $harnessPath) -NoNewWindow -Wait -PassThru -RedirectStandardOutput $stdoutPath -RedirectStandardError $stderrPath
$stdout = [IO.File]::ReadAllText($stdoutPath, [Text.Encoding]::Default)
$stderr = [IO.File]::ReadAllText($stderrPath, [Text.Encoding]::Default)

if ($process.ExitCode -ne 0) {
    throw "dispatcher smoke failed with exit code $($process.ExitCode). STDERR=$stderr STDOUT=$stdout"
}

if ($stdout -notmatch "Ext_haoyue1 OK from VIP\\VB") {
    throw "Missing haoyue1 dispatcher success trace. STDOUT=$stdout"
}

if ($stdout -notmatch "Ext_haoyue2 OK from VIP\\VB") {
    throw "Missing haoyue2 dispatcher success trace. STDOUT=$stdout"
}

"DISPATCHER_SMOKE=OK"
"HARNESS=$harnessPath"
"STDOUT=$stdoutPath"
$stdout.Trim()
