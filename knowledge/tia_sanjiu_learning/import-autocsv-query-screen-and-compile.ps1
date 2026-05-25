param(
    [string]$ImportRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports",
    [string]$OutputRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517"
)

$ErrorActionPreference = "Stop"

function Load-TiaV17Assemblies {
    [System.Reflection.Assembly]::LoadFrom("C:\Program Files\Siemens\Automation\Portal V17\PublicAPI\V17\Siemens.Engineering.dll") | Out-Null
    [System.Reflection.Assembly]::LoadFrom("C:\Program Files\Siemens\Automation\Portal V17\PublicAPI\V17\Siemens.Engineering.Hmi.dll") | Out-Null
}

function Get-SoftwareFromDeviceItem {
    param($DeviceItem, [Type]$SoftwareContainerType)
    $method = $DeviceItem.GetType().GetMethods() |
        Where-Object { $_.Name -eq "GetService" -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 0 } |
        Select-Object -First 1
    if (-not $method) { return $null }
    $service = $method.MakeGenericMethod($SoftwareContainerType).Invoke($DeviceItem, @())
    if ($service) { return $service.Software }
    return $null
}

function Walk-DeviceItems {
    param($Items, [Type]$SoftwareContainerType)
    foreach ($item in $Items) {
        $software = Get-SoftwareFromDeviceItem -DeviceItem $item -SoftwareContainerType $SoftwareContainerType
        if ($software) { $software }
        if ($item.DeviceItems.Count -gt 0) {
            Walk-DeviceItems -Items $item.DeviceItems -SoftwareContainerType $SoftwareContainerType
        }
    }
}

function Compile-HmiTarget {
    param($Hmi)
    $method = $Hmi.GetType().GetMethods() |
        Where-Object { $_.Name -eq "GetService" -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 0 } |
        Select-Object -First 1
    if (-not $method) { throw "HMI target does not expose generic GetService." }
    $provider = $method.MakeGenericMethod([Siemens.Engineering.Compiler.ICompilable]).Invoke($Hmi, @())
    if (-not $provider) { throw "HMI target did not return an ICompilable service." }
    return $provider.Compile()
}

$logDir = Join-Path $OutputRoot "logs"
$verifyDir = Join-Path $OutputRoot "verify"
New-Item -ItemType Directory -Force -Path $logDir, $verifyDir | Out-Null

Load-TiaV17Assemblies
$process = [Siemens.Engineering.TiaPortal]::GetProcesses() |
    Where-Object { $_.Mode.ToString() -eq "WithUserInterface" -and $_.ProjectPath } |
    Select-Object -First 1
if (-not $process) { throw "No open TIA Portal UI process with a project path was found." }

$log = New-Object System.Collections.Generic.List[string]
$tia = $process.Attach()
try {
    $project = $tia.Projects | Select-Object -First 1
    if (-not $project) { throw "No open project in selected TIA process." }

    $softwareContainerType = [type]"Siemens.Engineering.HW.Features.SoftwareContainer"
    $software = foreach ($device in $project.Devices) {
        Walk-DeviceItems -Items $device.DeviceItems -SoftwareContainerType $softwareContainerType
    }
    $hmi = $software | Where-Object { $_.GetType().FullName -eq "Siemens.Engineering.Hmi.HmiTarget" } | Select-Object -First 1
    if (-not $hmi) { throw "No HMI target was found." }

    $log.Add("ProjectName=$($project.Name)")
    $log.Add("ProjectPath=$($project.Path)")
    $log.Add("HmiTarget=$($hmi.Name)")

    $tagTableDir = Join-Path $ImportRoot "tag_tables"
    if (Test-Path -LiteralPath $tagTableDir) {
        foreach ($file in Get-ChildItem -LiteralPath $tagTableDir -Filter "tagtable_*.xml") {
            $hmi.TagFolder.TagTables.Import([System.IO.FileInfo]$file.FullName, [Siemens.Engineering.ImportOptions]::Override) | Out-Null
            $log.Add("IMPORTED_TAG_TABLE=$($file.Name)")
        }
    }

    foreach ($file in Get-ChildItem -LiteralPath (Join-Path $ImportRoot "vbscripts") -Filter "vbscript_*.xml") {
        $hmi.VBScriptFolder.VBScripts.Import([System.IO.FileInfo]$file.FullName, [Siemens.Engineering.ImportOptions]::Override) | Out-Null
        $log.Add("IMPORTED_VBSCRIPT=$($file.Name)")
    }

    foreach ($file in Get-ChildItem -LiteralPath (Join-Path $ImportRoot "screens") -Filter "screen_*.xml") {
        $hmi.ScreenFolder.Screens.Import([System.IO.FileInfo]$file.FullName, [Siemens.Engineering.ImportOptions]::Override) | Out-Null
        $log.Add("IMPORTED_SCREEN=$($file.Name)")
    }

    foreach ($name in @("AutoSegment_CSV", "ReadFile_AutoCSV_DATA1")) {
        $vb = $hmi.VBScriptFolder.VBScripts.Find($name)
        if (-not $vb) { throw "VBScript not found after import: $name" }
        $out = Join-Path $verifyDir ("vbscript_{0}_after_import.xml" -f $name)
        if (Test-Path -LiteralPath $out) { Remove-Item -LiteralPath $out -Force }
        $vb.Export([System.IO.FileInfo]$out, [Siemens.Engineering.ExportOptions]::WithDefaults)
        $log.Add("VERIFY_VBSCRIPT=$name|$out")
    }

    $screen = $hmi.ScreenFolder.Screens.Find("C7_AutoCSV查询")
    if (-not $screen) { throw "Screen not found after import: C7_AutoCSV查询" }
    $screenOut = Join-Path $verifyDir "screen_C7_AutoCSV查询_after_import.xml"
    if (Test-Path -LiteralPath $screenOut) { Remove-Item -LiteralPath $screenOut -Force }
    $screen.Export([System.IO.FileInfo]$screenOut, [Siemens.Engineering.ExportOptions]::WithDefaults)
    $log.Add("VERIFY_SCREEN=C7_AutoCSV查询|$screenOut")

    $result = Compile-HmiTarget -Hmi $hmi
    $log.Add("CompileState=$($result.State)")
    foreach ($message in $result.Messages) {
        $log.Add("CompileMessage=$($message.State)|$($message.Path)|$($message.Description)")
    }

    $project.Save()
    $log.Add("ProjectSaved=True")
}
finally {
    if ($tia) { $tia.Dispose() }
}

$logPath = Join-Path $logDir "import_autocsv_query_screen_and_compile.txt"
$log | Set-Content -LiteralPath $logPath -Encoding UTF8
$log


