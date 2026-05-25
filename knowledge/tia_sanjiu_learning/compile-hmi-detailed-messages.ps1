param(
    [string]$OutputRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\compile_detail"
)

$ErrorActionPreference = "Stop"

[System.Reflection.Assembly]::LoadFrom("C:\Program Files\Siemens\Automation\Portal V17\PublicAPI\V17\Siemens.Engineering.dll") | Out-Null
[System.Reflection.Assembly]::LoadFrom("C:\Program Files\Siemens\Automation\Portal V17\PublicAPI\V17\Siemens.Engineering.Hmi.dll") | Out-Null

function Get-ServiceGeneric {
    param($Object, [Type]$ServiceType)
    $method = $Object.GetType().GetMethods() |
        Where-Object { $_.Name -eq "GetService" -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 0 } |
        Select-Object -First 1
    if (-not $method) { return $null }
    return $method.MakeGenericMethod($ServiceType).Invoke($Object, @())
}

function Walk-DeviceItems {
    param($Items, [Type]$SoftwareContainerType)
    foreach ($item in $Items) {
        $service = Get-ServiceGeneric -Object $item -ServiceType $SoftwareContainerType
        if ($service) { $service.Software }
        if ($item.DeviceItems.Count -gt 0) {
            Walk-DeviceItems -Items $item.DeviceItems -SoftwareContainerType $SoftwareContainerType
        }
    }
}

function Add-Message {
    param($Message, [System.Collections.Generic.List[string]]$Lines, [string]$Indent = "")
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($prop in $Message.GetType().GetProperties()) {
        try {
            $value = $prop.GetValue($Message, $null)
            if ($null -ne $value -and $prop.Name -ne "Messages") {
                $parts.Add("$($prop.Name)=$value")
            }
        } catch {}
    }
    $Lines.Add($Indent + ($parts -join " | "))
    try {
        foreach ($child in $Message.Messages) {
            Add-Message -Message $child -Lines $Lines -Indent ($Indent + "  ")
        }
    } catch {}
}

New-Item -ItemType Directory -Force -Path $OutputRoot | Out-Null
$log = New-Object System.Collections.Generic.List[string]

$process = [Siemens.Engineering.TiaPortal]::GetProcesses() |
    Where-Object { $_.Mode.ToString() -eq "WithUserInterface" -and $_.ProjectPath } |
    Select-Object -First 1
if (-not $process) { throw "No open TIA Portal UI process with project path." }

$tia = $process.Attach()
try {
    $project = $tia.Projects | Select-Object -First 1
    $log.Add("Project=$($project.Name)|$($project.Path)")
    $softwareContainerType = [type]"Siemens.Engineering.HW.Features.SoftwareContainer"
    $software = foreach ($device in $project.Devices) {
        Walk-DeviceItems -Items $device.DeviceItems -SoftwareContainerType $softwareContainerType
    }
    $hmi = $software | Where-Object { $_.GetType().FullName -eq "Siemens.Engineering.Hmi.HmiTarget" } | Select-Object -First 1
    if (-not $hmi) { throw "HMI target not found." }
    $log.Add("Hmi=$($hmi.Name)")
    $compiler = Get-ServiceGeneric -Object $hmi -ServiceType ([Siemens.Engineering.Compiler.ICompilable])
    $result = $compiler.Compile()
    $log.Add("CompileState=$($result.State)")
    foreach ($message in $result.Messages) {
        Add-Message -Message $message -Lines $log
    }
}
finally {
    if ($tia) { $tia.Dispose() }
}

$path = Join-Path $OutputRoot "compile_hmi_detailed_messages.txt"
$log | Set-Content -LiteralPath $path -Encoding UTF8
$log
