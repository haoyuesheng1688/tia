param(
    [string]$OutputRoot = ".\tia_remove_inlet_temp_p"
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

function Remove-Nodes {
    param([xml]$Xml, [System.Xml.XmlNodeList]$Nodes)
    $count = 0
    $copy = @($Nodes)
    foreach ($node in $copy) {
        if ($node -and $node.ParentNode) {
            [void]$node.ParentNode.RemoveChild($node)
            $count++
        }
    }
    return $count
}

function Set-AttributeText {
    param($Node, [string]$Name, [string]$Value)
    $target = $Node.SelectSingleNode(".//*[local-name()='$Name']")
    if ($target) { $target.InnerText = $Value }
}

function Remove-DisplayTags {
    param([string]$SourcePath, [string]$TargetPath)
    [xml]$xml = Get-Content -LiteralPath $SourcePath -Raw -Encoding UTF8
    $nodes = $xml.SelectNodes("//*[local-name()='Hmi.Tag.Tag'][*[local-name()='AttributeList']/*[local-name()='Name' and starts-with(text(),'data_进风温度P_')]]")
    $removed = Remove-Nodes -Xml $xml -Nodes $nodes
    $xml.Save($TargetPath)
    return $removed
}

function Update-VbScript {
    param([string]$SourcePath, [string]$TargetPath)
    $text = Get-Content -LiteralPath $SourcePath -Raw -Encoding UTF8

    $text = [regex]::Replace(
        $text,
        '(?ms)^\s*If field2\(0\) = "PV_JF进风温度P" Then\s*\r?\n\s*data_8\(Find1-1\) = field2\(2\)\s*\r?\n\s*End If\s*\r?\n?',
        ''
    )
    $text = [regex]::Replace(
        $text,
        '(?m)^\s*Dim data_8\(99999\)\s*\r?\n?',
        ''
    )
    $text = [regex]::Replace(
        $text,
        '(?m)^\s*SmartTags\("data_进风温度P_" &amp; i\) =data_8\(startLines \+ i-1\)\s*\r?\n?',
        ''
    )
    $text = [regex]::Replace(
        $text,
        '(?m)^\s*SmartTags\("data_进风温度P_" &amp; i\) = 0\.0\s*\r?\n?',
        ''
    )

    Set-Content -LiteralPath $TargetPath -Value $text -Encoding UTF8
}

function Remove-ScreenColumn {
    param([string]$SourcePath, [string]$TargetPath)
    [xml]$xml = Get-Content -LiteralPath $SourcePath -Raw -Encoding UTF8

    $removedHeader = Remove-Nodes -Xml $xml -Nodes $xml.SelectNodes("//*[local-name()='Hmi.Screen.TextField'][*[local-name()='AttributeList']/*[local-name()='ObjectName' and text()='文本域_进风温度P']]")
    $removedFields = Remove-Nodes -Xml $xml -Nodes $xml.SelectNodes("//*[local-name()='Hmi.Screen.IOField'][*[local-name()='AttributeList']/*[local-name()='ObjectName' and starts-with(text(),'IO Field_进风温度P_')]]")

    foreach ($buttonName in @("按钮_10", "按钮_11")) {
        $button = $xml.SelectSingleNode("//*[local-name()='AttributeList'][*[local-name()='ObjectName' and text()='$buttonName']]")
        if ($button) {
            $left = $button.SelectSingleNode("*[local-name()='Left']")
            if ($left -and $left.InnerText -eq "1174") { $left.InnerText = "1084" }
        }
    }

    $xml.Save($TargetPath)
    return @{
        Header = $removedHeader
        Fields = $removedFields
    }
}

$OutputRoot = [System.IO.Path]::GetFullPath($OutputRoot)
$exportDir = Join-Path $OutputRoot "exports"
$advancedExportDir = Join-Path $OutputRoot "advanced\exports"
$importDir = Join-Path $OutputRoot "imports"
$verifyDir = Join-Path $OutputRoot "verify"
$logDir = Join-Path $OutputRoot "logs"
New-Item -ItemType Directory -Force -Path $importDir, $verifyDir, $logDir | Out-Null

$tagSource = Join-Path $exportDir "tag_tables\tagtable_变量归档.xml"
$scriptSource = Join-Path $advancedExportDir "vbscript_ReadFile_DATA1.xml"
$screenSource = Join-Path $exportDir "screens\screen_C1_数据记录.xml"
$tagImport = Join-Path $importDir "tagtable_变量归档_without_进风温度P.xml"
$scriptImport = Join-Path $importDir "vbscript_ReadFile_DATA1_without_进风温度P.xml"
$screenImport = Join-Path $importDir "screen_C1_数据记录_without_进风温度P.xml"

$log = New-Object System.Collections.Generic.List[string]
$removedTags = Remove-DisplayTags -SourcePath $tagSource -TargetPath $tagImport
Update-VbScript -SourcePath $scriptSource -TargetPath $scriptImport
$screenRemoved = Remove-ScreenColumn -SourcePath $screenSource -TargetPath $screenImport
$log.Add("REMOVED_DISPLAY_TAGS=$removedTags")
$log.Add("REMOVED_SCREEN_HEADER=$($screenRemoved.Header)")
$log.Add("REMOVED_SCREEN_IOFIELDS=$($screenRemoved.Fields)")

Load-TiaV17Assemblies
$process = [Siemens.Engineering.TiaPortal]::GetProcesses() |
    Where-Object { $_.Mode.ToString() -eq "WithUserInterface" -and $_.ProjectPath } |
    Select-Object -First 1
if (-not $process) { throw "No open TIA Portal UI process with a project path was found." }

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

    $hmi.TagFolder.TagTables.Import([System.IO.FileInfo]$tagImport, [Siemens.Engineering.ImportOptions]::Override) | Out-Null
    $log.Add("IMPORTED_TAG_TABLE=变量归档")

    $hmi.VBScriptFolder.VBScripts.Import([System.IO.FileInfo]$scriptImport, [Siemens.Engineering.ImportOptions]::Override) | Out-Null
    $log.Add("IMPORTED_VBSCRIPT=ReadFile_DATA1")

    $hmi.ScreenFolder.Screens.Import([System.IO.FileInfo]$screenImport, [Siemens.Engineering.ImportOptions]::Override) | Out-Null
    $log.Add("IMPORTED_SCREEN=C1_数据记录")

    $compilerType = [type]"Siemens.Engineering.Compiler.ICompilable"
    $method = $hmi.GetType().GetMethods() |
        Where-Object { $_.Name -eq "GetService" -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 0 } |
        Select-Object -First 1
    $compiler = $method.MakeGenericMethod($compilerType).Invoke($hmi, @())
    $result = $compiler.Compile()
    $log.Add("CompileState=$($result.State)")
    foreach ($message in $result.Messages) {
        $log.Add("CompileMessage=$($message.State)|$($message.Path)|$($message.Description)")
    }

    $tagVerify = Join-Path $verifyDir "tagtable_变量归档_after_remove_进风温度P.xml"
    $scriptVerify = Join-Path $verifyDir "vbscript_ReadFile_DATA1_after_remove_进风温度P.xml"
    $screenVerify = Join-Path $verifyDir "screen_C1_数据记录_after_remove_进风温度P.xml"
    foreach ($path in @($tagVerify, $scriptVerify, $screenVerify)) {
        if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
    }

    $hmi.TagFolder.TagTables.Find("变量归档").Export([System.IO.FileInfo]$tagVerify, [Siemens.Engineering.ExportOptions]::WithDefaults)
    $hmi.VBScriptFolder.VBScripts.Find("ReadFile_DATA1").Export([System.IO.FileInfo]$scriptVerify, [Siemens.Engineering.ExportOptions]::WithDefaults)
    $hmi.ScreenFolder.Screens.Find("C1_数据记录").Export([System.IO.FileInfo]$screenVerify, [Siemens.Engineering.ExportOptions]::WithDefaults)

    $project.Save()
    $log.Add("VERIFY_TAG_EXPORT=$tagVerify")
    $log.Add("VERIFY_VBSCRIPT_EXPORT=$scriptVerify")
    $log.Add("VERIFY_SCREEN_EXPORT=$screenVerify")
    $log.Add("ProjectSaved=True")
}
finally {
    if ($tia) { $tia.Dispose() }
}

$logPath = Join-Path $logDir "remove_data1_inlet_temp_p.txt"
$log | Set-Content -LiteralPath $logPath -Encoding UTF8
$log


