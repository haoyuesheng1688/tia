param(
    [string]$OutputRoot = ".\bag_pulse_build"
)

$ErrorActionPreference = "Stop"

$root = Resolve-Path -LiteralPath "."
$srcDir = Join-Path $root "$OutputRoot\sources"
$exportDir = Join-Path $root "$OutputRoot\exports"
$logDir = Join-Path $root "$OutputRoot\logs"
New-Item -ItemType Directory -Force -Path $srcDir, $exportDir, $logDir | Out-Null

$sourcePath = Join-Path $srcDir "BagPulseDustCollector_MainCaller.scl"
$scl = @'
FUNCTION "FC_BagPulseDustCollector_MainCaller" : Void
{ S7_Optimized_Access := 'TRUE' }
VERSION : 1.0
BEGIN
    "FC_BagPulseDustCollector_IO"();
END_FUNCTION
'@
[System.IO.File]::WriteAllText($sourcePath, $scl, [System.Text.UTF8Encoding]::new($false))

$dll = "C:\Program Files\Siemens\Automation\Portal V17\PublicAPI\V17\Siemens.Engineering.dll"
try {
    Add-Type -Path $dll -ErrorAction Stop
} catch [System.Reflection.ReflectionTypeLoadException] {
}

$log = New-Object System.Collections.Generic.List[string]
$tia = ([Siemens.Engineering.TiaPortal]::GetProcesses() | Where-Object { $_.ProjectPath } | Select-Object -First 1).Attach()
$project = $tia.Projects[0]
$softwareContainerType = [type]"Siemens.Engineering.HW.Features.SoftwareContainer"
$plcItem = $project.Devices[0].DeviceItems[1]
$plc = $plcItem.GetType().GetMethod("GetService").MakeGenericMethod($softwareContainerType).Invoke($plcItem, @()).Software

$blockName = "FC_BagPulseDustCollector_MainCaller"
$block = $plc.BlockGroup.Blocks.Find($blockName)
if (-not $block) {
    $sourceName = [System.IO.Path]::GetFileName($sourcePath)
    $oldSource = $plc.ExternalSourceGroup.ExternalSources.Find($sourceName)
    if ($oldSource) { $oldSource.Delete() }
    $source = $plc.ExternalSourceGroup.ExternalSources.CreateFromFile($sourceName, $sourcePath)
    $source.GenerateBlocksFromSource([Siemens.Engineering.SW.ExternalSources.GenerateBlockOption]::KeepOnError) | Out-Null
    $block = $plc.BlockGroup.Blocks.Find($blockName)
    $log.Add("CREATED_BLOCK=$blockName")
} else {
    $log.Add("EXISTING_BLOCK=$blockName")
}

$compilerType = [type]"Siemens.Engineering.Compiler.ICompilable"
$result = $block.GetType().GetMethod("GetService").MakeGenericMethod($compilerType).Invoke($block, @()).Compile()
$log.Add(("COMPILE={0}|State={1}|Messages={2}" -f $blockName, $result.State, $result.Messages.Count))
for ($i = 0; $i -lt $result.Messages.Count; $i++) {
    $msg = $result.Messages[$i]
    $log.Add(("COMPILE_MSG={0}|{1}|{2}" -f $blockName, $msg.State, $msg.Description))
}

$exportPath = Join-Path $exportDir "$blockName.xml"
$block.Export([System.IO.FileInfo]$exportPath, [Siemens.Engineering.ExportOptions]::WithDefaults)
$project.Save()

$log.Add("EXPORTED=$exportPath")
$log.Add("PROJECT_SAVED=TRUE")
$logPath = Join-Path $logDir "main_caller.log"
$log | Set-Content -LiteralPath $logPath -Encoding UTF8
$log
