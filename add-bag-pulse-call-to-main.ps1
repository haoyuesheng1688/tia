param(
    [string]$OutputRoot = ".\bag_pulse_build"
)

$ErrorActionPreference = "Stop"

$root = Resolve-Path -LiteralPath "."
$sourceMain = Join-Path $root "$OutputRoot\exports\Main_before_bag_pulse.xml"
$importDir = Join-Path $root "$OutputRoot\imports"
$exportDir = Join-Path $root "$OutputRoot\exports"
$logDir = Join-Path $root "$OutputRoot\logs"
New-Item -ItemType Directory -Force -Path $importDir, $exportDir, $logDir | Out-Null

$patchedMain = Join-Path $importDir "Main_with_bag_pulse_call.xml"
$afterMain = Join-Path $exportDir "Main_after_bag_pulse_call.xml"
$logPath = Join-Path $logDir "main_bag_pulse_call.log"

$text = [System.IO.File]::ReadAllText($sourceMain, [System.Text.Encoding]::UTF8)
if ($text -notmatch "FC_BagPulseDustCollector_IO") {
$insert = @"
  <Access Scope="Call" UId="29">
    <CallInfo UId="30" BlockType="FC">
      <Instance Scope="GlobalVariable" UId="31">
        <Component Name="FC_BagPulseDustCollector_IO" UId="32" />
      </Instance>
      <Token Text="(" UId="33" />
      <Token Text=")" UId="34" />
    </CallInfo>
  </Access>
  <Token Text=";" UId="35" />
  <NewLine Num="1" UId="36" />
"@
    $text = $text -replace '  <NewLine Num="1" UId="28" />\r?\n</StructuredText>', ("  <NewLine Num=""1"" UId=""28"" />" + [Environment]::NewLine + $insert + "</StructuredText>")
}
[System.IO.File]::WriteAllText($patchedMain, $text, [System.Text.UTF8Encoding]::new($false))

$dll = "C:\Program Files\Siemens\Automation\Portal V17\PublicAPI\V17\Siemens.Engineering.dll"
try {
    Add-Type -Path $dll -ErrorAction Stop
} catch [System.Reflection.ReflectionTypeLoadException] {
}

$log = New-Object System.Collections.Generic.List[string]
$process = [Siemens.Engineering.TiaPortal]::GetProcesses() |
    Where-Object { $_.ProjectPath } |
    Select-Object -First 1
if (-not $process) { throw "No open TIA Portal project process found." }

$tia = $process.Attach()
$project = $tia.Projects[0]
$softwareContainerType = [type]"Siemens.Engineering.HW.Features.SoftwareContainer"
$plcItem = $project.Devices[0].DeviceItems[1]
$plc = $plcItem.GetType().GetMethod("GetService").MakeGenericMethod($softwareContainerType).Invoke($plcItem, @()).Software

$log.Add("PROJECT=$($project.Name)")
$log.Add("PLC=$($plc.Name)")
$log.Add("IMPORT_MAIN=$patchedMain")
$plc.BlockGroup.Blocks.Import([System.IO.FileInfo]$patchedMain, [Siemens.Engineering.ImportOptions]::Override) | Out-Null

$compilerType = [type]"Siemens.Engineering.Compiler.ICompilable"
function Invoke-Compile {
    param([object]$Object, [string]$Name)
    $provider = $Object.GetType().GetMethod("GetService").MakeGenericMethod($script:compilerType).Invoke($Object, @())
    $result = $provider.Compile()
    $script:log.Add(("COMPILE={0}|State={1}|Messages={2}" -f $Name, $result.State, $result.Messages.Count))
    for ($i = 0; $i -lt $result.Messages.Count; $i++) {
        $msg = $result.Messages[$i]
        $script:log.Add(("COMPILE_MSG={0}|{1}|{2}" -f $Name, $msg.State, $msg.Description))
    }
}

$main = $plc.BlockGroup.Blocks.Find("Main")
Invoke-Compile -Object $main -Name "Main"
Invoke-Compile -Object $plc -Name "PLC_SOFTWARE_$($plc.Name)"
$main.Export([System.IO.FileInfo]$afterMain, [Siemens.Engineering.ExportOptions]::WithDefaults)
$project.Save()

$log.Add("MAIN_AFTER_EXPORT=$afterMain")
$log.Add("PROJECT_SAVED=TRUE")
$log | Set-Content -LiteralPath $logPath -Encoding UTF8
$log
