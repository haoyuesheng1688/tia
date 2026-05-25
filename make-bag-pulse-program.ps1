param(
    [string]$OutputRoot = ".\bag_pulse_build"
)

$ErrorActionPreference = "Stop"

$dll = "C:\Program Files\Siemens\Automation\Portal V17\PublicAPI\V17\Siemens.Engineering.dll"
if (-not (Test-Path -LiteralPath $dll)) {
    $dll = Get-ChildItem -Path "C:\Program Files\Siemens\Automation" -Recurse -Filter Siemens.Engineering.dll |
        Sort-Object FullName -Descending |
        Select-Object -First 1 -ExpandProperty FullName
}

try {
    Add-Type -Path $dll -ErrorAction Stop
} catch [System.Reflection.ReflectionTypeLoadException] {
    # TIA often reports optional loader exceptions while the PublicAPI types are still usable.
}

$root = Resolve-Path -LiteralPath "."
$outDir = Join-Path $root $OutputRoot
$srcDir = Join-Path $outDir "sources"
$exportDir = Join-Path $outDir "exports"
$logDir = Join-Path $outDir "logs"
New-Item -ItemType Directory -Force -Path $srcDir, $exportDir, $logDir | Out-Null

$sourcePath = Join-Path $srcDir "BagPulseDustCollector_OpennessImport.scl"
$logPath = Join-Path $logDir "bag_pulse_import.log"
$log = New-Object System.Collections.Generic.List[string]

$scl = @'
FUNCTION_BLOCK "FB_BagPulseDustCollector"
{ S7_Optimized_Access := 'TRUE' }
VERSION : 1.0
VAR_INPUT
    Enable : Bool;
    Reset : Bool;
    RunPermit : Bool;
    CleanRequest : Bool;
    DpHigh : Bool;
    DpLow : Bool;
    ContinuousMode : Bool;
    ManualPulse : Bool;
    ManualBag : Int;
    BagCount : Int;
    PulseTime : Time;
    ValveInterval : Time;
    CyclePause : Time;
    Bag1Enabled : Bool;
    Bag2Enabled : Bool;
    Bag3Enabled : Bool;
    Bag4Enabled : Bool;
    Bag1PulseTime : Time;
    Bag2PulseTime : Time;
    Bag3PulseTime : Time;
    Bag4PulseTime : Time;
END_VAR
VAR_OUTPUT
    PulseValve1 : Bool;
    PulseValve2 : Bool;
    PulseValve3 : Bool;
    PulseValve4 : Bool;
    Running : Bool;
    AutoRunning : Bool;
    CycleDone : Bool;
    Busy : Bool;
    Alarm : Bool;
    CurrentBag : Int;
    AlarmCode : Int;
    StepNo : Int;
END_VAR
VAR
    State : Int;
    BagIndex : Int := 1;
    LastManualPulse : Bool;
    PulseTimer : TON_TIME;
    IntervalTimer : TON_TIME;
    PauseTimer : TON_TIME;
    ActivePulseTime : Time;
    AutoRequest : Bool;
    NextFound : Bool;
END_VAR
BEGIN
    #PulseValve1 := FALSE;
    #PulseValve2 := FALSE;
    #PulseValve3 := FALSE;
    #PulseValve4 := FALSE;
    #CycleDone := FALSE;
    #Alarm := FALSE;
    #AlarmCode := 0;

    IF #Reset THEN
        #State := 0;
        #BagIndex := 1;
        #CycleDone := FALSE;
    END_IF;

    IF (#BagCount < 1) OR (#BagCount > 4) THEN
        #State := 90;
        #Alarm := TRUE;
        #AlarmCode := 1;
    END_IF;

    #AutoRequest := (#CleanRequest OR #DpHigh OR #ContinuousMode) AND NOT #DpLow;

    CASE #BagIndex OF
        1:
            #ActivePulseTime := #Bag1PulseTime;
        2:
            #ActivePulseTime := #Bag2PulseTime;
        3:
            #ActivePulseTime := #Bag3PulseTime;
        4:
            #ActivePulseTime := #Bag4PulseTime;
        ELSE
            #ActivePulseTime := #PulseTime;
    END_CASE;

    IF #ActivePulseTime <= T#0MS THEN
        #ActivePulseTime := #PulseTime;
    END_IF;

    #PulseTimer(IN := (#State = 10), PT := #ActivePulseTime);
    #IntervalTimer(IN := (#State = 20), PT := #ValveInterval);
    #PauseTimer(IN := (#State = 30), PT := #CyclePause);

    IF NOT #Enable OR NOT #RunPermit THEN
        #State := 0;
    ELSE
        IF #ManualPulse AND NOT #LastManualPulse THEN
            IF (#ManualBag >= 1) AND (#ManualBag <= #BagCount) THEN
                #BagIndex := #ManualBag;
                #State := 10;
            ELSE
                #State := 90;
                #Alarm := TRUE;
                #AlarmCode := 2;
            END_IF;
        END_IF;

        CASE #State OF
            0:
                IF #AutoRequest THEN
                    #BagIndex := 1;
                    #State := 5;
                END_IF;
            5:
                #NextFound := FALSE;
                CASE #BagIndex OF
                    1:
                        #NextFound := #Bag1Enabled;
                    2:
                        #NextFound := #Bag2Enabled;
                    3:
                        #NextFound := #Bag3Enabled;
                    4:
                        #NextFound := #Bag4Enabled;
                    ELSE
                        #NextFound := FALSE;
                END_CASE;

                IF #NextFound THEN
                    #State := 10;
                ELSE
                    #BagIndex := #BagIndex + 1;
                    IF #BagIndex > #BagCount THEN
                        #State := 30;
                    END_IF;
                END_IF;
            10:
                CASE #BagIndex OF
                    1:
                        #PulseValve1 := TRUE;
                    2:
                        #PulseValve2 := TRUE;
                    3:
                        #PulseValve3 := TRUE;
                    4:
                        #PulseValve4 := TRUE;
                END_CASE;

                IF #PulseTimer.Q THEN
                    #State := 20;
                END_IF;
            20:
                IF #IntervalTimer.Q THEN
                    #BagIndex := #BagIndex + 1;
                    IF #BagIndex > #BagCount THEN
                        #State := 30;
                    ELSE
                        #State := 5;
                    END_IF;
                END_IF;
            30:
                #CycleDone := TRUE;
                IF #ContinuousMode THEN
                    IF #PauseTimer.Q THEN
                        #BagIndex := 1;
                        #State := 5;
                    END_IF;
                ELSE
                    #State := 0;
                END_IF;
            90:
                #Alarm := TRUE;
            ELSE
                #State := 0;
        END_CASE;
    END_IF;

    #LastManualPulse := #ManualPulse;
    #Running := #Enable AND #RunPermit AND (#State <> 0) AND (#State <> 90);
    #AutoRunning := #Running AND #AutoRequest;
    #Busy := (#State = 10) OR (#State = 20) OR (#State = 30);
    #CurrentBag := #BagIndex;
    #StepNo := #State;
END_FUNCTION_BLOCK

DATA_BLOCK "DB_BagPulseDustCollector"
{ S7_Optimized_Access := 'TRUE' }
VERSION : 1.0
"FB_BagPulseDustCollector"
BEGIN
END_DATA_BLOCK

DATA_BLOCK "DB_BagPulseDustCollector_IO"
{ S7_Optimized_Access := 'TRUE' }
VERSION : 1.0
VAR
    Enable : Bool := TRUE;
    ManualBag : Int := 1;
    BagCount : Int := 4;
    PulseTime : Time := T#200MS;
    ValveInterval : Time := T#5S;
    CyclePause : Time := T#30M;
    Bag1Enabled : Bool := TRUE;
    Bag2Enabled : Bool := TRUE;
    Bag3Enabled : Bool := TRUE;
    Bag4Enabled : Bool := TRUE;
    Bag1PulseTime : Time := T#200MS;
    Bag2PulseTime : Time := T#200MS;
    Bag3PulseTime : Time := T#200MS;
    Bag4PulseTime : Time := T#200MS;
    Running : Bool;
    AutoRunning : Bool;
    CycleDone : Bool;
    Busy : Bool;
    Alarm : Bool;
    CurrentBag : Int;
    AlarmCode : Int;
    StepNo : Int;
END_VAR
BEGIN
END_DATA_BLOCK

FUNCTION "FC_BagPulseDustCollector_IO" : Void
{ S7_Optimized_Access := 'TRUE' }
VERSION : 1.0
BEGIN
    "DB_BagPulseDustCollector"(
        Enable := "DC_Enable" AND "DB_BagPulseDustCollector_IO".Enable,
        Reset := "DC_Reset",
        RunPermit := "DC_RunPermit",
        CleanRequest := "DC_CleanRequest",
        DpHigh := "DC_DpHigh",
        DpLow := "DC_DpLow",
        ContinuousMode := "DC_ContinuousMode",
        ManualPulse := "DC_ManualPulse",
        ManualBag := "DB_BagPulseDustCollector_IO".ManualBag,
        BagCount := "DB_BagPulseDustCollector_IO".BagCount,
        PulseTime := "DB_BagPulseDustCollector_IO".PulseTime,
        ValveInterval := "DB_BagPulseDustCollector_IO".ValveInterval,
        CyclePause := "DB_BagPulseDustCollector_IO".CyclePause,
        Bag1Enabled := "DB_BagPulseDustCollector_IO".Bag1Enabled,
        Bag2Enabled := "DB_BagPulseDustCollector_IO".Bag2Enabled,
        Bag3Enabled := "DB_BagPulseDustCollector_IO".Bag3Enabled,
        Bag4Enabled := "DB_BagPulseDustCollector_IO".Bag4Enabled,
        Bag1PulseTime := "DB_BagPulseDustCollector_IO".Bag1PulseTime,
        Bag2PulseTime := "DB_BagPulseDustCollector_IO".Bag2PulseTime,
        Bag3PulseTime := "DB_BagPulseDustCollector_IO".Bag3PulseTime,
        Bag4PulseTime := "DB_BagPulseDustCollector_IO".Bag4PulseTime,
        PulseValve1 => "DC_PulseValve_1",
        PulseValve2 => "DC_PulseValve_2",
        PulseValve3 => "DC_PulseValve_3",
        PulseValve4 => "DC_PulseValve_4",
        Running => "DC_Running",
        AutoRunning => "DC_AutoRunning",
        CycleDone => "DC_CycleDone",
        Busy => "DC_Busy",
        Alarm => "DC_Alarm",
        CurrentBag => "DC_CurrentBag",
        AlarmCode => "DC_AlarmCode",
        StepNo => "DC_StepNo");

    "DB_BagPulseDustCollector_IO".Running := "DC_Running";
    "DB_BagPulseDustCollector_IO".AutoRunning := "DC_AutoRunning";
    "DB_BagPulseDustCollector_IO".CycleDone := "DC_CycleDone";
    "DB_BagPulseDustCollector_IO".Busy := "DC_Busy";
    "DB_BagPulseDustCollector_IO".Alarm := "DC_Alarm";
    "DB_BagPulseDustCollector_IO".CurrentBag := "DC_CurrentBag";
    "DB_BagPulseDustCollector_IO".AlarmCode := "DC_AlarmCode";
    "DB_BagPulseDustCollector_IO".StepNo := "DC_StepNo";
END_FUNCTION
'@

[System.IO.File]::WriteAllText($sourcePath, $scl, [System.Text.UTF8Encoding]::new($false))
$log.Add("SOURCE=$sourcePath")

$process = [Siemens.Engineering.TiaPortal]::GetProcesses() |
    Where-Object { $_.ProjectPath } |
    Select-Object -First 1
if (-not $process) { throw "No open TIA Portal project process found." }

$tia = $process.Attach()
$project = $tia.Projects[0]
$log.Add("PROJECT=$($project.Name)")
$log.Add("PROJECT_PATH=$($project.Path)")

$softwareContainerType = [type]"Siemens.Engineering.HW.Features.SoftwareContainer"
function Get-SoftwareFromDeviceItem {
    param([object]$DeviceItem)
    $method = $DeviceItem.GetType().GetMethod("GetService").MakeGenericMethod($softwareContainerType)
    $container = $method.Invoke($DeviceItem, @())
    if ($container) { return $container.Software }
    return $null
}

function Find-PlcSoftwareInItems {
    param([object]$Items)
    for ($i = 0; $i -lt $Items.Count; $i++) {
        $item = $Items[$i]
        $software = Get-SoftwareFromDeviceItem -DeviceItem $item
        if ($software -and $software.GetType().FullName -eq "Siemens.Engineering.SW.PlcSoftware") {
            return $software
        }
        if ($item.DeviceItems.Count -gt 0) {
            $found = Find-PlcSoftwareInItems -Items $item.DeviceItems
            if ($found) { return $found }
        }
    }
    return $null
}

$plc = $null
for ($d = 0; $d -lt $project.Devices.Count; $d++) {
    $plc = Find-PlcSoftwareInItems -Items $project.Devices[$d].DeviceItems
    if ($plc) { break }
}
if (-not $plc) { throw "PLC software was not found in project." }
$log.Add("PLC=$($plc.Name)")

$tagTableName = "BagPulseDustCollector_IO"
$tagTable = $plc.TagTableGroup.TagTables.Find($tagTableName)
if (-not $tagTable) {
    $tagTable = $plc.TagTableGroup.TagTables.Create($tagTableName)
    $log.Add("CREATED_TAG_TABLE=$tagTableName")
} else {
    $log.Add("EXISTING_TAG_TABLE=$tagTableName")
}

$tags = @(
    @("DC_Enable", "Bool", "%I0.0"),
    @("DC_Reset", "Bool", "%I0.1"),
    @("DC_RunPermit", "Bool", "%I0.2"),
    @("DC_CleanRequest", "Bool", "%I0.3"),
    @("DC_DpHigh", "Bool", "%I0.4"),
    @("DC_DpLow", "Bool", "%I0.5"),
    @("DC_ContinuousMode", "Bool", "%I0.6"),
    @("DC_ManualPulse", "Bool", "%I0.7"),
    @("DC_PulseValve_1", "Bool", "%Q0.0"),
    @("DC_PulseValve_2", "Bool", "%Q0.1"),
    @("DC_PulseValve_3", "Bool", "%Q0.2"),
    @("DC_PulseValve_4", "Bool", "%Q0.3"),
    @("DC_Running", "Bool", "%M120.0"),
    @("DC_AutoRunning", "Bool", "%M120.1"),
    @("DC_CycleDone", "Bool", "%M120.2"),
    @("DC_Busy", "Bool", "%M120.3"),
    @("DC_Alarm", "Bool", "%M120.4"),
    @("DC_CurrentBag", "Int", "%MW122"),
    @("DC_AlarmCode", "Int", "%MW124"),
    @("DC_StepNo", "Int", "%MW126")
)

foreach ($entry in $tags) {
    $existing = $tagTable.Tags.Find($entry[0])
    if (-not $existing) {
        $tagTable.Tags.Create($entry[0], $entry[1], $entry[2]) | Out-Null
        $log.Add("CREATED_TAG=$($entry[0])|$($entry[2])")
    } else {
        $log.Add("EXISTING_TAG=$($entry[0])|$($existing.LogicalAddress)")
    }
}

$sourceName = [System.IO.Path]::GetFileName($sourcePath)
$targetBlockNames = @("FB_BagPulseDustCollector", "DB_BagPulseDustCollector", "DB_BagPulseDustCollector_IO", "FC_BagPulseDustCollector_IO")
$missingTargets = @()
foreach ($blockName in $targetBlockNames) {
    if (-not $plc.BlockGroup.Blocks.Find($blockName)) {
        $missingTargets += $blockName
    }
}

if ($missingTargets.Count -gt 0) {
    $existingSource = $plc.ExternalSourceGroup.ExternalSources.Find($sourceName)
    if ($existingSource) {
        $existingSource.Delete()
        $log.Add("DELETED_OLD_SOURCE=$sourceName")
    }

    $source = $plc.ExternalSourceGroup.ExternalSources.CreateFromFile($sourceName, $sourcePath)
    $log.Add("CREATED_SOURCE=$sourceName")

    $generated = $source.GenerateBlocksFromSource([Siemens.Engineering.SW.ExternalSources.GenerateBlockOption]::KeepOnError)
    $log.Add("GENERATED_COUNT=$($generated.Count)")
    for ($i = 0; $i -lt $generated.Count; $i++) {
        $obj = $generated[$i]
        if (-not $obj) {
            $log.Add("GENERATED=<null>")
            continue
        }
        $nameProp = $obj.GetType().GetProperty("Name")
        $name = if ($nameProp) { $nameProp.GetValue($obj, $null) } else { "<no-name>" }
        $log.Add(("GENERATED={0}|{1}" -f $name, $obj.GetType().Name))
    }
} else {
    $log.Add("SKIPPED_SOURCE_GENERATE=All target blocks already exist")
}

$compilerType = [type]"Siemens.Engineering.Compiler.ICompilable"
function Invoke-Compile {
    param([object]$Object, [string]$Name)
    $provider = $Object.GetType().GetMethod("GetService").MakeGenericMethod($compilerType).Invoke($Object, @())
    if (-not $provider) {
        $log.Add("COMPILE_SKIP=$Name|NoProvider")
        return
    }
    $result = $provider.Compile()
    $log.Add(("COMPILE={0}|State={1}|Messages={2}" -f $Name, $result.State, $result.Messages.Count))
    for ($m = 0; $m -lt $result.Messages.Count; $m++) {
        $msg = $result.Messages[$m]
        $log.Add(("COMPILE_MSG={0}|{1}|{2}" -f $Name, $msg.State, $msg.Description))
    }
}

foreach ($blockName in $targetBlockNames) {
    $block = $plc.BlockGroup.Blocks.Find($blockName)
    if ($block) {
        Invoke-Compile -Object $block -Name $blockName
        $exportPath = Join-Path $exportDir "$blockName.xml"
        $block.Export([System.IO.FileInfo]$exportPath, [Siemens.Engineering.ExportOptions]::WithDefaults)
        $log.Add("EXPORTED=$exportPath")
    } else {
        $log.Add("MISSING_BLOCK=$blockName")
    }
}

Invoke-Compile -Object $plc -Name "PLC_SOFTWARE_$($plc.Name)"

$main = $plc.BlockGroup.Blocks.Find("Main")
if ($main) {
    $mainExport = Join-Path $exportDir "Main_before_bag_pulse.xml"
    $main.Export([System.IO.FileInfo]$mainExport, [Siemens.Engineering.ExportOptions]::WithDefaults)
    $log.Add("MAIN_LEFT_UNCHANGED=Main")
    $log.Add("MAIN_EXPORT=$mainExport")
}

$project.Save()
$log.Add("PROJECT_SAVED=TRUE")
$log | Set-Content -LiteralPath $logPath -Encoding UTF8
$log
