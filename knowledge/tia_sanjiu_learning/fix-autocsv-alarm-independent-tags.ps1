param(
    [string]$OutputRoot = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517",
    [string]$AuditTagTemplate = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\pre_export\exports\tag_tables\tagtable_操作日志.xml",
    [string]$AlarmScriptXml = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports\vbscripts\vbscript_ReadFile_AutoCSV_Alarm.xml",
    [string]$AlarmScreenXml = "D:\skills\codex\Tia\knowledge\tia_sanjiu_learning\tp1200_autocsv_query_20260517\imports\screens\screen_C9_AutoCSV报警记录.xml"
)

$ErrorActionPreference = "Stop"
$tagDir = Join-Path $OutputRoot "imports\tag_tables"
New-Item -ItemType Directory -Force -Path $tagDir | Out-Null

$tagText = Get-Content -LiteralPath $AuditTagTemplate -Raw -Encoding UTF8
$tagText = $tagText.Replace("<Name>操作日志</Name>", "<Name>AutoCSV报警记录</Name>")
$tagText = $tagText.Replace("Audit_编号", "Alarm_编号")
$tagText = $tagText.Replace("Audit_时间", "Alarm_时间")
$tagText = $tagText.Replace("Audit_用户", "Alarm_来源")
$tagText = $tagText.Replace("Audit_对象", "Alarm_对象")
$tagText = $tagText.Replace("Audit_描述", "Alarm_描述")
$tagOut = Join-Path $tagDir "tagtable_AutoCSV报警记录.xml"
$tagText | Set-Content -LiteralPath $tagOut -Encoding UTF8

[xml]$script = Get-Content -LiteralPath $AlarmScriptXml -Raw -Encoding UTF8
$code = $script.SelectSingleNode("//Code").InnerText
$code = $code.Replace('SmartTags("Audit_编号" & i)', 'SmartTags("Alarm_编号" & i)')
$code = $code.Replace('SmartTags("Audit_时间" & i)', 'SmartTags("Alarm_时间" & i)')
$code = $code.Replace('SmartTags("Audit_用户" & i)', 'SmartTags("Alarm_来源" & i)')
$code = $code.Replace('SmartTags("Audit_对象" & i)', 'SmartTags("Alarm_对象" & i)')
$code = $code.Replace('SmartTags("Audit_描述" & i)', 'SmartTags("Alarm_描述" & i)')
$script.SelectSingleNode("//Code").InnerText = $code
$script.Save($AlarmScriptXml)

$screenText = Get-Content -LiteralPath $AlarmScreenXml -Raw -Encoding UTF8
$screenText = $screenText.Replace("Audit_编号", "Alarm_编号")
$screenText = $screenText.Replace("Audit_时间", "Alarm_时间")
$screenText = $screenText.Replace("Audit_用户", "Alarm_来源")
$screenText = $screenText.Replace("Audit_对象", "Alarm_对象")
$screenText = $screenText.Replace("Audit_描述", "Alarm_描述")
$screenText = $screenText.Replace("<p>用户</p>", "<p>来源</p>")
$screenText = $screenText.Replace("<p>AutoCSV操作日志</p>", "<p>AutoCSV报警记录</p>")
$screenText | Set-Content -LiteralPath $AlarmScreenXml -Encoding UTF8

"TAG_TABLE=$tagOut"
"UPDATED_SCRIPT=$AlarmScriptXml"
"UPDATED_SCREEN=$AlarmScreenXml"

