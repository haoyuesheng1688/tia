# WinCC RT Professional 上位机 VB 脚本知识库

本知识库只针对当前项目中的 WinCC RT Professional 上位机脚本，不适用于 TP1200 Comfort 或其它 HMI 类型。

## 范围

- 项目：`说明书`
- 工程路径：`H:\程序优化\B1-赛奥5型\B2-转换的SCL文本 - 副本 (2)\说明书\说明书.ap17`
- HMI 设备：`HMI-5X [SIMATIC PC station]`
- Runtime：`HMI_RT_4 [WinCC RT Professional]`
- 脚本节点：`脚本 -> VB 脚本`
- 本地工作区：`D:\skills\codex\Tia`

## 证据级别

当前已经可靠读到完整源码的模块：

- `DATA_Auto_CSV`
- `Alarm_Auto_CSV`
- `Audit_3Day_CSV`
- `Audit_Auto_CSV`
- `Audit_Write`
- `Create_SQL`
- `ExecuteSQL`
- `GetAuditBackList`
- `MSF1_CSV`
- `MSF1_Load`
- `MSF2_3day_back`
- `MSF2_CSV`
- `MSF2_Load`
- `SQL_Back`

本轮详细审查和升级记录：

- `vb_script_review_2026-05-14.md`

注意：`.bmo` 和 `.bac` 是 RT Professional 编译/运行产物，不是可靠源码。不能二进制 patch，也不能把字符串抽取结果当成源码审查。

## 脚本清单与作用

| VB 块 | 作用判断 | 证据级别 | 说明 |
| --- | --- | --- | --- |
| `DATA_Auto_CSV` | 自动导出变量归档 `DATA1` 到 CSV | 已读源码 | 读取 `DATA1\进风温度` 等归档变量，按时间段查询 WinCC OLE DB，写入 `D:\自动导出数据\归档数据\*.csv`。 |
| `Alarm_Auto_CSV` | 自动导出报警记录 CSV | 已读源码 | 查询 `ALGVIEWEXCHS`，按 `last_back_date_2` 自动导出到 `D:\自动导出数据\报警数据`。 |
| `Audit_3Day_CSV` | 导出近 3 天审计/操作日志 CSV | 已读源码 | 查询 `Audit.dbo.tb1` 最近三天记录，导出到 `D:\自定义导出数据\操作日志`。 |
| `Audit_Auto_CSV` | 自动导出审计/操作日志 CSV | 已读源码 | 按 `last_back_date_1` 和 `back_days` 自动导出操作日志。 |
| `Audit_Write` | 写审计/操作日志 | 已读源码 | 写入 `Audit.dbo.tb1`，字段为时间、用户、操作对象、描述。 |
| `Create_SQL` | 创建 SQL 数据库/表结构 | 已读源码 | 创建 `Audit` 数据库和 `tb1` 表。 |
| `ExecuteSQL` | 通用 SQL 执行函数 | 已读源码 | 被 `Create_SQL` 调用，用于执行 SQL 语句。 |
| `GetAuditBackList` | 获取审计备份文件列表 | 已读源码 | 读取 `D:\SQL数据库备份` 并显示到 `MSF3`。 |
| `MSF1_CSV` | `MSF1` 操作日志导出 CSV | 已读源码 | 按画面时间控件查询 `Audit.dbo.tb1` 并导出 CSV。 |
| `MSF1_Load` | 加载 `MSF1` 操作日志 | 已读源码 | 按画面时间控件查询操作日志并显示到 `MSF1`。 |
| `MSF2_3day_back` | `MSF2` 三天归档加载和导出 | 已读源码 | 查询最近三天 `DATA1` 变量归档，显示到 `MSF2` 并导出 CSV。 |
| `MSF2_CSV` | `MSF2` 当前表格导出 CSV | 已读源码 | 将 `MSF2` 当前显示内容导出到 `D:\自定义导出数据\归档数据`。 |
| `MSF2_Load` | 加载 `MSF2` 变量归档 | 已读源码 | 按画面时间控件查询 `DATA1` 变量归档并显示到 `MSF2`。 |
| `SQL_Back` | SQL 数据库备份 | 已读源码 | 备份 `Audit` 数据库到 `D:\SQL数据库备份`。 |

## `DATA_Auto_CSV` 源码学习

### 功能

`DATA_Auto_CSV` 是变量归档自动导出脚本。逻辑如下：

1. 读取 `SmartTags("last_back_date")` 作为上次导出起点。
2. 读取当前时间 `Now` 作为导出终点。
3. 如果 `DateDiff("d", st, et) < SmartTags("back_days")`，直接退出。
4. 定义归档变量数组 `TagName(0..8)`：
   - `DATA1\进风温度`
   - `DATA1\出风温度`
   - `DATA1\尾气温度`
   - `DATA1\进风高效压差`
   - `DATA1\出风高效压差`
   - `DATA1\布袋压差`
   - `DATA1\塔内压力`
   - `DATA1\管道压力`
   - `DATA1\露点温度`
5. 通过 `WINCCOLEDBProvider.1` 查询 `Tag:R,(...),st,et`。
6. 将查询结果按列拼成 CSV 行。
7. 输出到 `D:\自动导出数据\归档数据\<起止时间>.csv`。
8. 写入 `SmartTags("last_back_date") = DTP2`。

### 关键依赖

- `SmartTags("last_back_date")`
- `SmartTags("back_days")`
- `SmartTags("@DatasourceNameRT")`
- WinCC OLE DB：`Provider=WINCCOLEDBProvider.1`
- 本机路径：`D:\自动导出数据\归档数据`
- 归档名：`DATA1`

## 已发现风险和可能 bug

### 高优先级

1. `On Error Resume Next` 掩盖所有错误  
   数据库连接失败、查询失败、文件创建失败、字段为空都会被吞掉。脚本最后仍可能更新 `last_back_date`，造成漏导。

2. `last_back_date` 在文件写完后无条件更新  
   如果 CSV 写入失败或数据为空，仍会推进导出游标。建议只在确认文件创建、写入、关闭成功后更新。

3. `ListCount = rsCount/(iLen+1)` 依赖所有变量行数完全一致  
   如果某个变量缺样、归档点数量不一致、查询排序变化，CSV 会错列或错行。

4. 按 `ValueID` 切列，隐含依赖查询结果排序  
   当前逻辑假设同一 `ValueID` 连续出现，并且第一列作为时间基准。建议显式校验 `ValueID` 和时间戳，或按时间戳字典合并。

5. 没有检查 `record` 是否成功返回  
   `Set record = comm.Execute` 后直接访问 `record.recordcount`。如果执行失败或返回空对象，错误会被吞掉。

### 中优先级

6. `ReDim strList(ListCount)` 和 `For i=0 To ListCount` 是闭区间  
   会写 `ListCount + 1` 行。当前逻辑可能依靠第 0 行作为首行，但需要明确设计，否则容易多空行。

7. CSV 文件使用 `CreateTextFile(path, True)` 默认编码  
   在中文 Windows 上通常可用，但跨机、跨系统可能乱码。建议明确使用 `ADODB.Stream` 输出 UTF-8 with BOM 或统一规定 GBK。

8. CSV 未做字段转义  
   当前值多为数字，风险低；如果未来写入字符串字段，逗号、引号、换行会破坏 CSV。

9. 输出路径硬编码到 `D:\自动导出数据`  
   如果 D 盘不存在、权限不足或空间不足，会失败且被 `On Error Resume Next` 掩盖。

10. 无运行反馈  
   成功/失败没有 SmartTag 状态、错误码或最近导出文件名，运行维护难定位。

### 低优先级

11. 变量 `j`、`indx`、`RowCount`、`src`、`fCount` 等可能未使用  
   可清理或用作诊断输出。

12. 时间字符串没有补零  
   SQL 查询一般可识别，但可读性和一致性差。建议 `yyyy-MM-dd HH:mm:ss` 固定格式。

## 升级建议

### `DATA_Auto_CSV`

- 增加 `Err.Number` 检查和统一错误出口。
- 只在导出成功后更新 `last_back_date`。
- 增加 `SmartTags("DATA_Back_Status")`、`SmartTags("DATA_Back_LastFile")`、`SmartTags("DATA_Back_Error")` 等状态标签。
- 用字典按时间戳合并不同变量，而不是按 `ValueID` 顺序拼接。
- 用 `ADODB.Stream` 明确输出 UTF-8 CSV。
- 把导出路径、归档名、周期天数做成 HMI 参数。
- 导出完成后记录行数、字段数、耗时。
- 增加空数据处理：无记录时不生成空 CSV，或生成带标题的空文件并提示。

### SQL 类脚本

适用于 `Create_SQL`、`ExecuteSQL`、`SQL_Back`：

- 统一连接字符串管理。
- 所有 SQL 执行函数返回成功/失败、错误号、错误描述。
- 禁止拼接来自操作员输入的 SQL，必须白名单或参数化。
- 备份路径和保留天数参数化。
- 备份前检查磁盘空间，备份后校验文件存在和大小。

### Audit/Alarm 类脚本

适用于 `Alarm_Auto_CSV`、`Audit_Auto_CSV`、`Audit_3Day_CSV`、`Audit_Write`：

- 统一时间窗口：上次导出时间、当前时间、手动补导范围。
- CSV 头部固定，字段名与画面显示一致。
- 写审计记录时包含：用户、动作、对象、旧值、新值、结果、时间。
- 自动导出失败不要推进上次导出时间。
- 三天补导和自动导出应复用同一个核心函数，避免两套逻辑漂移。

### MSF 类脚本

适用于 `MSF1_CSV`、`MSF1_Load`、`MSF2_CSV`、`MSF2_Load`、`MSF2_3day_back`：

- 先确认 `MSF1/MSF2` 的业务含义和画面绑定。
- CSV 导出和 Load 导入应定义同一份字段清单。
- Load 前校验文件格式、字段数量、版本号。
- Load 后给出成功/失败状态，不应静默失败。

## RT Professional 源码采集规则

默认人工交互模式：

1. 用户在 TIA 中打开一个 VB 块。
2. Codex 只读复制当前编辑器文本。
3. 保存到 `knowledge/wincc_rtprofessional_upper/source_exports/<ScriptName>.vbs`。
4. Codex 做结构检查、功能分析、bug 风险和升级建议。
5. 不直接粘贴、不删除、不替换。

已经确认的安全编译方式：

- 先确认当前激活对象就是目标 RT Professional 脚本。
- 发送 `Ctrl+B`。
- 立即检查底部编译输出。
- 不固定等待 30 秒。
- 不默认截图。
- 不默认导出 `.bmo` 快照。

## 待补采源码清单

建议按下面顺序逐个打开并读回：

1. `Create_SQL`
2. `ExecuteSQL`
3. `SQL_Back`
4. `Audit_Write`
5. `Audit_Auto_CSV`
6. `Audit_3Day_CSV`
7. `Alarm_Auto_CSV`
8. `GetAuditBackList`
9. `MSF1_CSV`
10. `MSF1_Load`
11. `MSF2_CSV`
12. `MSF2_Load`
13. `MSF2_3day_back`

优先读 SQL 和 Audit 类，因为它们对数据库安全、数据完整性和追溯性影响最大。
