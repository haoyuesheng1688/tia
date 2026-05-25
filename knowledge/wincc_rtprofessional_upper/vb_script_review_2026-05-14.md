# WinCC RT Professional VB 脚本审查与升级记录

记录日期：2026-05-14

适用范围：仅适用于当前项目 `HMI-5X [SIMATIC PC station] -> HMI_RT_4 [WinCC RT Professional]` 的上位机 VB 脚本。

## 处理原则

- 采用 RT Professional 默认交互模式：Codex 只读回源码、分析、给出可粘贴代码；用户手动粘贴并编译。
- 不直接改写 TIA Portal 编辑器内容。
- 不用 `.bmo/.bac` 反推源码；以 TIA 编辑器读回的 `.vbs` 文本为准。
- 已读源码保存在 `source_exports/`。
- 编译由用户在激活对应 RT Professional 脚本后执行，用户反馈本轮已给出的脚本编译无问题。

## 已读源码清单

| 脚本 | 源码文件 | 功能归类 | 本轮状态 |
| --- | --- | --- | --- |
| `DATA_Auto_CSV` | `source_exports/DATA_Auto_CSV.vbs` | 自动导出变量归档 | 已升级并编译通过 |
| `Alarm_Auto_CSV` | `source_exports/Alarm_Auto_CSV.vbs` | 自动导出报警记录 | 已给最小修复版和增强版 |
| `Audit_3Day_CSV` | `source_exports/Audit_3Day_CSV.vbs` | 最近三天操作日志导出 | 已给升级版 |
| `Audit_Auto_CSV` | `source_exports/Audit_Auto_CSV.vbs` | 自动操作日志导出 | 已给升级版 |
| `Audit_Write` | `source_exports/Audit_Write.vbs` | 写入操作日志 | 已给升级版 |
| `Create_SQL` | `source_exports/Create_SQL.vbs` | 创建 Audit 数据库和 tb1 表 | 已给升级版 |
| `ExecuteSQL` | `source_exports/ExecuteSQL.vbs` | 通用 SQL 执行器 | 已给升级版 |
| `GetAuditBackList` | `source_exports/GetAuditBackList.vbs` | 显示 SQL 备份文件列表 | 已给升级版 |
| `MSF1_CSV` | `source_exports/MSF1_CSV.vbs` | 按画面时间导出操作日志 | 已给升级版 |
| `MSF1_Load` | `source_exports/MSF1_Load.vbs` | 按画面时间加载操作日志到 MSF1 | 已给升级版 |
| `MSF2_3day_back` | `source_exports/MSF2_3day_back.vbs` | 最近三天归档数据加载并导出 | 已给升级版 |
| `MSF2_CSV` | `source_exports/MSF2_CSV.vbs` | 导出 MSF2 当前表格数据 | 已给升级版 |
| `MSF2_Load` | `source_exports/MSF2_Load.vbs` | 按画面时间加载变量归档到 MSF2 | 已给升级版 |
| `SQL_Back` | `source_exports/SQL_Back.vbs` | 备份 Audit SQL 数据库 | 已给升级版 |

## 功能链路

### 变量归档链路

- `DATA_Auto_CSV`：定时或计划任务触发，按 `last_back_date` 到当前时间自动导出 `DATA1` 变量归档。
- `MSF2_Load`：按画面选择的起止时间，查询 `DATA1` 变量归档并显示到 `MSF2`。
- `MSF2_CSV`：把当前 `MSF2` 表格内容导出为 CSV。
- `MSF2_3day_back`：自动查询最近三天 `DATA1` 变量归档，显示到 `MSF2` 并导出 CSV。

当前 `DATA1` 字段：

1. `进风温度`
2. `出风温度`
3. `尾气温度`
4. `进风高效压差`
5. `出风高效压差`
6. `布袋压差`
7. `塔内压力`
8. `管道压力`
9. `露点温度`

称重仪字段曾用于正向/反向验证。当前反向验证后，源码保持 9 个字段，不含 `DATA1\称重仪`。

### 报警记录链路

- `Alarm_Auto_CSV`：按 `last_back_date_2` 和 `back_days` 自动导出报警记录。
- 查询对象：`ALARMVIEWEX:SELECT * FROM ALGVIEWEXCHS ...`
- 输出路径：`D:\自动导出数据\报警数据`
- 关键字段：`DateTime`、`Text1`

增强版建议新增内部变量：

- `Alarm_Back_Status`
- `Alarm_Back_LastFile`
- `Alarm_Back_LastCount`
- `Alarm_Back_Error`

这些变量用于运行状态、最后导出文件、条数、错误信息闭环。

### 操作日志链路

- `Create_SQL`：创建 `Audit` 数据库和 `dbo.tb1` 表。
- `ExecuteSQL`：供 `Create_SQL` 调用的通用 SQL 执行函数。
- `Audit_Write`：向 `Audit.dbo.tb1` 写入操作日志。
- `Audit_Auto_CSV`：按 `last_back_date_1` 和 `back_days` 自动导出操作日志。
- `Audit_3Day_CSV`：导出最近三天操作日志。
- `MSF1_Load`：按画面起止时间加载操作日志到 `MSF1`。
- `MSF1_CSV`：按画面起止时间导出操作日志 CSV。

`tb1` 字段含义：

| 字段 | 含义 |
| --- | --- |
| `ID` | 自增编号 |
| `DT` | 操作时间 |
| `Us` | 当前用户 |
| `ob` | 操作对象 |
| `txt` | 操作描述 |

### SQL 备份链路

- `SQL_Back`：备份 `Audit` 数据库到 `D:\SQL数据库备份\Audit_yyyyMMdd_HHmmss.bak`。
- `GetAuditBackList`：枚举 `D:\SQL数据库备份` 下文件，并显示到 `MSF3`。

## 共性 bug 与升级策略

### 错误处理

原脚本普遍使用 `On Error Resume Next`，但很多地方没有在关键步骤后检查 `Err.Number`。升级策略：

- 数据库连接后立即检查。
- SQL 查询或执行后立即检查。
- 文件夹创建和 CSV 创建后立即检查。
- 失败时不要继续执行后续“成功”逻辑。
- 清理对象前判断对象是否存在、连接是否打开。

### 游标推进

自动导出类脚本存在“失败也推进时间游标”的风险。

升级策略：

- `DATA_Auto_CSV`：只有 CSV 成功生成后才更新 `last_back_date`。
- `Alarm_Auto_CSV`：只有 CSV 成功生成后才更新 `last_back_date_2`。
- `Audit_Auto_CSV`：只有 CSV 成功生成后才更新 `last_back_date_1`。
- `SQL_Back`：只有确认 `.bak` 文件存在后才更新 `SmartTags("数据库备份")`。

### CSV 稳定性

原脚本多数直接用 `字段1 & "," & 字段2` 拼 CSV。升级策略：

- 对字段中的双引号执行 `Replace(value, """", """""")`。
- 对回车换行替换为空格。
- 字段整体用双引号包裹。
- 文件写入使用 `CreateTextFile(path, True, True)`，使中文输出更稳定。

### 时间格式

原脚本时间字符串多数未补零。升级策略：

- 统一使用 `yyyy-MM-dd HH:mm:ss` 格式。
- 文件名使用 `yyyyMMdd_HHmmss` 或 `yyyyMMddHHmmss`。

### 表格列数

`MSF2_CSV` 原脚本写死 `For j = 1 To 10`。升级策略：

- 使用 `MSF.Cols` 动态导出列数。
- 后续增加或删除变量字段时，不必同步改 CSV 导出循环。

## 单块审查摘要

### `DATA_Auto_CSV`

功能：自动导出 `DATA1` 变量归档。

关键依赖：

- `SmartTags("last_back_date")`
- `SmartTags("back_days")`
- `SmartTags("@DatasourceNameRT")`
- `D:\自动导出数据\归档数据`

升级点：

- 导出成功后才推进 `last_back_date`。
- 修正空行和数组边界风险。
- 时间补零。
- 文件输出使用 Unicode。

### `Alarm_Auto_CSV`

功能：自动导出报警记录 CSV。

关键依赖：

- `SmartTags("last_back_date_2")`
- `SmartTags("back_days")`
- `ALGVIEWEXCHS`
- `D:\自动导出数据\报警数据`

升级点：

- 处理无报警时 `ReDim strList(-1)` 风险。
- 报警文本转义。
- 成功后才推进 `last_back_date_2`。
- 增强版增加状态 SmartTags。

### `Audit_3Day_CSV`

功能：导出最近三天操作日志。

关键依赖：

- `Audit` 数据库
- `tb1` 表
- `D:\自定义导出数据\操作日志`

升级点：

- 日期变量和控件对象分离。
- 查询、建文件、写文件分段判断。
- CSV 字段转义。
- 成功后才弹导出成功。

### `Audit_Auto_CSV`

功能：自动导出操作日志。

关键依赖：

- `SmartTags("last_back_date_1")`
- `SmartTags("back_days")`
- `Audit.dbo.tb1`
- `D:\自动导出数据\操作日志`

升级点：

- `DateDiff` 直接使用日期变量，不使用字符串时间。
- 导出成功后才推进 `last_back_date_1`。
- CSV 字段转义。

### `Audit_Write`

功能：写入操作日志。

关键依赖：

- `SmartTags("@CurrentUser")`
- `Create_SQL`
- `Audit.dbo.tb1`

升级点：

- 用户、对象、描述中的单引号转义。
- 清理换行，避免后续导出 CSV 混乱。
- 数据库不存在时调用 `Create_SQL` 后重新连接，尽量不丢第一条日志。
- 连接对象关闭前判断状态。

### `Create_SQL`

功能：创建操作日志数据库和表。

升级点：

- 修正连接字符串重复 `Initial Catalog` 的问题。
- 使用 `IF DB_ID('Audit') IS NULL CREATE DATABASE Audit`。
- 使用 `IF OBJECT_ID('dbo.tb1', 'U') IS NULL CREATE TABLE ...`。
- 字段建议从 `text` 改为 `NVARCHAR`，更适合中文和后续查询。

### `ExecuteSQL`

功能：通用 SQL 执行器。

升级点：

- 连接失败立即退出。
- SQL 执行失败明确提示。
- 关闭连接前判断 `conn.State`。

### `GetAuditBackList`

功能：显示 SQL 备份文件列表到 `MSF3`。

关键依赖：

- `D:\SQL数据库备份`
- `Main -> 画面窗口_1 -> MSF3`

升级点：

- 文件夹不存在时明确提示并退出。
- 空文件夹时显示“未找到备份文件”。
- 重新加载时先初始化表头。

### `MSF1_CSV`

功能：按画面时间范围导出操作日志 CSV。

关键依赖：

- `DTP1`
- `DTP1_1`
- `DTP2`
- `DTP2_1`
- `Audit.dbo.tb1`
- `D:\自定义导出数据\操作日志`

升级点：

- 控件对象和日期值分离。
- CSV 字段转义。
- 分段错误判断。

### `MSF1_Load`

功能：按画面时间范围加载操作日志到 `MSF1`。

升级点：

- 数据库连接失败时在 `MSF1` 显示错误。
- 查询为空时显示“当前时间范围内无操作日志”。
- `ORDER BY DT`，显示顺序更稳定。
- 字段 `Null` 转空字符串。

### `MSF2_3day_back`

功能：最近三天变量归档加载到 `MSF2`，并导出 CSV。

升级点：

- 日期变量和控件对象分离。
- 数据库连接、查询、CSV 创建分段判断。
- 无数据时表格提示。
- CSV 列数跟随 `iLen + 2`，不写死列数。

### `MSF2_CSV`

功能：导出当前 `MSF2` 表格内容。

升级点：

- 使用 `MSF.Cols` 动态导出列数。
- CSV 字段转义。
- 文件创建失败不弹成功。
- 空表格时写入“无数据”。

### `MSF2_Load`

功能：按画面时间范围加载 `DATA1` 变量归档到 `MSF2`。

升级点：

- 日期变量和控件对象分离。
- 数据库连接失败时停止并显示到 `infoText`。
- 查询为空时表格提示。
- 时间格式补零。

### `SQL_Back`

功能：备份 `Audit` 数据库。

关键依赖：

- `Audit` 数据库
- `D:\SQL数据库备份`
- `SmartTags("数据库备份")`

升级点：

- 连接失败不继续执行备份。
- 备份失败明确提示。
- 使用 `WITH INIT`，每个时间戳文件独立备份。
- 确认 `.bak` 文件存在后才更新 `SmartTags("数据库备份")`。

## 后续建议

1. 把本轮用户实际粘贴并编译通过的最终版源码，再逐个读回到 `source_exports/`，形成“实际运行版”源码快照。
2. 对已新增 SmartTags 的增强版，例如 `Alarm_Back_Status` 等，在 HMI 变量表中补充字段说明。
3. 后续如果再次增加归档变量，例如 `DATA1\称重仪`，需要同步检查：
   - `DATA_Auto_CSV`
   - `MSF2_Load`
   - `MSF2_3day_back`
   - 画面 `MSF2` 列宽和显示区域
   - CSV 导出列数是否已改为动态
4. SQL 和 CSV 相关脚本建议以后优先维护“通用函数”，避免每个 VB 块复制一套转义、建目录、时间格式逻辑。
