# RT Professional VB 源码补采清单

目的：逐个读取当前 WinCC RT Professional 上位机 VB 脚本源码，补全功能说明、bug 审查和升级建议。

## 交互规则

- 用户手动在 TIA 中打开目标 VB 块。
- Codex 只执行读回：`Ctrl+A` + `Ctrl+C`。
- Codex 保存源码到本知识库。
- Codex 不执行 `Ctrl+V`、Delete、输入、替换。
- 编译只在用户要求时执行，且必须确认当前激活对象正确。

## 每个脚本需要记录

- 函数名/脚本名
- 调用入口或触发方式
- SmartTags 输入
- SmartTags 输出
- SQL 连接和查询
- 文件路径
- CSV 字段
- 错误处理
- 是否更新游标类变量，如 `last_back_date`
- 可能失败点
- 升级建议

## 已读脚本

| 顺序 | 脚本 | 状态 |
| --- | --- | --- |
| 1 | `DATA_Auto_CSV` | 已读源码，已升级并反向验证称重仪删除 |
| 2 | `Alarm_Auto_CSV` | 已读源码，已给最小修复版和增强版 |
| 3 | `Audit_3Day_CSV` | 已读源码，已给升级版 |
| 4 | `Audit_Auto_CSV` | 已读源码，已给升级版 |
| 5 | `Audit_Write` | 已读源码，已给升级版 |
| 6 | `Create_SQL` | 已读源码，已给升级版 |
| 7 | `ExecuteSQL` | 已读源码，已给升级版 |
| 8 | `GetAuditBackList` | 已读源码，已给升级版 |
| 9 | `MSF1_CSV` | 已读源码，已给升级版 |
| 10 | `MSF1_Load` | 已读源码，已给升级版 |
| 11 | `MSF2_3day_back` | 已读源码，已给升级版 |
| 12 | `MSF2_CSV` | 已读源码，已给升级版 |
| 13 | `MSF2_Load` | 已读源码，已给升级版 |
| 14 | `SQL_Back` | 已读源码，已给升级版 |

## 源码位置

源码统一保存在：

`D:\skills\codex\Tia\knowledge\wincc_rtprofessional_upper\source_exports`

## 审查记录

本轮功能说明、bug、升级意见和代码修改要点见：

`D:\skills\codex\Tia\knowledge\wincc_rtprofessional_upper\vb_script_review_2026-05-14.md`
