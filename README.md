# TIA Skill And Knowledge Base

[查看工艺数据归档交互演示（模拟数据）](https://haoyuesheng1688.github.io/tia/)

This workspace restores the migrated TIA Portal / WinCC skill package into a
normal reusable layout.

## Isolation Policy

Work run from this project must use this project's own skill and knowledge
base as the authority. Do not mix in scripts, assumptions, generated artifacts,
or project-specific conclusions from other workspaces.

Authoritative local paths:

```text
D:\skills\codex\Tia\skills\tia-openness-bag-pulse
D:\skills\codex\Tia\knowledge\tia_sanjiu_learning
```

The original archive folder is kept only for traceability. A globally installed
same-named skill may exist under `C:\Users\QF100\.codex\skills`, but this
project's local copy takes precedence for all work in this workspace.

## Layout

- `skills/tia-openness-bag-pulse/`
  - Active Codex skill package.
  - Contains `SKILL.md`, scripts, references, assets, and UI metadata.
- `knowledge/tia_sanjiu_learning/`
  - Project-specific learning snapshot from `三九-15`.
  - Contains exported HMI screens, tag tables, VB scripts, import XML, verify
    XML, and logs.
- `A0-cursor-tia-vip2-归档-日志/`
  - Original migrated archive kept for traceability.

## Use

The workspace skill path is:

```text
D:\skills\codex\Tia\skills\tia-openness-bag-pulse
```

Use the workspace skill directly from the path above. If `$tia-openness-bag-pulse`
also resolves to a global skill, treat this workspace copy as the source of
truth while working inside `D:\skills\codex\Tia`.

## Verified Knowledge Workflows

Run these while the target TIA Portal V17 project is already open:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File ".\skills\tia-openness-bag-pulse\scripts\export-hmi-screens-and-tags.ps1" -OutputRoot ".\knowledge\tia_sanjiu_learning"

powershell -NoProfile -ExecutionPolicy Bypass -File ".\skills\tia-openness-bag-pulse\scripts\add-data1-inlet-temp-p.ps1" -OutputRoot ".\knowledge\tia_sanjiu_learning"
```

The `add-data1-inlet-temp-p.ps1` workflow is the verified example for adding
`进风温度P` to `变量归档`, `ReadFile_DATA1`, and `C1_数据记录`.

For Windows PowerShell 5.1 scripts that contain Chinese object names, keep
`.ps1` files encoded as UTF-8 with BOM. `SKILL.md` is kept as UTF-8 without
BOM so Codex skill discovery can read the frontmatter reliably.
