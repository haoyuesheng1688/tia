# Project Isolation Rules

This workspace is an isolated TIA skill and knowledge-base project.

## Scope

- Treat `D:\skills\codex\Tia` as the only authoritative source for work run
  from this project.
- Use this project's skill first:
  `D:\skills\codex\Tia\skills\tia-openness-bag-pulse`.
- Use this project's knowledge base first:
  `D:\skills\codex\Tia\knowledge\tia_sanjiu_learning`.
- Keep new generated files, exports, verification logs, and temporary work
  under `D:\skills\codex\Tia` unless the user explicitly provides another
  target path.

## No Cross-Project Contamination

- Do not import assumptions, scripts, reference files, generated artifacts, or
  project-specific conclusions from other workspaces such as `haoyue1`,
  `haoyue2`, `haoyue3`, `New project`, or any unrelated TIA/WinCC folder.
- Do not treat globally installed skills under `C:\Users\QF100\.codex\skills`
  as authoritative when a same-named project-local skill exists here.
- Do not copy files from other projects into this workspace unless the user
  explicitly asks for that source and target.
- If system memory or prior rollout notes are consulted, use them only as
  orientation. Re-verify every project fact from files inside this workspace
  before acting or reporting it as true.

## Allowed External Sources

- Siemens installed software, TIA Portal, WinCC, Openness DLLs, and live
  project sessions may be inspected when needed to execute or verify the task.
- Current web documentation may be used only when the user asks for it or when
  current Siemens/API facts must be verified.
- External paths may be touched only when they are the live engineering target
  chosen by the user, such as an already-open TIA Portal project.

## Reporting

- In final reports, say which local skill path and local knowledge path were
  used when the task depends on reusable TIA knowledge.
- If a requested operation would require external project knowledge, stop and
  ask for confirmation before mixing sources.
