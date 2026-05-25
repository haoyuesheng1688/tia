# WinCC RT Professional External VB Test

This folder contains the WinCC internal VBScript code prepared for the external
VBS loading test.

External folder:

```text
H:\程序优化\B1-赛奥5型\B2-转换的SCL文本-VIP\VB
```

WinCC scripts to create or replace in TIA:

- `Load_All_External_Scripts`
- `haoyue1`
- `haoyue2`

Single-entry alternative:

- Create only one WinCC script: `Run_External_VB`
- Paste `Run_External_VB.vbs` into it.
- Create an internal String tag named `VB_FunctionName`.
- Set `VB_FunctionName` to the external procedure name, such as
  `haoyue1_run`, then call `Run_External_VB`.

Expected trace lines after running `haoyue1` and `haoyue2`:

```text
Load external VBS OK: haoyue1.VBS
Load external VBS OK: haoyue2.VBS
haoyue1 external call OK: Ext_haoyue1 OK from VIP\VB
haoyue2 external call OK: Ext_haoyue2 OK from VIP\VB
```

Local smoke result:

- `validate-static.ps1` passed.
- `smoke-cscript.ps1` passed for `haoyue1` and `haoyue2`.
- Some existing `.VBS` files in the same folder reported standalone
  `ExecuteGlobal` errors such as invalid `Exit` statements. The loader logs
  those failures and continues, so the two test functions still load and run.
