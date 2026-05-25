Sub Audit_Write(ByVal object, ByVal txt)
'提示：
'从此位置起写入代码：

Dim scriptCode
LoadExternalVBS "Audit_Write", scriptCode
If Len(scriptCode) > 0 Then Execute scriptCode

End Sub