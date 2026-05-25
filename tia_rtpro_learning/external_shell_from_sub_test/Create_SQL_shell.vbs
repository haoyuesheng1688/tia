Sub Create_SQL()
'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'从此位置起写入代码：

Dim scriptCode
LoadExternalVBS "Create_SQL", scriptCode
If Len(scriptCode) > 0 Then Execute scriptCode

End Sub