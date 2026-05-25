

Sub haoyue1()

'提示：
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
Dim scriptCode
LoadExternalVBS "haoyue1", scriptCode
If Len(scriptCode) > 0 Then Execute scriptCode
从此位置起写入代码：


End Sub