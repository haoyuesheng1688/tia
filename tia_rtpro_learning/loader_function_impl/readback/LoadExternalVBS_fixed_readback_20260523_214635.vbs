

Sub VBFunction_1()
Function LoadExternalVBS(ByVal scriptName)
' 1. 使用 <CTRL+SPACE> 或 <CTRL+I> 快捷键打开含所有对象和函数的列表
' 2. 使用 HMI Runtime 对象写入代码。
'  示例：HmiRuntime.Screens("Screen_1")。
' 3. 使用 <CTRL+J> 快捷键创建对象引用。
'从此位置起写入代码：



Dim fso, f, scriptCode, scriptPath, projectPath

LoadExternalVBS = ""
projectPath = HMIRuntime.ActiveProject.Path
scriptPath = projectPath & "\VB\" & scriptName & ".VBS"

Set fso = CreateObject("Scripting.FileSystemObject")

If fso.FileExists(scriptPath) Then
    Set f = fso.OpenTextFile(scriptPath, 1, False)
    scriptCode = f.ReadAll
    f.Close
    LoadExternalVBS = scriptCode
Else
    MsgBox "找不到外置脚本：" & scriptPath
End If

Set f = Nothing
Set fso = Nothing
End Sub