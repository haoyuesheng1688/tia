

Sub MSF1_CSV()
scriptPath = HMIRuntime.ActiveProject.Path & "\VB\MSF1_CSV.VBS"
Dim fso, f, scriptCode, scriptPath

scriptPath = "H:\程序优化\B1-赛奥5型\B2-转换的SCL文本 - 副本 (2)\说明书\VB\MSF1_CSV.VBS"

Set fso = CreateObject("Scripting.FileSystemObject")

If fso.FileExists(scriptPath) Then
    Set f = fso.OpenTextFile(scriptPath, 1, False)
    scriptCode = f.ReadAll
    f.Close
    Execute scriptCode
Else
    MsgBox "找不到外置脚本：" & scriptPath
End If

Set f = Nothing
Set fso = Nothing


End Sub