

Sub MSF1_CSV()
Dim fso, f, scriptCode, scriptPath
Dim projectPath
projectPath = HMIRuntime.ActiveProject.Path
scriptPath = projectPath & "\VB\MSF1_CSV.VBS"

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