Dim fso, stm, scriptCode, scriptPath

scriptPath = ""H:\程序优化\B1-赛奥5型\B2-转换的SCL文本 - 副本 (2)\说明书\VB\Audit_Write.VBS""

Set fso = CreateObject(""Scripting.FileSystemObject"")

If fso.FileExists(scriptPath) Then
    Set stm = CreateObject(""ADODB.Stream"")
    stm.Type = 2
    stm.Charset = ""utf-8""
    stm.Open
    stm.LoadFromFile scriptPath
    scriptCode = stm.ReadText
    stm.Close

    If Len(scriptCode) > 0 Then
        If AscW(Left(scriptCode, 1)) = &HFEFF Then
            scriptCode = Mid(scriptCode, 2)
        End If
    End If

    Execute scriptCode
Else
    MsgBox ""找不到外置脚本："" & scriptPath
End If

Set stm = Nothing
Set fso = Nothing