Sub Load_All_External_Scripts()
    Dim fso, folder, file, fstream, scriptCode, folderPath

    folderPath = "H:\程序优化\B1-赛奥5型\B2-转换的SCL文本-VIP\VB"
    Set fso = CreateObject("Scripting.FileSystemObject")

    If fso.FolderExists(folderPath) Then
        Set folder = fso.GetFolder(folderPath)

        For Each file In folder.Files
            If LCase(fso.GetExtensionName(file.Name)) = "vbs" Then
                On Error Resume Next

                Set fstream = file.OpenAsTextStream(1, -2)
                scriptCode = fstream.ReadAll
                fstream.Close

                ExecuteGlobal scriptCode

                If Err.Number <> 0 Then
                    HMIRuntime.Trace "Load external VBS failed: " & file.Name & " | " & Err.Description & vbCrLf
                    Err.Clear
                Else
                    HMIRuntime.Trace "Load external VBS OK: " & file.Name & vbCrLf
                End If

                On Error GoTo 0
            End If
        Next
    Else
        HMIRuntime.Trace "External VBS folder not found: " & folderPath & vbCrLf
    End If

    Set fstream = Nothing
    Set folder = Nothing
    Set fso = Nothing
End Sub
