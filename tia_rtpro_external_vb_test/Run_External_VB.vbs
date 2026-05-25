Sub Run_External_VB()
    Dim fso, folder, file, fstream, scriptCode, folderPath
    Dim functionName, callCode, i, ch, isSafe

    folderPath = "H:\程序优化\B1-赛奥5型\B2-转换的SCL文本-VIP\VB"

    On Error Resume Next
    functionName = CStr(SmartTags("VB_FunctionName"))
    If Err.Number <> 0 Then
        HMIRuntime.Trace "Run_External_VB failed to read VB_FunctionName: " & Err.Description & vbCrLf
        Err.Clear
        Exit Sub
    End If
    On Error GoTo 0

    functionName = Trim(functionName)
    If Len(functionName) = 0 Then
        HMIRuntime.Trace "Run_External_VB skipped: VB_FunctionName is empty." & vbCrLf
        Exit Sub
    End If

    isSafe = True
    For i = 1 To Len(functionName)
        ch = Mid(functionName, i, 1)
        If Not ((ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Or ch = "_") Then
            isSafe = False
        End If
    Next

    If Not isSafe Then
        HMIRuntime.Trace "Run_External_VB blocked unsafe function name: " & functionName & vbCrLf
        Exit Sub
    End If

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
        Set fso = Nothing
        Exit Sub
    End If

    On Error Resume Next
    callCode = "Call " & functionName & "()"
    ExecuteGlobal callCode
    If Err.Number <> 0 Then
        HMIRuntime.Trace "Run external function failed: " & functionName & " | " & Err.Description & vbCrLf
        Err.Clear
    Else
        HMIRuntime.Trace "Run external function OK: " & functionName & vbCrLf
    End If
    On Error GoTo 0

    Set fstream = Nothing
    Set folder = Nothing
    Set fso = Nothing
End Sub
