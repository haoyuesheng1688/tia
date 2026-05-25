Sub haoyue1()
    Load_All_External_Scripts

    On Error Resume Next
    Dim result
    result = Ext_haoyue1()

    If Err.Number <> 0 Then
        HMIRuntime.Trace "haoyue1 external call failed: " & Err.Description & vbCrLf
        Err.Clear
    Else
        HMIRuntime.Trace "haoyue1 external call OK: " & CStr(result) & vbCrLf
    End If

    On Error GoTo 0
End Sub
