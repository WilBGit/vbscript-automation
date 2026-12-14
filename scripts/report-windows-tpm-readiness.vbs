' Windows Script Host and local WMI required. Read-only TPM readiness report.
' Usage: cscript //nologo scripts\report-windows-tpm-readiness.vbs
' Reads Win32_Tpm metadata only. It does not enable, activate, clear, or own a TPM.
' Exit 0: enabled and activated. Exit 1: absent or not ready. Exit 2: query/usage error.
Option Explicit

Dim found, specVersion, enabledValue, activatedValue, ownedValue, queryError, status, exitCode
If WScript.Arguments.Count <> 0 Then
    WScript.Echo "{""error"":""this_script_takes_no_arguments""}"
    WScript.Quit 2
End If

found = False
specVersion = ""
enabledValue = Null
activatedValue = Null
ownedValue = Null
queryError = ""
If Not ReadTpm() Then
    WScript.Echo "{""ok"":false,""status"":""query_error"",""error"":" & JsonString(queryError) & "}"
    WScript.Quit 2
End If

If Not found Then
    WScript.Echo "{""ok"":false,""status"":""not_found"",""error"":""TPM WMI instance was not found""}"
    WScript.Quit 1
End If

If IsNull(enabledValue) Or IsNull(activatedValue) Then
    status = "unknown"
    exitCode = 1
ElseIf CBool(enabledValue) And CBool(activatedValue) Then
    status = "ready"
    exitCode = 0
Else
    status = "not_ready"
    exitCode = 1
End If
WScript.Echo "{""ok"":" & JsonBoolean(exitCode = 0) & _
    ",""status"":" & JsonString(status) & _
    ",""spec_version"":" & JsonString(specVersion) & _
    ",""enabled"":" & JsonBooleanOrNull(enabledValue) & _
    ",""activated"":" & JsonBooleanOrNull(activatedValue) & _
    ",""owned"":" & JsonBooleanOrNull(ownedValue) & "}"
WScript.Quit exitCode

Function ReadTpm()
    Dim service, items, item
    ReadTpm = False
    On Error Resume Next
    Set service = GetObject("winmgmts:\\.\root\CIMV2\Security\MicrosoftTpm")
    If Err.Number <> 0 Then
        queryError = "TPM WMI namespace is unavailable"
        Err.Clear
        Exit Function
    End If
    Set items = service.ExecQuery("SELECT SpecVersion, IsEnabled_InitialValue, IsActivated_InitialValue, IsOwned_InitialValue FROM Win32_Tpm", "WQL", 48)
    If Err.Number <> 0 Then
        queryError = "TPM WMI query failed"
        Err.Clear
        Exit Function
    End If
    For Each item In items
        If Err.Number <> 0 Then
            queryError = "TPM WMI enumeration failed"
            Err.Clear
            Exit Function
        End If
        found = True
        If Not IsNull(item.SpecVersion) Then specVersion = CStr(item.SpecVersion)
        enabledValue = item.IsEnabled_InitialValue
        activatedValue = item.IsActivated_InitialValue
        ownedValue = item.IsOwned_InitialValue
    Next
    If Err.Number <> 0 Then
        queryError = "TPM WMI enumeration failed"
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0
    ReadTpm = True
End Function

Function JsonString(value)
    Dim text
    text = CStr(value)
    text = Replace(text, "\", "\\")
    text = Replace(text, """", "\""")
    text = Replace(text, vbCr, "\r")
    text = Replace(text, vbLf, "\n")
    text = Replace(text, vbTab, "\t")
    JsonString = """" & text & """"
End Function

Function JsonBoolean(value)
    If value Then
        JsonBoolean = "true"
    Else
        JsonBoolean = "false"
    End If
End Function

Function JsonBooleanOrNull(value)
    If IsNull(value) Or IsEmpty(value) Then
        JsonBooleanOrNull = "null"
    Else
        JsonBooleanOrNull = JsonBoolean(CBool(value))
    End If
End Function
