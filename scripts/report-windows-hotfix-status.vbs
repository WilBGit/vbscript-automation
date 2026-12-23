' Read-only inventory of local Windows hotfix metadata through WMI.
' Usage: cscript //nologo scripts\report-windows-hotfix-status.vbs
Option Explicit

Const MAX_RETURNED_HOTFIXES = 200
Dim service, hotfixes, item, rows, hotfixCount, returnedCount, queryError
rows = ""
hotfixCount = 0
returnedCount = 0
queryError = ""

On Error Resume Next
Set service = GetObject("winmgmts:\\.\root\cimv2")
If Err.Number <> 0 Then
    queryError = "WMI connection failed"
    Err.Clear
Else
    Set hotfixes = service.ExecQuery("SELECT HotFixID, Description, InstalledOn FROM Win32_QuickFixEngineering", "WQL", 48)
    If Err.Number <> 0 Then
        queryError = "Win32_QuickFixEngineering query failed"
        Err.Clear
    Else
        For Each item In hotfixes
            If Err.Number <> 0 Then
                queryError = "hotfix enumeration failed"
                Err.Clear
                Exit For
            End If
            hotfixCount = hotfixCount + 1
            If returnedCount < MAX_RETURNED_HOTFIXES Then
                If returnedCount > 0 Then rows = rows & ","
                rows = rows & "{""hotfix_id"":" & JsonValue(item.HotFixID) & _
                    ",""description"":" & JsonValue(item.Description) & _
                    ",""installed_on"":" & JsonValue(item.InstalledOn) & "}"
                returnedCount = returnedCount + 1
            End If
        Next
        If Err.Number <> 0 Then
            queryError = "hotfix enumeration failed"
            Err.Clear
        End If
    End If
End If
On Error GoTo 0

If Len(queryError) > 0 Then
    WScript.Echo "{""ok"":false,""error"":" & JsonString(queryError) & "}"
    WScript.Quit 1
End If

WScript.Echo "{""ok"":true,""hotfix_count"":" & hotfixCount & _
    ",""returned_count"":" & returnedCount & _
    ",""truncated"":" & JsonBoolean(hotfixCount > returnedCount) & _
    ",""hotfixes"":[" & rows & "]" & _
    ",""note"":" & JsonString("Read-only WMI inventory; supersedence and reboot applicability are not evaluated.") & "}"
WScript.Quit 0

Function JsonValue(ByVal value)
    If IsNull(value) Or IsEmpty(value) Then
        JsonValue = "null"
    ElseIf IsNumeric(value) Then
        JsonValue = CStr(value)
    Else
        JsonValue = JsonString(CStr(value))
    End If
End Function

Function JsonString(ByVal value)
    Dim text, i, code, character
    text = CStr(value)
    text = Replace(text, "\", "\\")
    text = Replace(text, """", "\""")
    text = Replace(text, vbCr, "\r")
    text = Replace(text, vbLf, "\n")
    text = Replace(text, vbTab, "\t")
    JsonString = """"
    For i = 1 To Len(text)
        character = Mid(text, i, 1)
        code = AscW(character)
        If code < 0 Then code = code + 65536
        If code < 32 Then
            JsonString = JsonString & "?"
        Else
            JsonString = JsonString & character
        End If
    Next
    JsonString = JsonString & """"
End Function

Function JsonBoolean(value)
    If value Then
        JsonBoolean = "true"
    Else
        JsonBoolean = "false"
    End If
End Function
