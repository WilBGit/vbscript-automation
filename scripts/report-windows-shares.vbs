' Read-only inventory of local Windows shared resources using WMI.
' Usage: cscript //nologo scripts\report-windows-shares.vbs
' Reports share names, local paths, type codes, and status. Does not change shares.
Option Explicit

Const MAX_RETURNED_SHARES = 1000
Dim service, shares, item, rows, shareCount, returnedCount, queryError
rows = ""
shareCount = 0
returnedCount = 0
queryError = ""

On Error Resume Next
Set service = GetObject("winmgmts:\\.\root\cimv2")
If Err.Number <> 0 Then
    queryError = "WMI connection failed"
    Err.Clear
Else
    Set shares = service.ExecQuery("SELECT Name, Path, Type, Status FROM Win32_Share", "WQL", 48)
    If Err.Number <> 0 Then
        queryError = "Win32_Share query failed"
        Err.Clear
    Else
        For Each item In shares
            If Err.Number <> 0 Then
                queryError = "Win32_Share enumeration failed"
                Err.Clear
                Exit For
            End If
            shareCount = shareCount + 1
            If returnedCount < MAX_RETURNED_SHARES Then
                If returnedCount > 0 Then rows = rows & ","
                rows = rows & "{""name"":" & JsonValue(item.Name) & _
                    ",""path"":" & JsonValue(item.Path) & _
                    ",""type"":" & JsonValue(item.Type) & _
                    ",""status"":" & JsonValue(item.Status) & "}"
                returnedCount = returnedCount + 1
            End If
        Next
        If Err.Number <> 0 Then
            queryError = "Win32_Share enumeration failed"
            Err.Clear
        End If
    End If
End If
On Error GoTo 0

If Len(queryError) > 0 Then
    WScript.Echo "{""ok"":false,""error"":" & JsonString(queryError) & "}"
    WScript.Quit 1
End If
WScript.Echo "{""ok"":true,""share_count"":" & shareCount & _
    ",""returned_count"":" & returnedCount & _
    ",""truncated"":" & JsonBoolean(shareCount > returnedCount) & _
    ",""shares"":[" & rows & "]}"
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
