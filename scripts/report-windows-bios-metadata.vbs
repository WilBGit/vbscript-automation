' Read-only report of local Windows BIOS metadata through WMI.
' Usage: cscript //nologo scripts\report-windows-bios-metadata.vbs
Option Explicit

Const MAX_RETURNED_BIOS = 10
Dim service, biosItems, item, rows, biosCount, returnedCount, queryError
rows = ""
biosCount = 0
returnedCount = 0
queryError = ""

On Error Resume Next
Set service = GetObject("winmgmts:\\.\root\cimv2")
If Err.Number <> 0 Then
    queryError = "WMI connection failed"
    Err.Clear
Else
    Set biosItems = service.ExecQuery("SELECT Manufacturer, SMBIOSBIOSVersion, ReleaseDate, Version, Name, PrimaryBIOS FROM Win32_BIOS", "WQL", 48)
    If Err.Number <> 0 Then
        queryError = "Win32_BIOS query failed"
        Err.Clear
    Else
        For Each item In biosItems
            If Err.Number <> 0 Then
                queryError = "BIOS enumeration failed"
                Err.Clear
                Exit For
            End If
            biosCount = biosCount + 1
            If returnedCount < MAX_RETURNED_BIOS Then
                If returnedCount > 0 Then rows = rows & ","
                rows = rows & "{""manufacturer"":" & JsonValue(item.Manufacturer) & _
                    ",""smbios_version"":" & JsonValue(item.SMBIOSBIOSVersion) & _
                    ",""release_date"":" & JsonValue(item.ReleaseDate) & _
                    ",""version"":" & JsonValue(item.Version) & _
                    ",""name"":" & JsonValue(item.Name) & _
                    ",""primary_bios"":" & JsonValue(item.PrimaryBIOS) & "}"
                returnedCount = returnedCount + 1
            End If
        Next
        If Err.Number <> 0 Then
            queryError = "BIOS enumeration failed"
            Err.Clear
        End If
    End If
End If
On Error GoTo 0

If Len(queryError) > 0 Then
    WScript.Echo "{""ok"":false,""error"":" & JsonString(queryError) & "}"
    WScript.Quit 1
End If
WScript.Echo "{""ok"":true,""bios_count"":" & biosCount & _
    ",""returned_count"":" & returnedCount & _
    ",""truncated"":" & JsonBoolean(biosCount > returnedCount) & _
    ",""bios"":[" & rows & "]}"
WScript.Quit 0

Function JsonValue(ByVal value)
    If IsNull(value) Or IsEmpty(value) Then
        JsonValue = "null"
    ElseIf VarType(value) = vbBoolean Then
        JsonValue = JsonBoolean(value)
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