' Read-only Windows activation metadata through SoftwareLicensingProduct WMI.
' Usage: cscript //nologo scripts\report-windows-activation-status.vbs
' Reports product names, license status, and grace period only. It never reads
' or emits product keys and does not change activation or licensing settings.
Option Explicit

Const MAX_RETURNED_PRODUCTS = 100
Dim service, products, item, rows, productCount, returnedCount, queryError
Dim statusCounts(6), statusValue, graceValue, label, i
rows = ""
productCount = 0
returnedCount = 0
queryError = ""
For i = 0 To 6
    statusCounts(i) = 0
Next

If WScript.Arguments.Count <> 0 Then
    WScript.Echo "{""error"":""this_script_takes_no_arguments""}"
    WScript.Quit 2
End If

On Error Resume Next
Set service = GetObject("winmgmts:\\.\root\cimv2")
If Err.Number <> 0 Then
    queryError = "WMI connection failed"
    Err.Clear
Else
    Set products = service.ExecQuery("SELECT Name, LicenseStatus, GracePeriodRemaining FROM SoftwareLicensingProduct WHERE Name LIKE '%Windows%'", "WQL", 48)
    If Err.Number <> 0 Then
        queryError = "SoftwareLicensingProduct query failed"
        Err.Clear
    Else
        For Each item In products
            If Err.Number <> 0 Then
                queryError = "license product enumeration failed"
                Err.Clear
                Exit For
            End If
            productCount = productCount + 1
            statusValue = item.LicenseStatus
            graceValue = item.GracePeriodRemaining
            If Err.Number <> 0 Then
                queryError = "license product properties could not be read"
                Err.Clear
                Exit For
            End If
            If Not IsNull(statusValue) And Not IsEmpty(statusValue) Then
                If IsNumeric(statusValue) Then
                    If CLng(statusValue) >= 0 And CLng(statusValue) <= 6 Then statusCounts(CLng(statusValue)) = statusCounts(CLng(statusValue)) + 1
                End If
            End If
            If returnedCount < MAX_RETURNED_PRODUCTS Then
                If returnedCount > 0 Then rows = rows & ","
                label = StatusLabel(statusValue)
                rows = rows & "{""name"":" & JsonString(item.Name) & _
                    ",""license_status"":" & JsonNumberOrNull(statusValue) & _
                    ",""status_label"":" & JsonString(label) & _
                    ",""grace_period_minutes"":" & JsonNumberOrNull(graceValue) & "}"
                returnedCount = returnedCount + 1
            End If
        Next
        If Err.Number <> 0 Then
            queryError = "license product enumeration failed"
            Err.Clear
        End If
    End If
End If
On Error GoTo 0

If Len(queryError) > 0 Then
    WScript.Echo "{""ok"":false,""error"":" & JsonString(queryError) & "}"
    WScript.Quit 1
End If

WScript.Echo "{""ok"":true,""product_count"":" & productCount & _
    ",""returned_count"":" & returnedCount & _
    ",""truncated"":" & JsonBoolean(productCount > returnedCount) & _
    ",""status_counts"":{""unlicensed"":" & statusCounts(0) & _
    ",""licensed"":" & statusCounts(1) & _
    ",""oob_grace"":" & statusCounts(2) & _
    ",""oot_grace"":" & statusCounts(3) & _
    ",""nongenuine_grace"":" & statusCounts(4) & _
    ",""notification"":" & statusCounts(5) & _
    ",""extended_grace"":" & statusCounts(6) & "},""products"":[" & rows & "]}"
WScript.Quit 0

Function StatusLabel(ByVal value)
    If IsNull(value) Or IsEmpty(value) Or Not IsNumeric(value) Then
        StatusLabel = "unknown"
        Exit Function
    End If
    Select Case CLng(value)
        Case 0: StatusLabel = "unlicensed"
        Case 1: StatusLabel = "licensed"
        Case 2: StatusLabel = "oob_grace"
        Case 3: StatusLabel = "oot_grace"
        Case 4: StatusLabel = "nongenuine_grace"
        Case 5: StatusLabel = "notification"
        Case 6: StatusLabel = "extended_grace"
        Case Else: StatusLabel = "unknown"
    End Select
End Function

Function JsonNumberOrNull(ByVal value)
    If IsNull(value) Or IsEmpty(value) Then
        JsonNumberOrNull = "null"
    ElseIf IsNumeric(value) Then
        JsonNumberOrNull = CStr(value)
    Else
        JsonNumberOrNull = "null"
    End If
End Function

Function JsonBoolean(ByVal value)
    If value Then
        JsonBoolean = "true"
    Else
        JsonBoolean = "false"
    End If
End Function

Function JsonString(ByVal value)
    Dim text, i, code, character
    If IsNull(value) Or IsEmpty(value) Then
        text = ""
    Else
        text = CStr(value)
    End If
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