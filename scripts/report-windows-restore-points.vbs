' Read-only inventory of local Windows System Restore points through WMI.
' Usage: cscript //nologo scripts\report-windows-restore-points.vbs
' Reports sequence, creation time, and event/type codes. Does not create or remove restore points.
Option Explicit

Const MAX_RETURNED_POINTS = 500
Dim service, points, item, rows, pointCount, returnedCount, queryError
Dim sequenceValue, creationValue, restoreType, eventType
rows = ""
pointCount = 0
returnedCount = 0
queryError = ""

If WScript.Arguments.Count <> 0 Then
    WScript.Echo "{""error"":""this_script_takes_no_arguments""}"
    WScript.Quit 2
End If

On Error Resume Next
Set service = GetObject("winmgmts:\\.\root\default")
If Err.Number <> 0 Then
    queryError = "WMI connection failed"
    Err.Clear
Else
    Set points = service.ExecQuery("SELECT SequenceNumber, CreationTime, RestorePointType, EventType FROM SystemRestore", "WQL", 48)
    If Err.Number <> 0 Then
        queryError = "SystemRestore query failed"
        Err.Clear
    Else
        For Each item In points
            If Err.Number <> 0 Then
                queryError = "SystemRestore enumeration failed"
                Err.Clear
                Exit For
            End If
            pointCount = pointCount + 1
            sequenceValue = item.SequenceNumber
            creationValue = item.CreationTime
            restoreType = item.RestorePointType
            eventType = item.EventType
            If Err.Number <> 0 Then
                queryError = "SystemRestore properties could not be read"
                Err.Clear
                Exit For
            End If
            If returnedCount < MAX_RETURNED_POINTS Then
                If returnedCount > 0 Then rows = rows & ","
                rows = rows & "{""sequence_number"":" & JsonNumberOrNull(sequenceValue) & _
                    ",""creation_time_dmtf"":" & JsonStringOrNull(creationValue) & _
                    ",""restore_point_type"":" & JsonNumberOrNull(restoreType) & _
                    ",""event_type"":" & JsonNumberOrNull(eventType) & "}"
                returnedCount = returnedCount + 1
            End If
        Next
        If Err.Number <> 0 Then
            queryError = "SystemRestore enumeration failed"
            Err.Clear
        End If
    End If
End If
On Error GoTo 0

If Len(queryError) > 0 Then
    WScript.Echo "{""ok"":false,""error"":" & JsonString(queryError) & "}"
    WScript.Quit 1
End If
WScript.Echo "{""ok"":true,""restore_point_count"":" & pointCount & _
    ",""returned_count"":" & returnedCount & _
    ",""truncated"":" & JsonBoolean(pointCount > returnedCount) & _
    ",""restore_points"":[" & rows & "]}"
WScript.Quit 0

Function JsonNumberOrNull(ByVal value)
    If IsNull(value) Or IsEmpty(value) Then
        JsonNumberOrNull = "null"
    ElseIf IsNumeric(value) Then
        JsonNumberOrNull = CStr(value)
    Else
        JsonNumberOrNull = "null"
    End If
End Function

Function JsonStringOrNull(ByVal value)
    If IsNull(value) Or IsEmpty(value) Then
        JsonStringOrNull = "null"
    Else
        JsonStringOrNull = JsonString(CStr(value))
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
