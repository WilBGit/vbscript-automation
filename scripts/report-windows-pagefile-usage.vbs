' Read-only report of local Windows paging-file usage through WMI.
' Usage: cscript //nologo scripts\report-windows-pagefile-usage.vbs
Option Explicit

Const MAX_RETURNED_FILES = 100
Dim service, pageFiles, item, rows, fileCount, returnedCount
Dim totalAllocated, totalCurrent, totalPeak, queryError
rows = ""
fileCount = 0
returnedCount = 0
totalAllocated = 0
totalCurrent = 0
totalPeak = 0
queryError = ""

On Error Resume Next
Set service = GetObject("winmgmts:\\.\root\cimv2")
If Err.Number <> 0 Then
    queryError = "WMI connection failed"
    Err.Clear
Else
    Set pageFiles = service.ExecQuery("SELECT Name, AllocatedBaseSize, CurrentUsage, PeakUsage FROM Win32_PageFileUsage", "WQL", 48)
    If Err.Number <> 0 Then
        queryError = "Win32_PageFileUsage query failed"
        Err.Clear
    Else
        For Each item In pageFiles
            If Err.Number <> 0 Then
                queryError = "page-file enumeration failed"
                Err.Clear
                Exit For
            End If
            fileCount = fileCount + 1
            If IsNumeric(item.AllocatedBaseSize) Then totalAllocated = totalAllocated + CDbl(item.AllocatedBaseSize)
            If IsNumeric(item.CurrentUsage) Then totalCurrent = totalCurrent + CDbl(item.CurrentUsage)
            If IsNumeric(item.PeakUsage) Then totalPeak = totalPeak + CDbl(item.PeakUsage)
            If returnedCount < MAX_RETURNED_FILES Then
                If returnedCount > 0 Then rows = rows & ","
                rows = rows & "{""name"":" & JsonValue(item.Name) & _
                    ",""allocated_mb"":" & JsonValue(item.AllocatedBaseSize) & _
                    ",""current_usage_mb"":" & JsonValue(item.CurrentUsage) & _
                    ",""peak_usage_mb"":" & JsonValue(item.PeakUsage) & "}"
                returnedCount = returnedCount + 1
            End If
        Next
        If Err.Number <> 0 Then
            queryError = "page-file enumeration failed"
            Err.Clear
        End If
    End If
End If
On Error GoTo 0

If Len(queryError) > 0 Then
    WScript.Echo "{""ok"":false,""error"":" & JsonString(queryError) & "}"
    WScript.Quit 1
End If
WScript.Echo "{""ok"":true,""page_file_count"":" & fileCount & _
    ",""returned_count"":" & returnedCount & _
    ",""truncated"":" & JsonBoolean(fileCount > returnedCount) & _
    ",""total_allocated_mb"":" & CStr(totalAllocated) & _
    ",""total_current_usage_mb"":" & CStr(totalCurrent) & _
    ",""total_peak_usage_mb"":" & CStr(totalPeak) & _
    ",""page_files"":[" & rows & "]}"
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
