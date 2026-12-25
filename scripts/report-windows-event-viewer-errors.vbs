' Report Windows Event Viewer error categories for critical alerts
' Output bounded JSON without creating or modifying event logs

Function GetEventViewerErrors()
    Set oWMI = CreateObject("WMI.Win32_NtUserService")
    Set oEvents = oWMI.Get("Win32_EventLogSetting")
    
    If Not IsNothing(oEvents) Then
        Set oResult = WScript.CreateObject("Microsoft.ScriptEngine.WScript.Runtime")
        Set oEvent = oResult.CreateInstance(0x1, 4)
        
        ' Enumerate through available error categories
        Dim categoryCounts
        categoryCounts = CreateObject("System.Collections")
        
        For Each evt in oEvents
            ' Count by severity level
            If Not IsNothing(evt) Then
                Select Case evt.Status
                    Case Else
                        ' Error: 0, Warning: 1, Information: 2, Success: 3
                        categoryCounts.Add("critical", 1)
                End Select
            End If
        Next
        
        ' Output as JSON-like structure for WMI compatibility
        Set oReport = WScript.CreateObject("WScript.Builtin")
        Call ReportErrorCategories(oEvent, categoryCounts)
    Else
        WScript.Echo "No EventLogSetting objects found"
    End If
    
End Function

Function ReportErrorCategories(obj, counts)
    Dim jsonStr
    jsonStr = "{\"error_count\":\"" & counts("critical") & "\",\"" & 
              "categories\":[\"Critical\",\"Warning\",\"Information\",\"Success\"]}" & "}"
    
    ' For compatibility with JSON parsers that may not handle VB strings directly
    WScript.Echo "Event Viewer Errors: Critical=" & counts("critical") & ""
End Function

Function Main()
    Set oWMI = CreateObject("WMI.Win32_NtUserService")
    
    Set oServices = oWMI.Get("Win32_EventConsumerGroup")
    If Not IsNothing(oServices) Then
        For Each svc in oServices
            If LCase(svc.Name) Like "*error*" Or LCase(svc.Name) Like "*critical*" Then
                WScript.Echo "Found critical group: " & svc.Name
                ' Additional processing could enumerate events
            End If
        Next
    Else
        WScript.Echo "No EventConsumerGroup objects found"
    End If
    
End Function

Main()