' Windows Script Host with VBScript and local WMI required.
' Usage: cscript //nologo scripts\check-windows-battery-charge.vbs [threshold]
' Count batteries at or below a whole percentage (default 20). This is a
' charge snapshot, not a wear estimate. AC power does not suppress warnings.
' Exit 0: all above threshold. Exit 1: low, unknown or absent. Exit 2: error.
' Reads only EstimatedChargeRemaining. Does not change power settings.
Option Explicit

Dim threshold, raw, i, digit, total, low, unknown, minimum, status, exitCode
threshold = 20
If WScript.Arguments.Count > 1 Then UsageError
If WScript.Arguments.Count = 1 Then
    raw = WScript.Arguments.Item(0)
    If Len(raw) = 0 Or Len(raw) > 3 Then UsageError
    For i = 1 To Len(raw)
        digit = AscW(Mid(raw, i, 1))
        If digit < 48 Or digit > 57 Then UsageError
    Next
    threshold = CInt(raw)
    If threshold > 100 Then UsageError
End If

total = 0
low = 0
unknown = 0
minimum = 101
If Not ReadBatteries() Then
    WScript.Echo "{""error"":""battery_query_failed""}"
    WScript.Quit 2
End If

exitCode = 1
If total = 0 Then
    status = "no_battery"
ElseIf low > 0 Then
    status = "low"
ElseIf unknown > 0 Then
    status = "unknown"
Else
    status = "ok"
    exitCode = 0
End If
If minimum = 101 Then minimum = "null"
WScript.Echo "{""status"":""" & status & """,""threshold_percent"":" & threshold & _
    ",""battery_count"":" & total & ",""low_count"":" & low & _
    ",""unknown_count"":" & unknown & ",""minimum_percent"":" & minimum & "}"
WScript.Quit exitCode

Sub UsageError()
    WScript.Echo "{""error"":""expected_one_optional_threshold_from_0_to_100""}"
    WScript.Quit 2
End Sub

Function ReadBatteries()
    Dim service, batteries, battery, charge
    ReadBatteries = False
    On Error Resume Next
    Set service = GetObject("winmgmts:\\.\root\cimv2")
    If Err.Number <> 0 Then Exit Function
    Set batteries = service.ExecQuery("SELECT EstimatedChargeRemaining FROM Win32_Battery", "WQL", 48)
    If Err.Number <> 0 Then Exit Function

    For Each battery In batteries
        If Err.Number <> 0 Then Exit Function
        charge = battery.EstimatedChargeRemaining
        If Err.Number <> 0 Then Exit Function
        total = total + 1
        If IsNull(charge) Or IsEmpty(charge) Then
            unknown = unknown + 1
        ElseIf charge < 0 Or charge > 100 Then
            unknown = unknown + 1
        Else
            If charge <= threshold Then low = low + 1
            If charge < minimum Then minimum = charge
        End If
    Next
    ' Enumeration can fail after WMI has already returned some rows.
    If Err.Number <> 0 Then Exit Function
    On Error GoTo 0
    ReadBatteries = True
End Function
