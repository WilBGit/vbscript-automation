' Windows Script Host with local WMI. Read only. No monitor IDs or device serials.
' Usage: cscript //nologo scripts\report-windows-display-modes.vbs
' Reports video controller modes, not a physical monitor count.
Option Explicit
Dim service, adapters, adapter, count, width, height, rate, bits, query

Function DisplayNumber(ByVal value)
    DisplayNumber = "unknown"
    If IsNumeric(value) Then
        If CDbl(value) > 0 Then DisplayNumber = CStr(value)
    End If
End Function

If LCase(Right(WScript.FullName, 11)) <> "cscript.exe" Then
    WScript.Quit 2
End If
query = "SELECT CurrentHorizontalResolution, CurrentVerticalResolution, " & _
        "CurrentBitsPerPixel, CurrentRefreshRate FROM Win32_VideoController " & _
        "WHERE CurrentHorizontalResolution > 0 AND CurrentVerticalResolution > 0"
count = 0
On Error Resume Next
Set service = GetObject("winmgmts:\\.\root\cimv2")
If Err.Number <> 0 Then
    WScript.StdErr.WriteLine "Cannot connect to local WMI."
    WScript.Quit 2
End If
Set adapters = service.ExecQuery(query, "WQL", 48)
If Err.Number <> 0 Then
    WScript.StdErr.WriteLine "Cannot query video controller modes."
    WScript.Quit 2
End If
WScript.Echo "controller,width_px,height_px,bits_per_pixel,refresh_hz"
For Each adapter In adapters
    width = adapter.CurrentHorizontalResolution
    height = adapter.CurrentVerticalResolution
    bits = adapter.CurrentBitsPerPixel
    rate = adapter.CurrentRefreshRate
    If Err.Number <> 0 Then
        WScript.StdErr.WriteLine "Could not read video controller properties."
        WScript.Quit 2
    End If
    count = count + 1
    If Not IsNull(rate) Then
        If rate = 1 Then rate = Null  ' WMI uses 1 for the hardware default.
    End If
    WScript.Echo count & "," & DisplayNumber(width) & "," & DisplayNumber(height) & _
        "," & DisplayNumber(bits) & "," & DisplayNumber(rate)
    If count >= 64 Then Exit For
Next
If Err.Number <> 0 Then
    WScript.StdErr.WriteLine "Display enumeration incomplete."
    WScript.Quit 2
End If
On Error GoTo 0
