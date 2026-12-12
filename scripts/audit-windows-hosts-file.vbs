' Option Explicit
' Read-only Windows hosts-file audit.
' Usage: cscript //nologo audit-windows-hosts-file.vbs [/file:path]

Option Explicit

Dim fso, shell, args, filePath, textStream, line, trimmed, fields
Dim entries, hostCounts, malformedCount, lineNumber, key, hostName, ipAddress
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
Set args = WScript.Arguments.Named
Set entries = CreateObject("Scripting.Dictionary")
Set hostCounts = CreateObject("Scripting.Dictionary")

If args.Exists("file") Then
    filePath = args("file")
Else
    filePath = shell.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\drivers\etc\hosts"
End If

If Not fso.FileExists(filePath) Then
    WScript.Echo "{""ok"":false,""error"":""file_not_found"",""file"":" & JsonString(filePath) & "}"
    WScript.Quit 1
End If

On Error Resume Next
Set textStream = fso.OpenTextFile(filePath, 1, False)
If Err.Number <> 0 Then
    WScript.Echo "{""ok"":false,""error"":""read_failed"",""file"":" & JsonString(filePath) & "}"
    WScript.Quit 1
End If
On Error GoTo 0

malformedCount = 0
lineNumber = 0
Do Until textStream.AtEndOfStream
    line = textStream.ReadLine
    lineNumber = lineNumber + 1
    trimmed = Trim(line)
    If Len(trimmed) > 0 Then
        If Left(trimmed, 1) <> "#" Then
            If InStr(trimmed, "#") > 0 Then trimmed = Trim(Left(trimmed, InStr(trimmed, "#") - 1))
            fields = Split(Replace(Replace(trimmed, vbTab, " "), "  ", " "), " ")
            If UBound(fields) < 1 Or Len(fields(0)) = 0 Then
                malformedCount = malformedCount + 1
            Else
                ipAddress = fields(0)
                Dim fieldIndex
                For fieldIndex = 1 To UBound(fields)
                    hostName = LCase(Trim(fields(fieldIndex)))
                    If Len(hostName) > 0 Then
                        key = ipAddress & "|" & hostName
                        If entries.Exists(key) Then
                            entries(key) = entries(key) + 1
                        Else
                            entries.Add key, 1
                        End If
                        If hostCounts.Exists(hostName) Then
                            hostCounts(hostName) = hostCounts(hostName) + 1
                        Else
                            hostCounts.Add hostName, 1
                        End If
                    End If
                Next
            End If
        End If
    End If
Loop
textStream.Close

Dim duplicateHosts, host
Set duplicateHosts = CreateObject("Scripting.Dictionary")
For Each host In hostCounts.Keys
    If hostCounts(host) > 1 Then duplicateHosts.Add host, hostCounts(host)
Next

WScript.Echo "{""ok"":true,""file"":" & JsonString(filePath) & ",""line_count"":" & lineNumber & ",""mapping_count"":" & entries.Count & ",""malformed_line_count"":" & malformedCount & ",""duplicate_host_count"":" & duplicateHosts.Count & "}"

Function JsonString(value)
    JsonString = """" & Replace(Replace(Replace(value, "\", "\\"), """", "\""), vbCrLf, "\n") & """"
End Function
