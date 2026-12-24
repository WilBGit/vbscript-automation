Set objWSMan = CreateObject("WMI.Scripting.ServiceLocator")
Set WMIInstance = objWSMan.Get("Win32_BaseProduct")

If Not IsObject(WMIInstance) Then
    Print "WMI service not available."
    WScript.Quit
End If

Dim i, TotalProducts, ProductCount
TotalProducts = 0
ProductCount = 0

For i = 1 To WMIInstance.Count
    TotalProducts = TotalProducts + 1
    
    Dim productName, version, fullName
    Set WMIItem = WMIInstance.Item(i)
    
    ' Extract key product details
    If WMIItem.Name <> "" Then
        productName = WMIItem.Name
    End If
    If WMIItem.Version <> "" Then
        version = WMIItem.Version
    End If
    
    ProductCount = ProductCount + 1
    Print "Product #" & i & ": Name=" & productName & ", Version=" & version
Next

Print "============================="
Print "Total Products: " & TotalProducts
Print "Reported Products: " & ProductCount

If ProductCount = 0 Then
    Print "No products detected - possible issue"
Else
    Print "WMI product report complete"
End If

Set objWSMan = Nothing
WScript.Quit
