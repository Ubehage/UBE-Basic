Attribute VB_Name = "OwnCreate"
' CreateObject and GetObject with the program's own classes, and what they give for others on a system without COM.
Option Explicit

Public Counting As New Mutex     ' (threads make objects at the same time)
Public Made As Long
Public Gone As Long

Public Sub Main()
    Dim o As Object, p As ComPart, k As Long
    Console.Show
    On Error Resume Next
    Set o = CreateObject("OwnCreate.ComPart"): Console.WriteLine TypeName(o) & " " & Err.Number: Err.Clear
    o.Name = "by name": Set p = o: Console.WriteLine p.Name & " " & (o Is p)
    Set o = CreateObject("OWNCREATE.compart", ""): Console.WriteLine TypeName(o) & " " & o.Opt(1, c:=5): Set o = Nothing
    Set o = GetObject("", "OwnCreate.ComPart"): Console.WriteLine TypeName(o) & " " & Err.Number: Err.Clear: Set o = Nothing
    Set o = GetObject(, "OwnCreate.ComPart"): Console.WriteLine TypeName(o) & " " & Err.Number: Err.Clear: Set o = Nothing
    Set o = CreateObject("ComPart"): Console.WriteLine TypeName(o) & " " & Err.Number & " " & Err.Description: Err.Clear
    Set o = CreateObject(""): Console.WriteLine TypeName(o) & " " & Err.Number: Err.Clear
    Set o = CreateObject("No.Such.Class"): Console.WriteLine TypeName(o) & " " & Err.Number: Err.Clear
    Set o = GetObject("/no such/file.xyz"): Console.WriteLine TypeName(o) & " " & Err.Number & " " & Err.Description: Err.Clear
    Set o = GetObject(): Console.WriteLine TypeName(o) & " " & Err.Number: Err.Clear
#If Linux Then
    Set o = CreateObject("Scripting.Dictionary"): Console.WriteLine TypeName(o) & " " & Err.Number: Err.Clear
#Else
    Console.WriteLine "Nothing 429"
#End If
    For k = 1 To 1000: Set o = CreateObject("OwnCreate.ComPart"): Next
    Set o = Nothing: Set p = Nothing
    Console.WriteLine Made & " made, " & Made - Gone & " left"
End Sub
