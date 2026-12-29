Attribute VB_Name = "CopyMain"
Option Explicit

Private Names As Collection

Sub Main()
    Dim s As String, c As Collection, o As Object
    s = Left("hello", 3)
    Set c = New Collection
    c.Add "one"
    s = Format$(#12/30/2026#, "dddd")
    s = Replace("a.b", ".", "")
    Set o = c
    o.Add "two"
    s = Mid$("the end", 5)
End Sub
