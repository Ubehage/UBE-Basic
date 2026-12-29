Attribute VB_Name = "EndObjects"
Option Explicit
' End stops at once: no Class_Terminate runs, not for locals and not for module variables.

Public Held As Counter

Sub Main(): Console.Show
    Dim c As Counter
    Set Held = New Counter
    Held.Title = "held"
    Set c = New Counter
    c.Title = "local"
    Inner
    Console.WriteLine "not reached"
End Sub

Sub Inner()
    Dim x As Counter
    Set x = New Counter
    x.Title = "inner"
    Console.WriteLine "before End"
    End
End Sub
