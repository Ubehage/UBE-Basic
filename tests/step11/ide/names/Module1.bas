Attribute VB_Name = "Module1"
Option Explicit

Public Greeting As String

Public Sub Main()
    Greeting = "Hello"
    Main2
End Sub

Public Sub Main2()
    Dim total As Long, c As Clock
    Set c = New Clock
    total = c.Rounds + 1
    c.Rounds = total
    FNames.Show
End Sub
