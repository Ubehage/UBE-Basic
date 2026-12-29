VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Class1"
Option Explicit

Public Name As String

Private Sub Class_Initialize()
  Made = Made + 1
  Name = "o" & Made
  Console.WriteLine "init " & Name
End Sub

Private Sub Class_Terminate()
  Console.WriteLine "term " & Name
End Sub
