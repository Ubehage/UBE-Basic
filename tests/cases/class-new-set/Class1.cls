VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Class1"
Option Explicit

Private Name As String

Private Sub Class_Initialize()
  Made = Made + 1
  Name = "o" & Made
  Console.WriteLine "init " & Name
  If FailInit Then Err.Raise 5
End Sub

Private Sub Class_Terminate()
  On Error Resume Next
  Console.WriteLine "term " & Name
End Sub
