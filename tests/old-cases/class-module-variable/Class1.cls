VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Option Explicit

Public Name As String

Public Function Greet(ByVal Whom As String) As String
  Greet = Name & " greets " & Whom
End Function

Private Sub Class_Terminate()
  Console.WriteLine "term " & Name
End Sub
