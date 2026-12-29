VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
'An object in a PerThread variable (perthread-basic): it ends with the program.
Option Explicit

Public Name As String

Private Sub Class_Terminate()
  Console.WriteLine "ends " & Name
End Sub
