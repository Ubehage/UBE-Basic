Attribute VB_Name = "Module1"
Option Explicit

Function Make() As Kid
  Set Make = New Kid
End Function

Sub Main()
  Call Make().Name 5
End Sub
