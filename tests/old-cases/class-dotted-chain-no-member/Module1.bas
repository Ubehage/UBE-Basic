Attribute VB_Name = "Module1"
Option Explicit

Function Make() As C
  Set Make = New C
End Function

Sub Main()
  Dim X As C
  Set X = New C
  Console.WriteLine X.Other.Nope
End Sub
