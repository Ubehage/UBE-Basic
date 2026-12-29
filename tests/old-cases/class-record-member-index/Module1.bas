Attribute VB_Name = "Module1"
Option Explicit

Private Type Pair
  First As Kid
  Count As Long
End Type

Sub Main()
  Dim R(1 To 2) As Pair
  Dim X As Long
  X = R(1).Count(2)
End Sub
