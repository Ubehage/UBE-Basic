Attribute VB_Name = "Module1"
Option Explicit

Private Type Pair
  First As Kid
  Count As Long
End Type

Sub Main()
  Dim R(1 To 2) As Pair
  Call R(1).Count
End Sub
