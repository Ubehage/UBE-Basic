Attribute VB_Name = "Module1"
Option Explicit

Private Type Pair
  First As Class1
  N As Long
End Type

Sub Main()
  Dim R(1 To 2) As Pair
  Set R(1).First = 5
End Sub
