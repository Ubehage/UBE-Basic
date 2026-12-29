Attribute VB_Name = "Module1"
Option Explicit

Private Type Pair
  First As Class1
  N As Long
End Type

Sub Main()
  Dim R As Pair
  Set R.N = New Class1
End Sub
