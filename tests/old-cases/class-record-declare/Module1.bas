Attribute VB_Name = "Module1"
Option Explicit

Private Type Pair
  First As Class1
  N As Long
End Type

Private Declare Sub Take Lib "kernel32" (R As Pair)

Sub Main()
  Dim R As Pair
  Take R
End Sub
