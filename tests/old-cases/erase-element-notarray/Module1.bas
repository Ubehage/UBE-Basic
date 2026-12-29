Attribute VB_Name = "Module1"
Option Explicit
Type TA
  Tag As Long
  Arr() As Long
  Fixed(1 To 2) As Long
End Type

Sub Main()
  Dim X(1 To 3) As TA
  Erase X(2).Tag
End Sub
