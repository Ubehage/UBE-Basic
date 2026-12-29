Attribute VB_Name = "Module1"
Option Explicit
Type TA
  Tag As Long
  Arr() As Long
  Fixed(1 To 2) As Long
End Type

Sub Main()
  Dim X(1 To 3) As TA
  ReDim X(2).Arr(1 To 3) As String
End Sub
