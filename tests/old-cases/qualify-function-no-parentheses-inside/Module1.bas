Attribute VB_Name = "Module1"
Option Explicit
Dim Depth As Long

Function F1() As Long
  Depth = Depth + 1
  If Depth < 5 Then F1 = Module1.F1
  If Depth >= 5 Then F1 = 1
End Function

Function Main() As Long
  Main = F1()
End Function
