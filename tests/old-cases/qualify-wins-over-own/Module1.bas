Attribute VB_Name = "Module1"
Option Explicit
Dim Own As Long

Sub S()
  Own = 100
End Sub

Function Main() As Long
  Module2.S
  Main = Own + G
End Function
