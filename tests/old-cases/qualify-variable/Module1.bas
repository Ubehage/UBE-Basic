Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  Module2.G = 4
  Module2.G = Module2.G + 1
  Main = Module2.G + G
End Function
