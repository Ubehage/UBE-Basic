Attribute VB_Name = "Module1"
Option Explicit
Const W = PC + 1
Const X = Module2.PC + 2

Function Main() As Long
  If W = 71 And X = 72 And PC = 70 And GC = 73 And PD = 71 And Module2.PC = 70 Then Main = 100
End Function
