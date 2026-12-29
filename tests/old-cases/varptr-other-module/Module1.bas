Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  Module2.M = 33
  If VarPtr(Module2.M) = VarPtr(M) Then Main = PeekLong(VarPtr(Module2.M))
End Function
