Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  If GetTickCount() <> 0 Then Main = 1
  If Module2.GetTickCount <> 0 Then Main = Main + 2
End Function
