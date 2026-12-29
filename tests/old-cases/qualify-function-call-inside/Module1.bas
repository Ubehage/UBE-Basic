Attribute VB_Name = "Module1"
Option Explicit
Function Down(ByVal N As Long) As Long
  If N = 0 Then
    Down = 0
  Else
    Down = Module1.Down(N - 1) + 1
  End If
End Function

Function Main() As Long
  Main = Down(10)
End Function
