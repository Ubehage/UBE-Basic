Attribute VB_Name = "Module2"
Option Explicit
Public Sub Keep()
  Static N As Long
  N = N + 1
  Console.WriteLine "Module2 " & N
End Sub
Public Static Function Twice() As Long
  Dim K As Long
  K = K + 2
  Twice = K
End Function
