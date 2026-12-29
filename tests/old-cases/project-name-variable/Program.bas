Option Explicit
Public Total As Long
Public Type TP
  N As Long
End Type
Public Const KC As Long = 4
Public Enum Colors
  Red = 1
  Green = 2
End Enum
Public Function Twice(ByVal N As Long) As Long
  Twice = N * 2
End Function
Public Sub Other()
  Console.WriteLine "other"
End Sub
Sub Main()
  Console.Show
  Dim RF As Long
  Console.WriteLine "j " & RF.Program.Total
End Sub
