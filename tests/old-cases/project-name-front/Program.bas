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
  Dim K As RF.Kid
  Dim T As RF.TP
  Dim T2 As RF.Program.TP
  Dim C As RF.Colors
  RF.Program.Total = 5
  Console.WriteLine "a " & RF.Program.Total & " " & RF.Program.Twice(3) & " " & RF.Program.KC & " " & RF.Program.Red
  RF.Program.Other
  Call RF.Program.Other
  RF.Console.WriteLine "b"
  Set K = New RF.Kid
  K.N = 2
  Console.WriteLine "c " & TypeName(K)
  Console.WriteLine "d " & RF.Total & " " & RF.Twice(4) & " " & RF.KC & " " & RF.Red
  RF.Other
  T.N = 1
  T2.N = 2
  C = RF.Colors.Green
  Console.WriteLine "e " & T.N & T2.N & C & RF.Program.Colors.Red
  Console.WriteLine "i " & rf.program.total & Rf.Twice(2)
End Sub
