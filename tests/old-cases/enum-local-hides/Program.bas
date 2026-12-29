Attribute VB_Name = "Module1"
Enum E
  A = 3
End Enum

Sub Main()
  Console.Show
  Const A As Long = 9
  Console.WriteLine A & " " & E.A
  Other
End Sub

Sub Other()
  Dim A As Long
  A = 12
  Console.WriteLine A & " " & E.A & " " & Module1.A
End Sub
