Option Explicit
Const C1 = 12# ^ 34
Const C2 = 9# ^ 17
Const C3 = 3# ^ 34
Const C4 = 25# ^ 11.5
Const C5 = 625# ^ 5.75
Const C6 = 390625# ^ 2.875
Const C7 = 5# ^ 23
Const C8 = (-12#) ^ 34
Const C9 = (-5#) ^ 23
Const C10 = (-7#) ^ 19
Const C11 = 49# ^ 9.5
Const C12 = 6# ^ 34
Const C13 = (0.5# ^ 43) ^ 25
Const C14 = (2# ^ 43) ^ (-25)
Const C15 = 0.5# ^ 1075
Const C16 = (3# * 0.5# ^ 215) ^ 5
Const C17 = (-3# * 0.5# ^ 215) ^ 5
Const C18 = 2# ^ 0.5
Const C19 = 10# ^ (-0.5)
Const C20 = (0.5# ^ 43) ^ 24.98
Function Bits(ByVal D As Double) As String
  Dim H As Long, L As Long
  L = PeekLong(VarPtr(D))
  H = PeekLong(VarPtr(D) + 4)
  Bits = Right$("0000000" & Hex$(H), 8) & Right$("0000000" & Hex$(L), 8)
End Function
Sub One(ByVal N As Long, ByVal C As Double, ByVal X As Double, ByVal Y As Double)
  Console.WriteLine N & " " & Bits(C) & " " & Bits(X ^ Y)
End Sub
Sub Main()
  Console.Show
  One 1, C1, 12, 34
  One 2, C2, 9, 17
  One 3, C3, 3, 34
  One 4, C4, 25, 11.5
  One 5, C5, 625, 5.75
  One 6, C6, 390625, 2.875
  One 7, C7, 5, 23
  One 8, C8, -12, 34
  One 9, C9, -5, 23
  One 10, C10, -7, 19
  One 11, C11, 49, 9.5
  One 12, C12, 6, 34
  One 13, C13, 0.5 ^ 43, 25
  One 14, C14, 2 ^ 43, -25
  One 15, C15, 0.5, 1075
  One 16, C16, 3 * 0.5 ^ 215, 5
  One 17, C17, -3 * 0.5 ^ 215, 5
  One 18, C18, 2, 0.5
  One 19, C19, 10, -0.5
  One 20, C20, 0.5 ^ 43, 24.98
End Sub
