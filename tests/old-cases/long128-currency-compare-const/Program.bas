Attribute VB_Name = "Program"
'A Long128 constant compared with a Currency in a constant compares as Doubles, as in a program (LANGUAGE.md, Long128).
Option Explicit
Const K = 99999999999999999999
Const KG = (K > 1@)
Const KL = (1@ < -K)
Const KE = (K = 1@)
Const KN = (-K <> -1@)
Const KGE = (1@ >= K)
Const KLE = (-K <= -1@)
Const SL = (5 < 5.5@)
Const SE = (-3@ = -3)

'Returns T or F.
Function B(ByVal Truth As Boolean) As String
  If Truth Then B = "T" Else B = "F"
End Function

Sub Main()
  Console.Show
  Console.WriteLine "constants " & B(KG) & B(KL) & B(KE) & B(KN) & B(KGE) & B(KLE) & B(SL) & B(SE)
End Sub
