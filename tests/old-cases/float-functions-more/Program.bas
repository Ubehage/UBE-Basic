Option Explicit
Sub E(ByVal Label As String, ByVal N As Long)
  Console.WriteLine Label & " err " & N
End Sub
Sub Main()
  Console.Show
  Dim D As Double, F As Single, L As Long, I As Integer
  Console.WriteLine Abs("-2.5") & " " & Int("-2.5") & " " & Fix("2.7") & " " & Round("2.345", 2) & " " & Sgn("-0.5")
  Console.WriteLine CInt("2.5") & " " & CDbl("0.1") * 3 & " " & CSng("0.1") / 3 & " " & CDbl(7) / 2
  Console.WriteLine Round(9.995, 2) & " " & Round(-0.004, 2) & " " & Round(1E-20, 2) & " " & Round(123456.789, 1)
  Console.WriteLine Round(1E-23, 22) & " " & Round(5E-23, 22) & " " & Round(0.1 + 0.2, 2) & " " & Round(-1.5) & " " & Round(-0.4)
  F = 1.005
  Console.WriteLine Round(F, 2) & " " & Round(F) & " " & Int(F) & " " & Fix(-F) & " " & Abs(-F) & " " & Sgn(F)
  L = -7
  Console.WriteLine Round(L, 2) & " " & Int(L) & " " & Fix(L) & " " & Abs(L) & " " & Round(L)
  D = 2.5
  Console.WriteLine Round(D) + Round(D * 3) & " " & Int(D) * Fix(-D) & " " & CInt(D) + CInt(-D) & " " & CInt(-32768) & " " & CInt(True)
  On Error Resume Next
  D = -99: D = Abs("abc"): E "Abs abc " & D, Err.Number: Err.Clear
  D = -99: D = Round("x", 1): E "Round x " & D, Err.Number: Err.Clear
  L = -99: L = Round(L, 23): E "Round L 23 " & L, Err.Number: Err.Clear
  I = -99: I = CInt(40000): E "CInt 40000 " & I, Err.Number: Err.Clear
  I = -99: I = CInt(-32769.5): E "CInt -32769.5 " & I, Err.Number: Err.Clear
  F = -99: F = CSng("1E50"): E "CSng 1E50 " & F, Err.Number: Err.Clear
  D = -99: D = CDbl(1E+300 * 1E+10): E "CDbl overflow " & D, Err.Number: Err.Clear
  D = -99: D = Round(2.5, 22): E "Round 22 " & D, Err.Number: Err.Clear
End Sub
