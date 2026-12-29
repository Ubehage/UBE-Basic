Option Explicit
Sub P(ByVal Label As String, ByVal D As Double)
  Console.WriteLine Label & "|" & CStr(D) & "|"
End Sub
Sub E(ByVal Label As String, ByVal N As Long)
  Console.WriteLine Label & "|err " & N & "|"
End Sub
Sub Main()
  Console.Show
  Dim D As Double, F As Single, X As Double, I As Integer, L As Long, K As Long
  P "Int 2.5", Int(2.5): P "Int -2.5", Int(-2.5): P "Int -0.5", Int(-0.5): P "Int 1E20", Int(1E+20): P "Int -1E-300", Int(-1E-300)
  P "Fix 2.5", Fix(2.5): P "Fix -2.5", Fix(-2.5): P "Fix -0.5", Fix(-0.5): P "Fix 1E300", Fix(1E+300)
  P "Int 4503599627370495.5", Int(4503599627370495.5): P "Int -4503599627370495.5", Int(-4503599627370495.5)
  F = -2.7: P "Int F -2.7", Int(F): P "Fix F -2.7", Fix(F)
  P "Abs -2.5", Abs(-2.5): P "Abs -1E300", Abs(-1E+300): P "Sgn -0.5", Sgn(-0.5): P "Sgn 0.0", Sgn(0#): P "Sgn 1E-300", Sgn(1E-300)
  P "Round 2.5", Round(2.5): P "Round 3.5", Round(3.5): P "Round -2.5", Round(-2.5): P "Round -3.5", Round(-3.5): P "Round 0.5", Round(0.5)
  P "Round 2.4999", Round(2.4999): P "Round 1E15+0.5", Round(1E+15 + 0.5)
  P "Round 2.345,2", Round(2.345, 2): P "Round 2.355,2", Round(2.355, 2): P "Round 1.005,2", Round(1.005, 2)
  P "Round 0.125,2", Round(0.125, 2): P "Round 0.375,2", Round(0.375, 2): P "Round 2.675,2", Round(2.675, 2)
  P "Round 1.15,1", Round(1.15, 1): P "Round 1.25,1", Round(1.25, 1): P "Round 1.35,1", Round(1.35, 1): P "Round 1.45,1", Round(1.45, 1)
  P "Round 0.285,2", Round(0.285, 2): P "Round 1234.5678,3", Round(1234.5678, 3): P "Round -2.345,2", Round(-2.345, 2)
  P "Round 1/3,10", Round(1 / 3, 10): P "Round 1/3,15", Round(1 / 3, 15): P "Round 1/3,22", Round(1 / 3, 22)
  P "Round 1E300,2", Round(1E+300, 2): P "Round 123.456,0", Round(123.456, 0): P "Round 5.5,0", Round(5.5, 0)
  P "Round 0.0001234,6", Round(0.0001234, 6): P "Round 2.5,1", Round(2.5, 1): P "Round 1.0000000000000002,15", Round(1.0000000000000002, 15)
  P "Round 8.345,2", Round(8.345, 2): P "Round 10.345,2", Round(10.345, 2): P "Round 4.45,1", Round(4.45, 1): P "Round 0.045,2", Round(0.045, 2)
  F = 2.345: P "Round F 2.345,2", Round(F, 2): F = 0.125: P "Round F 0.125,2", Round(F, 2)
  On Error Resume Next
  X = -99: X = Round(2.5, -1): E "Round 2.5,-1", Err.Number: Err.Clear
  X = -99: X = Round(2.5, 23): E "Round 2.5,23 " & X, Err.Number: Err.Clear
  X = -99: X = Round(2.5, 2.6): E "Round 2.5,2.6 " & X, Err.Number: Err.Clear
  F = -99: F = CSng(1E+300): E "CSng 1E300", Err.Number: Err.Clear
  F = -99: F = CSng(1E-300): E "CSng 1E-300 " & F, Err.Number: Err.Clear
  I = -99: I = CInt(2.5): E "CInt 2.5 " & I, Err.Number: Err.Clear
  I = -99: I = CInt(3.5): E "CInt 3.5 " & I, Err.Number: Err.Clear
  I = -99: I = CInt(32767.5): E "CInt 32767.5 " & I, Err.Number: Err.Clear
  I = -99: I = CInt(-32768.5): E "CInt -32768.5 " & I, Err.Number: Err.Clear
  L = -99: L = CLng(-2.5): E "CLng -2.5 " & L, Err.Number: Err.Clear
  L = -99: L = CLng(2147483647.5): E "CLng 2147483647.5 " & L, Err.Number: Err.Clear
  D = -99: D = CDbl("2.5"): E "CDbl str " & D, Err.Number: Err.Clear
  D = -99: D = Abs(-2147483648#): E "Abs big " & D, Err.Number: Err.Clear
  L = -2147483647 - 1: D = -99: D = Abs(L): E "Abs minLong " & D, Err.Number: Err.Clear
  I = -32768: I = Abs(I): E "Abs minInt " & I, Err.Number: Err.Clear
  K = -99: K = Int(-2147483648.5): E "Int to long " & K, Err.Number: Err.Clear
End Sub
