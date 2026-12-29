Attribute VB_Name = "PowerRules"
Option Explicit
' (the types and helpers that this test needs to see the bits of a Double)
Private Type Halves
  L As Long
  H As Long
End Type
Private Type Whole
  D As Double
End Type
Sub Main(): Console.Show
  Dim I As Integer, L As Long, D As Double, F As Single
  Console.WriteLine "a " & 2 ^ -1 ^ 2
  Console.WriteLine "b " & -2 ^ -2
  Console.WriteLine "c " & 2 * -3 ^ 2
  Console.WriteLine "d " & 3 ^ 2 ^ 2 & " " & 2 ^ 3 ^ 2
  Console.WriteLine "e " & 2 ^ --1
  Console.WriteLine "f " & 2 ^ 3 * 2
  Console.WriteLine "g " & -3 ^ 2 + 1
  Console.WriteLine "h " & 2 ^ 3 Mod 3
  I = 3: L = 2: F = 2
  Console.WriteLine "i " & I ^ L * 0.1! & " " & F ^ F * 0.1!
  Console.WriteLine "j " & 1E+200 ^ 0
  Console.WriteLine "k " & (-8) ^ 3 & " " & (-0.5) ^ 2 & " " & 0 ^ 0.5 & " " & 1 ^ 1E+300
  On Error Resume Next
  D = -1: D = 10 ^ 309: Console.WriteLine "l " & Err.Number & " " & D: Err.Clear
  D = -1: D = 2 ^ 1E+300: Console.WriteLine "m " & Err.Number & " " & D: Err.Clear
  D = -1: D = 0.5 ^ 1E+300: Console.WriteLine "n " & Err.Number & " " & D: Err.Clear
  D = -1: D = 0 ^ 0: Console.WriteLine "o " & Err.Number & " " & D: Err.Clear
  D = -1: D = 10 ^ -400: Console.WriteLine "p " & Err.Number & " " & D: Err.Clear
  D = -1: D = (-2) ^ 0.5: Console.WriteLine "q " & Err.Number & " " & D: Err.Clear
  D = -1: D = (-2) ^ 1E+300: Console.WriteLine "r " & Err.Number & " " & D: Err.Clear
  L = -1: L = 2 ^ 40: Console.WriteLine "t " & Err.Number & " " & L: Err.Clear
  I = -1: I = 2.5 ^ 1: Console.WriteLine "u " & Err.Number & " " & I: Err.Clear
  D = -1: D = 2 ^ 1024: Console.WriteLine "w " & Err.Number & " " & D: Err.Clear
  D = -1: D = 0 ^ -1: Console.WriteLine "x " & Err.Number & " " & D: Err.Clear
  On Error GoTo 0
  Console.WriteLine "v " & 2^3 & " " & 2^(1+1) & " " & 2^I & " " & &H10^2 & " " & 2 ^ +2 & " " & 5^ + 1
End Sub
Function HalfOf(ByVal D As Double, ByVal High As Boolean) As Long
  Dim P As Halves, Q As Whole
  Q.D = D
  LSet P = Q
  If High Then HalfOf = P.H Else HalfOf = P.L
End Function
Function HexOf(ByVal V As Long) As String
  Dim I As Long, N As Long
  For I = 1 To 8
    N = V And 15
    HexOf = Mid$("0123456789ABCDEF", N + 1, 1) & HexOf
    V = (V And &HFFFFFFF0) \ 16 And &HFFFFFFF
  Next
End Function
