' Variant comparisons, logic and & of Variants give back their Strings (0.0.98), 2 million times in 32 MB.
Option Explicit
Sub Main()
  Console.Show
  Dim V
  Dim W
  Dim N
  Dim R
  Dim K As Long
  Dim Count As Long
  N = Null
  For K = 1 To 2000000
    V = "text " & K
    W = K
    R = V & W
    If (V < W) Or (R = "x") Then Count = (Count + 1)
    R = (V = "text 5") And Not (W > 3)
    R = N & N
    R = (N = V) Or (W < K)
    If (V & W) > "text" Then Count = (Count + 1)
  Next K
  If (Count = 0) Then Console.WriteLine "never"
End Sub
