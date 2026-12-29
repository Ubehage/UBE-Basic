' Variant operations give back their Strings (0.0.97): + of Strings, a String operand stored into a Variant
' of its own, results stored, passed and read, Null results and failed operations, 2 million times in 32 MB.
Option Explicit
Function Twice(ByVal V As Variant) As Variant
  On Error Resume Next
  Twice = V + V
End Function
Sub Main()
  On Error Resume Next
  Console.Show
  Dim V
  Dim W
  Dim R
  Dim S As String
  Dim K As Long
  Dim Total As Long
  For K = 1 To 2000000
    V = "text " & K
    W = V + "more"
    S = "typed" + W
    R = Twice(V) + (K Mod 7)
    Total = (Total + Len(W + V) + Len(S))
    R = (K * 2) - V
    Err.Clear
    W = Null
    R = W + V
    R = (V + 1) * (K + 0.5)
    Err.Clear
  Next K
  If (Total = 0) Then Console.WriteLine "never"
End Sub
