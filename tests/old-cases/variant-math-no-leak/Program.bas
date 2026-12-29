' Fix, Int, Abs, Sgn, Round and Str of a Variant (0.0.108) leave no String or Variant behind, also when they
' fail (a String that is no number: error 13; Round with 23 places: error 5), 300000 times within 32 MB.
Option Explicit
Sub Main()
  Dim V As Variant, W As Variant, X As Variant, I As Long, D As Double
  On Error Resume Next
  X = "x" & String$(60, "y")
  For I = 1 To 300000
    V = I + 0.25: W = Fix(V): W = Int(V): W = Abs(V): D = Sgn(V): W = Round(V, 1): W = Str(V)
    V = (I & ".5") & String$(40, " "): W = Str(V): W = Round(V): W = Abs(V)
    W = Fix(X): W = Str(X): W = Round(V, 23): D = Sgn(X)
  Next I
  On Error GoTo 0
  If Fix(V) <> 300000 Then Err.Raise 6
End Sub
