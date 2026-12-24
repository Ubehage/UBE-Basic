' Join of a Variant array (0.0.106), as VB6 (measured 2026-12-12): each element as its text, Null error 94,
' Empty "", True "True"; a Variant separator; without one a space. Fractions with a point (owner's rule).
Option Explicit
Private Sub Show(ByVal Title As String, ByVal S As String)
  Console.WriteLine Title & ": err=" & Err.Number & " [" & S & "]"
  Err.Clear
End Sub

Sub Main()
  On Error Resume Next
  Console.Show
  Dim A(2) As Variant, V As Variant, S As String, D() As Variant, E() As Variant, M() As Variant
  A(0) = "a": A(1) = 2: A(2) = 1.5
  S = "": S = Join(A, "-"): Show "variant array", S
  A(1) = Null
  S = "": S = Join(A, "-"): Show "with null", S
  A(1) = Empty
  S = "": S = Join(A, "-"): Show "with empty", S
  A(1) = True
  S = "": S = Join(A, "-"): Show "with boolean", S
  A(1) = 2: V = "+"
  S = "": S = Join(A, V): Show "variant separator", S
  S = "": S = Join(A): Show "no separator", S
  S = "x": S = Join(E, ","): Show "never dimensioned", S
  ReDim D(1 To 3): D(1) = "x": D(3) = CCur(1.25)
  S = "": S = Join(D, ""): Show "dynamic", S
  V = "z": D(2) = V
  Show "inline", Join(D, ", ") & "!"
  Err.Number = 11: S = Join(A, "/"): Show "Err kept", S
  ReDim M(1, 1)
  S = "kept": S = Join(M, ","): Show "two dimensions", S
End Sub
