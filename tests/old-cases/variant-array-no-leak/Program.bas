' Arrays stored into Variants (0.0.174) leave nothing behind: copies of String, object and Variant arrays, a
' Variant copied, passed ByRef, ByVal and to a ParamArray, Split and a Function's array, replaced by a number,
' 200000 times within 32 MB.
Option Explicit
Sub Main()
  Dim V As Variant, W As Variant, I As Long
  Dim A(3) As String, X(2) As Variant, O(1) As Object, N(100) As Long
  A(1) = String$(50, "a"): A(3) = "b"
  X(0) = A(1): X(2) = 7
  For I = 1 To 200000
    V = A: W = V: V = X: W = V: V = O: W = V: V = N
    Pass V: PassByVal W: PassAll A, X, N
    V = Split("p,q,r", ","): W = Numbers(): W = 1: V = Empty
  Next I
  If VarType(X(2)) <> 2 Then Err.Raise 5
End Sub
Function Numbers() As Long()
  Dim R(50) As Long
  Numbers = R
End Function
Sub Pass(P As Variant)
  Dim Q As Variant
  Q = P
End Sub
Sub PassByVal(ByVal P As Variant)
  P = 0
End Sub
Sub PassAll(ParamArray P() As Variant)
  Dim Q As Variant
  Q = P(1)
End Sub
