' What reads and takes the array a Variant holds (0.0.174) leaves nothing behind: Array, nested arrays and
' their elements, Erase, L = V and X = Array(...), a failed L = V (error 13), Join, LBound and UBound,
' 200000 times within 32 MB.
Option Explicit
Sub Main()
  Dim V As Variant, W As Variant, I As Long, S As String, N As Long
  Dim L() As String, X() As Variant, K() As Long
  On Error Resume Next
  For I = 1 To 200000
    V = Array(String$(40, "a"), Array("b", 2), 3)
    S = V(0): W = V(1): S = W(0) & V(1)(0)
    N = LBound(V) + UBound(V(1))
    S = Join(V(1), "-")
    Erase V
    V = Split("p,q,r", ",")
    L = V: S = Join(V)
    K = V
    Err.Clear
    X = Array("x", Array(1), "y")
    W = X: Erase W
    V = Empty
  Next I
  If (UBound(L) <> 2) Then Err.Raise 5
End Sub
