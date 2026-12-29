Option Explicit

Function Main() As Long
  Dim X As String
  Dim A() As String

  X = Replace(String$(1000000, "*"), "*", "x,")
  If (Len(X) <> 2000000) Then Exit Function
  A = Split(X, ",")
  If (UBound(A) <> 1000000) Then Exit Function
  If ((A(0) <> "x") Or (A(999999) <> "x") Or (A(1000000) <> "")) Then Exit Function
  A = Split(X, ",", 500000)
  If (UBound(A) <> 499999) Then Exit Function
  If ((Len(A(499999)) <> 1000002) Or (Left$(A(499999), 4) <> "x,x,")) Then Exit Function
  A = Split(String$(1000000, "x"), ",")
  If ((UBound(A) <> 0) Or (Len(A(0)) <> 1000000)) Then Exit Function
  Main = 42
End Function
