Type TI
  S As String
  N() As Long
End Type

Type TT
  V() As Long
  S() As String
  R() As TI
End Type

Dim G As TT

Sub Grow(X As TI)
  ReDim X.N(1 To 1000)
  X.S = String$(1000, "s")
End Sub

Function Round(ByVal N As Long) As Long
  Dim A As TT
  Dim B As TT
  Dim L() As TT
  Dim I As Long
  ReDim A.V(1 To 10000)
  ReDim A.S(1 To 100)
  For I = 1 To 100
    A.S(I) = String$(1000, "a")
  Next I
  ReDim A.R(1 To 100)
  For I = 1 To 100
    Grow A.R(I)
  Next I
  B = A
  G = B
  ReDim L(1 To 3)
  L((N Mod 3) + 1) = A
  Select Case (N Mod 3)
    Case 0
      ReDim L(1 To 2)
    Case 1
      Erase L
  End Select
  Round = 1
End Function

Function Main() As Long
  Dim I As Long
  Dim R As Long
  For I = 1 To 1000
    R = R + Round(I)
  Next I
  Main = R
End Function
