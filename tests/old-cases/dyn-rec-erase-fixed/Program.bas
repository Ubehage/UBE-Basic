Type TR
  L As Long
  S As String
  V(1 To 2) As Long
End Type

Type TN
  A As Long
  B As Integer
End Type

Sub Clear(P() As TR)
  Erase P
End Sub

Function Main() As Long
  Dim T(1 To 3) As TR
  Dim U(1 To 2) As TN
  Dim W(1 To 2) As TR
  Dim R As Long
  T(1).L = 5
  T(1).S = "x"
  T(1).V(2) = 6
  Erase T
  R = T(1).L + Len(T(1).S) + T(1).V(2) + UBound(T)
  U(2).A = 7
  U(2).B = 8
  Erase U
  R = (R * 10) + U(2).A + U(2).B
  W(2).S = "abc"
  W(2).L = 4
  Clear W
  R = (R * 10) + W(2).L + Len(W(2).S) + UBound(W)
  Main = R
End Function
