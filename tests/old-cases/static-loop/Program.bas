Option Explicit
Function Grow() As Long
  Static T As String
  Static D() As String
  Static N As Long
  N = N + 1
  T = T & "ab"
  ReDim Preserve D(1 To N)
  D(N) = T
  Grow = Len(T) + Len(D(N)) + UBound(D)
End Function
Function Main() As Long
  Dim I As Long
  Dim Last As Long
  For I = 1 To 3000
    Last = Grow()
  Next I
  If Last = 15000 Then Main = 0 Else Main = 1
End Function
