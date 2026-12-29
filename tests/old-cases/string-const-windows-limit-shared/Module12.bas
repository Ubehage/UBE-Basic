Option Explicit

Public Function Use12() As Long
  Dim S As String
  S = P
  Use12 = (Len(S) \ 819200)
End Function
