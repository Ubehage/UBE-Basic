Option Explicit

Public Function Use8() As Long
  Dim S As String
  S = P
  Use8 = (Len(S) \ 819200)
End Function
