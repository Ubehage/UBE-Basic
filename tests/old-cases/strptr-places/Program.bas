Type TR
  N As Long
  S As String
End Type
Dim G As String
Function FirstOf(ByRef S As String) As Long
  FirstOf = PeekInteger(StrPtr(S))
End Function
Function FirstCopy(ByVal S As String) As Long
  FirstCopy = PeekInteger(StrPtr(S))
End Function
Function Main() As Long
  Dim A(2) As String
  Dim R As TR
  Dim Rs(1) As TR
  A(1) = "b"
  R.S = "c"
  Rs(1).S = "d"
  G = "e"
  If PeekInteger(StrPtr(A(1))) <> 98 Then Exit Function
  If PeekInteger(StrPtr(R.S)) <> 99 Then Exit Function
  If PeekInteger(StrPtr(Rs(1).S)) <> 100 Then Exit Function
  If PeekInteger(StrPtr(G)) <> 101 Then Exit Function
  If FirstOf(A(1)) <> 98 Then Exit Function
  If FirstCopy(R.S) <> 99 Then Exit Function
  With R
    If StrPtr(.S) <> StrPtr(R.S) Then Exit Function
  End With
  If StrPtr(A(0)) <> 0 Then Exit Function
  Main = 1
End Function
