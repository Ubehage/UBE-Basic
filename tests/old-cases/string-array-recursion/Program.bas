Function Build(ByVal N As Long) As String
  Dim A(1) As String
  If N = 0 Then
    Build = ""
    Exit Function
  End If
  A(0) = CStrDigit(N Mod 10)
  A(1) = Build(N - 1)
  Build = A(1) & A(0)
End Function

Function CStrDigit(ByVal D As Long) As String
  CStrDigit = ChrW$(48 + D)
End Function

Function Main() As Long
  Dim I As Long
  Dim S As String
  For I = 1 To 200
    S = Build(1000)
  Next I
  If Len(S) = 1000 And Left$(S, 12) = "123456789012" Then Main = 1
End Function
