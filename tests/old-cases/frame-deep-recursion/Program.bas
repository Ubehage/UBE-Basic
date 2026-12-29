Type TB
  A As LongLong
  B As LongLong
End Type
Type TC
  P As TB
  Q As TB
  R As TB
  S As TB
End Type
Type TD
  P As TC
  Q As TC
  R As TC
  S As TC
End Type
Type TE
  P As TD
  Q As TD
  R As TD
  S As TD
End Type
Type TF
  P As TE
  Q As TE
  R As TE
  S As TE
End Type
Type TG
  P As TF
  Q As TF
  R As TF
  S As TF
End Type
Type TH
  P As TG
  Q As TG
  R As TG
  S As TG
End Type
Dim Deepest As Long
Function Down(ByVal N As Long) As Long
  On Error Resume Next
  Dim X As TG
  PokeLong VarPtr(X.S.S.S.S.S.B), N
  Deepest = PeekLong(VarPtr(X.S.S.S.S.S.B))
  Down = Down(N + 1)
End Function
Function Main() As Long
  On Error Resume Next
  Main = Down(1)
  If (Err = 28) And (Deepest > 1000) Then Main = 1 Else Main = 2
End Function
