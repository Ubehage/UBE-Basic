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
Function Main() As Long
  Dim X As TG, Y As TG, Z As TG, W As TG
  X.P.P.P.P.P.A = 5
  Y = X
  PokeLong VarPtr(Z.S.S.S.S.S.B), 7
  W = Z
  Main = PeekLong(VarPtr(W.S.S.S.S.S.B)) + Y.P.P.P.P.P.A + PeekLong(VarPtr(X.S.S.S.S.S.B))
End Function
