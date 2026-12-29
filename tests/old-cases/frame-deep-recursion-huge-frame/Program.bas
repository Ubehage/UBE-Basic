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
  Dim X1 As TH, X2 As TH, X3 As TH, X4 As TH, X5 As TH, X6 As TH, X7 As TH, X8 As TH, X9 As TH, X10 As TH, X11 As TH, X12 As TH, X13 As TH, X14 As TH, X15 As TH, X16 As TH, X17 As TH, X18 As TH, X19 As TH, X20 As TH
  PokeLong VarPtr(X1.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X2.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X3.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X4.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X5.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X6.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X7.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X8.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X9.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X10.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X11.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X12.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X13.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X14.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X15.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X16.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X17.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X18.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X19.S.S.S.S.S.S.B), N
  PokeLong VarPtr(X20.S.S.S.S.S.S.B), N
  Deepest = PeekLong(VarPtr(X20.S.S.S.S.S.S.B))
  Down = Down(N + 1)
End Function
Function Main() As Long
  On Error Resume Next
  Main = Down(1)
  If (Err = 28) And (Deepest > 20) And (Deepest < 60) Then Main = 1 Else Main = 2 + Deepest * 10
End Function
