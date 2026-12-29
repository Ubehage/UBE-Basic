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
Function Make(ByVal V As Long) As TH
  Make.S.S.S.S.S.S.B = V
End Function
Function Main() As Long
  Dim I As Long, X As TH
  For I = 1 To 100
    X = Make(I)
    Main = Main + X.S.S.S.S.S.S.B
  Next I
  Main = Main - 5000
End Function
