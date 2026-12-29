'An object whose Class_Terminate needs more stack than there is ends: the program ends with error 28.
Option Explicit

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

Sub Main()
  Dim O As Huge

  Console.Show
  Set O = New Huge
  Console.WriteLine "before"
  Set O = Nothing
  Console.WriteLine "after"
End Sub
