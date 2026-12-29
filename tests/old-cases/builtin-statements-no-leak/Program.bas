' Built-in functions as statements (0.0.139) free the String they give, also given Variants and when they fail
' (Chr -1: error 5), 300000 times within 32 MB; UBE's own ChrA and AscA may stand as statements too.
Option Explicit
Sub Main()
  Dim S As String, V As Variant, I As Long
  On Error Resume Next
  S = String$(50, "a")
  V = S
  For I = 1 To 300000
    UCase S
    Replace S, "a", "bc"
    Call Mid(S, 2)
    Left V, 20
    StrReverse V
    Space 40
    Chr -1
    ChrA 65
    AscA S
    Str 5.5
  Next I
  On Error GoTo 0
  If Len(S) <> 50 Then Err.Raise 6
End Sub
