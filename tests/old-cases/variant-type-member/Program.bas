' Variant members of a Type (0.0.104), as VB6 (measured 2026-12-11): stored, read, copied with the record,
' passed ByRef, in nested records, arrays of them, a Function's record, With, Select Case. VB6 writes 2.5 as
' "2,5" on this PC; UBE always "2.5" (owner's rule). Len of a record is UBE's 64-bit layout, as LenB, since 0.0.283
' (owner, 2026-12-20): Len(R) 40, Len(P) 32, Len(O) 88 (VB6 24, 17 and 56; a Variant counts 16 there).
Option Explicit
Private Type Rec
  A As Long
  V As Variant
  S As String
End Type
Private Type Plain
  W As Variant
  B As Byte
End Type
Private Type Outer
  R As Rec
  Arr(1 To 2) As Variant
End Type
Private Sub Show(ByVal Title As String, X As Variant)
  Console.WriteLine Title & ": VarType " & VarType(X) & " [" & X & "]"
End Sub
Private Sub Change(X As Variant)
  X = "changed"
End Sub
Private Function Make(ByVal N As Long) As Rec
  Make.A = N
  Make.V = "made" & N
End Function
Sub Main()
  Console.Show
  Dim R As Rec, R2 As Rec, P As Plain, O As Outer, L(1 To 3) As Rec, I As Long
  Console.WriteLine "Len(R)=" & Len(R) & " LenB(R)=" & LenB(R) & " Len(P)=" & Len(P) & " Len(O)=" & Len(O)
  Show "fresh", R.V
  R.V = 5: Show "5", R.V
  R.V = "text": Show "text", R.V
  R.V = 2.5: Show "2.5", R.V
  R.V = Null: Console.WriteLine "Null: VarType " & VarType(R.V) & " IsNull " & IsNull(R.V)
  R.V = "abc": R2 = R: R.V = "xyz": Show "copy keeps", R2.V
  Show "orig", R.V
  Change R.V: Show "ByRef changed", R.V
  R.V = 7: R.V = R.V + 1: Show "R.V + 1", R.V
  Console.WriteLine "compare: " & (R.V = 8) & " " & (R.V > "10")
  P.W = True: Show "P.W", P.W
  Console.WriteLine "P.W VarType " & VarType(P.W)
  O.R.V = "deep": Show "O.R.V", O.R.V
  O.Arr(2) = 3.5: Show "O.Arr(2)", O.Arr(2)
  For I = 1 To 3: L(I).V = I * 10: Next I
  Show "L(3).V", L(3).V
  R2 = Make(4): Show "Make", R2.V
  Show "Make(9).V", Make(9).V
  With R
    .V = "with": Show "With", .V
  End With
  Select Case R.V
    Case "with": Console.WriteLine "select ok"
  End Select
  Console.WriteLine "Len(R.V)=" & Len(R.V) & " Mid=" & Mid(R.V, 2, 2) & " TypeName=" & TypeName(R.V)
  R.V = Empty: Console.WriteLine "Empty: " & IsEmpty(R.V)
End Sub
