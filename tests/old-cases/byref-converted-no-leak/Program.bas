Option Explicit

'The length of a ByRef String, which it changes (the copy).
Function LenOf(S As String) As Long
  LenOf = Len(S)
  S = S & "changed"
End Function

'A ByRef Long, doubled; raises error 5 when Fail is True.
Function Twice(N As Long, ByVal Fail As Boolean) As Long
  Twice = N * 2
  N = 0
  If Fail Then Err.Raise 5
End Function

'The VarType of a ByRef Variant, which it changes.
Function KindOf(V As Variant) As Long
  KindOf = VarType(V)
  V = "changed"
End Function

'Converted copies for ByRef parameters of the other kind (String copies of numbers, numbers read from Strings and
'from Variants, Variants of Strings), 300000 times: each copy is freed after its call, also when the call raises an
'error. Exit 1 when every round matched and the last error is 5.
Function Main() As Long
  Dim I As Long, S As String, V As Variant, Cnt As Long, R As Long
  On Error Resume Next
  S = String$(20, "1")
  For I = 1 To 300000
    V = CStr(I)
    R = LenOf((I)) + LenOf(I * 2.5) + Twice(CStr(I), False) + Twice(V & "", False) + KindOf(S & "x") + LenOf(V + 1)
    If (R = (Len(CStr(I)) + Len(CStr(I * 2.5)) + (4 * I) + 8 + Len(CStr(I + 1)))) Then Cnt = Cnt + 1
    R = LenOf((I)) + Twice(Left$(S, 3), True)
  Next I
  If ((Cnt = 300000) And (Err.Number = 5)) Then Main = 1
End Function
