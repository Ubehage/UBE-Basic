Option Explicit

Private Type R
  M As String
End Type

'The length of a String passed ByVal.
Function LenOf(ByVal S As String) As Long
  LenOf = Len(S)
End Function

'Gives "" (a text), or raises error 5 when Fail is True.
Function FE(ByVal Fail As Boolean) As String
  FE = ""
  If Fail Then Err.Raise 5
End Function

'Empty texts and null Strings stored, copied, joined, passed, held in Variants, records and arrays, 300000 times: the
'empty text is never freed or leaked, and every String made is freed. Exit 1 when every round matched (StrPtr of an
'empty text is not 0, of a null one 0) and the last error is 5.
Function Main() As Long
  Dim I As Long, S As String, T As String, V As Variant, X As R, A() As String, Cnt As Long
  On Error Resume Next
  For I = 1 To 300000
    S = ""
    T = S & vbNullString
    V = T
    X.M = Left$(CStr(I), 0)
    ReDim A(2)
    A(1) = Mid$(T, 1) & Trim$("  ")
    S = S & CStr(I)
    If ((StrPtr(T) <> 0) And (StrPtr(X.M) <> 0) And (StrPtr(A(1)) <> 0) And (StrPtr(A(2)) = 0) And (LenOf(V) = 0) And (LenOf(S) = Len(CStr(I)))) Then Cnt = Cnt + 1
    T = vbNullString
    S = FE(True)
  Next I
  If ((Cnt = 300000) And (Err.Number = 5)) Then Main = 1
End Function
