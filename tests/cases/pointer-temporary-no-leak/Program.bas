Option Explicit

'The number of UTF-16 units at P up to a 0.
Function Units(ByVal P As LongPtr) As Long
  Do While (PeekInteger(P + (Units * 2)) <> 0)
    Units = Units + 1
  Loop
End Function

'The Long at P; raises error 5 when Fail is True.
Function Peek4(ByVal P As LongPtr, ByVal Fail As Boolean) As Long
  Peek4 = PeekLong(P)
  If Fail Then Err.Raise 5
End Function

'VarPtr and StrPtr of values as call arguments, 300000 times: each copy is freed after its call, also when the call
'raises an error. Exit 1 when every round matched and the last error is 5.
Function Main() As Long
  Dim I As Long, S As String, V As Variant, Cnt As Long, R As Long
  On Error Resume Next
  S = String$(20, "a")
  For I = 1 To 300000
    V = S
    R = Units(StrPtr(S & "xyz")) + Units(StrPtr(I)) + Units(StrPtr(S & "")) + Peek4(VarPtr(I + 1), False) + Peek4(VarPtr(V & "q"), False) * 0
    If (R = (23 + Len(CStr(I)) + 20 + I + 1)) Then Cnt = Cnt + 1
    R = Units(StrPtr(S & "boom")) + Peek4(VarPtr(V & "q"), True)
  Next I
  If ((Cnt = 300000) And (Err.Number = 5)) Then Main = 1
End Function
