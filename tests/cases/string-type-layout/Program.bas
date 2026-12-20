Type TS
  B As Byte
  S As String
  L As Long
End Type

Type TA
  I As Integer
  N(2) As String
End Type

Function Main() As Long
  Dim X As TS
  Dim A As TA
  If Len(X) = 24 And LenB(X) = 24 Then Main = 1
  If Len(A) = 32 And LenB(A) = 32 Then Main = Main + 2
  If VarPtr(X.S) - VarPtr(X.B) = 8 And VarPtr(X.L) - VarPtr(X.S) = 8 Then Main = Main + 4
  If VarPtr(A.N(1)) - VarPtr(A.N(0)) = 8 And VarPtr(A.N(0)) - VarPtr(A.I) = 8 Then Main = Main + 8
End Function
