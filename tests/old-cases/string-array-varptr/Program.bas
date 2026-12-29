Function Main() As Long
  Dim A(2) As String
  A(1) = "x"
  If VarPtr(A(1)) - VarPtr(A(0)) = 8 Then Main = 1
  If PeekLongLong(VarPtr(A(0))) = 0 And PeekLongLong(VarPtr(A(1))) <> 0 Then Main = Main + 2
  If PeekInteger(PeekLongLong(VarPtr(A(1)))) = AscW("x") Then Main = Main + 4
End Function
