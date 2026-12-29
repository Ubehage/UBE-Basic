Dim M As Long, N As Long
Function Main() As Long
  If VarPtr(M) <> 0 Then Main = 1
  If VarPtr(M) <> VarPtr(N) Then Main = Main + 2
End Function
