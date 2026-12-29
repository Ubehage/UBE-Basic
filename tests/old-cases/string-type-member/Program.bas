Type TS
  B As Byte
  S As String
  L As Long
End Type

Function Main() As Long
  Dim X As TS, Y As TS
  If X.S = "" And Len(X.S) = 0 Then Main = 1
  X.S = "abc"
  X.L = 7
  Y = X
  X.S = "changed"
  If Y.S = "abc" And Y.L = 7 And X.S = "changed" Then Main = Main + 2
  Mid$(Y.S, 1, 1) = "Z"
  If Y.S = "Zbc" And X.S = "changed" Then Main = Main + 4
  If Len(Y.S) = 3 And LenB(Y.S) = 6 And Left$(X.S, 2) = "ch" Then Main = Main + 8
  Y.S = Y.S & X.S
  If Y.S = "Zbcchanged" Then Main = Main + 16
End Function
