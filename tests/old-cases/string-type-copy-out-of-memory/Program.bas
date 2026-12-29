Type TS
  S As String
  T As String
End Type

Function Main() As Long
  On Error Resume Next
  Dim X As TS, Y As TS
  X.S = String$(100000000, "x")
  X.T = "t"
  Y.T = "old"
  If Len(X.S) = 100000000 Then Main = 1
  Y = X
  If Err.Number = 7 Then Main = Main + 2
  If Len(Y.S) = 0 And Len(Y.T) = 0 Then Main = Main + 4
  If Len(X.S) = 100000000 And X.T = "t" Then Main = Main + 8
End Function
