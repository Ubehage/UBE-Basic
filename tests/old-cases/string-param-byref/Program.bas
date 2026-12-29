Sub ChangeByRef(ByRef A As String)
  A = A & "!"
End Sub

Sub ChangeDefault(A As String)
  A = A & "?"
End Sub

Function Main() As Long
  Dim S As String
  S = "s"
  ChangeByRef S
  If S = "s!" Then Main = Main + 1
  S = "s"
  ChangeDefault S
  If S = "s?" Then Main = Main + 2
  S = "s"
  ChangeByRef (S)
  If S = "s" Then Main = Main + 4
  ChangeByRef S & ""
  If S = "s" Then Main = Main + 8
  ChangeByRef "q"
  Call ChangeByRef(S)
  If S = "s!" Then Main = Main + 16
End Function
