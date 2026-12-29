Function Pick(ByVal S As String) As String
  Select Case S
    Case "a", "c" To "e"
      Pick = "first"
    Case Is > "x"
      Pick = "second"
    Case "B" To "A"
      Pick = "reversed"
    Case ""
      Pick = "empty"
    Case Else
      Pick = "else"
  End Select
End Function

Function Main() As Long
  If Pick("a") = "first" Then Main = Main + 1
  If Pick("c") = "first" Then Main = Main + 2
  If Pick("cc") = "first" Then Main = Main + 4
  If Pick("e") = "first" Then Main = Main + 8
  If Pick("ea") = "else" Then Main = Main + 16
  If Pick("y") = "second" Then Main = Main + 32
  If Pick("x") = "else" Then Main = Main + 64
  If Pick("A") = "else" And Pick("B") = "else" Then Main = Main + 128
  If Pick("") = "empty" Then Main = Main + 256
  If Pick("b") = "else" Then Main = Main + 512
  If Pick("Z") = "else" Then Main = Main + 1024
End Function
