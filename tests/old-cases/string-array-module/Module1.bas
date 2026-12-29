Public Names(1 To 3) As String

Sub Fill()
  Names(1) = "a"
  Names(2) = Names(1) & "b"
  Names(3) = Module2.Tag & Names(2)
End Sub

Function Main() As Long
  Module2.Tag = "tag"
  Fill
  If Names(3) = "tagab" Then Main = 1
  If Module2.Check() Then Main = Main + 2
End Function
