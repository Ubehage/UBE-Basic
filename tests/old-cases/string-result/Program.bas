Private Seen As Long

Function Make(ByVal N As Long) As String
  If Len(Make) = 0 Then Seen = Seen + 1
  Make = String$(N, "z")
  Make = Make & "."
End Function

Function NoSet() As String
End Function

Function Main() As Long
  Dim T As String
  T = Make(3)
  If T = "zzz." Then Main = Main + 1
  If Make(2) = "zz." Then Main = Main + 2
  If Len(Make(4)) = 5 Then Main = Main + 4
  If NoSet() = "" And Len(NoSet) = 0 Then Main = Main + 8
  T = Make(1) & Make(0) & NoSet
  If T = "z.." Then Main = Main + 16
  If Mid$(Make(5), 2, 3) = "zzz" Then Main = Main + 32
  If Seen = 6 Then Main = Main + 64
End Function
