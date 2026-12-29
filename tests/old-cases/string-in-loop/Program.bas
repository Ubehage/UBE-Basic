Function Main() As Long
  Dim I As Long
  For I = 1 To 3
    Dim S As String
    If I = 3 Then Main = Len(S)
    S = "abcd"
  Next I
  Main = Main + 0
End Function
