Const S = "é😀"
Const T = S & S

Function Main() As Long
  If Len(S) = 3 And AscW(S) = 233 Then Main = Main + 1
  If Len(T) = 6 And Mid$(T, 4, 1) = "é" Then Main = Main + 2
End Function
