Private G As String
Private M(1 To 3) As String

Function Change() As String
  G = "yyyyyyyyyyyyyyyyyyyyyyyyyyyyyy"
  Change = "c"
End Function

Function ChangeM() As String
  M(2) = "zzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzz"
  ChangeM = "c"
End Function

Sub Replace(S As String)
  S = "rrrrrrrrrrrrrrrrrrrrrrrrrrrrrrrrrrrrrrr"
End Sub

Function Grow(S As String) As Long
  S = S & "+"
  Grow = 1
End Function

Function Main() As Long
  Dim X As String
  Dim L As String
  G = "abcdefghijklmnopqrstuvwxyz"
  X = G & Change()
  If X = "abcdefghijklmnopqrstuvwxyzc" Then Main = 1
  M(2) = "ab"
  X = M(2) & ChangeM()
  If X = "abc" Then Main = Main + 2
  G = "g"
  If G = Change() Then Main = 99
  If Len(G) = 30 Then Main = Main + 4
  L = "local"
  X = L & Grow(L) & L
  If X = "local1local+" Then Main = Main + 8
  M(1) = "m1"
  X = Mid$(M(1), Grow(M(1)))
  If X = "m1" And M(1) = "m1+" Then Main = Main + 16
  G = "abc"
  Mid$(G, Grow(G) + 1, 1) = "Q"
  If G = "aQc+" Then Main = Main + 32
  M(2) = "xyz"
  Mid$(M(2), Len(ChangeM())) = "W"
  If M(2) = "Wzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzz" Then Main = Main + 64
End Function
