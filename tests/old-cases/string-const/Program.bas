Const A = "abc"
Const B As String = "x"
Const C = A & "d"
Const D = "a" + "b"
Const E = ""
Public Const P = "pub"

Sub Change(S As String)
  S = S & "!"
End Sub

Function Main() As Long
  Const L = "local"
  Dim S As String
  If A = "abc" And B = "x" And C = "abcd" And D = "ab" Then Main = Main + 1
  If E = "" And Len(E) = 0 And P = "pub" Then Main = Main + 2
  If Len(A) = 3 And LenB(A) = 6 Then Main = Main + 4
  S = C
  If S = "abcd" Then Main = Main + 8
  Change A
  Change S
  If A = "abc" And S = "abcd!" Then Main = Main + 16
  If Mid$(C, 2, 2) = "bc" And (A & B & L) = "abcxlocal" Then Main = Main + 32
  S = E
  If Len(S) = 0 Then Main = Main + 64
  If A < C And Not (C < A) Then Main = Main + 128
  If Left$(L, 2) & Right$(P, 1) = "lob" Then Main = Main + 256
End Function
