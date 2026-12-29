Const N = "n" & 5
Const T = "a" & True
Const F = "x" & (1 > 2)
Const Big = "" & -9223372036854775807
Const Less = ("a" < "b")
Const Same = ("ab" = "a" & "b")

Function Main() As Long
  If N = "n5" Then Main = Main + 1
  If T = "aTrue" Then Main = Main + 2
  If F = "xFalse" Then Main = Main + 4
  If Big = "-9223372036854775807" Then Main = Main + 8
  If Less = True Then Main = Main + 16
  If Same Then Main = Main + 32
End Function
