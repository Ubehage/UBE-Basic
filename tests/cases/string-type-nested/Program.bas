Type TS
  B As Byte
  S As String
End Type

Type TN
  B As Byte
  Inner As TS
  Many(1) As TS
End Type

Function Main() As Long
  Dim N As TN, N2 As TN
  N.Inner.S = "inner"
  N.Many(1).S = "many"
  N2 = N
  N.Inner.S = "x"
  N.Many(1).S = "y"
  If N2.Inner.S = "inner" And N2.Many(1).S = "many" And N2.Many(0).S = "" Then Main = 1
  If N.Inner.S & N.Many(1).S = "xy" Then Main = Main + 2
  N2.Inner = N.Many(1)
  If N2.Inner.S = "y" Then Main = Main + 4
  If Len(N) = 8 + 16 + 32 Then Main = Main + 8
End Function
