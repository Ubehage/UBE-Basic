Enum E
  A = 3
  B
  C
End Enum

Function Main() As Long
  Dim I As E
  For I = A To C
    Main = Main + I
  Next I
  Main = Main + 3
End Function
