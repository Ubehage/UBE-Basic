Private Type One
  V As Long
End Type
Private Type Two
  V As Long
End Type

Sub Main()
  Dim A() As One
  Dim B() As Two
  B = A
End Sub
