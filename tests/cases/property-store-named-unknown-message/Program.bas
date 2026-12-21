Private M As Long
Property Let P(Optional I As Long = 1, ByVal NewV As Long)
  M = NewV
End Property
Sub Main()
  P(I:=1, J:=2) = 3
End Sub
