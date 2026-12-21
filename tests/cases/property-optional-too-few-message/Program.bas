Private M As Long
Property Let P(I As Long, Optional J As Long = 1, ByVal NewV As Long)
  M = NewV
End Property
Sub Main()
  P = 5
End Sub
