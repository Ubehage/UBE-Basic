Const C As Long = 5

Sub Inc(Value As Long)
  Value = Value + 1
End Sub

Function Main() As Long
  Inc C
  Main = C
End Function
