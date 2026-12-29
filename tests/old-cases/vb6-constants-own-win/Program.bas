Private Const vbNewLine As String = "own"

Function Main() As Long
  Dim vbObjectError As Long
  vbObjectError = 7
  Main = (Len(vbNewLine) * 10) + vbObjectError
End Function
