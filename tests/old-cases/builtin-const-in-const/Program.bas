Private Const J As String = "a" & vbCrLf & "b"
Function Main() As Long
  Const N As Long = vbTextCompare + 1
  Main = Len(J) * 10 + N
End Function
