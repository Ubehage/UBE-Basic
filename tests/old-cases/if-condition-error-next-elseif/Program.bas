Function Main() As Long
  On Error Resume Next
  If 9223372036854775807 * 9223372036854775807 * 9223372036854775807 > 0 Then
    Main = 1
  ElseIf 1 = 1 Then
    Main = 3
  End If
End Function
