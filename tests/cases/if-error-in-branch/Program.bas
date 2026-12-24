Function Main() As Long
  On Error Resume Next
  If 1 = 1 Then
    Main = 5
    Main = 9223372036854775807 * 2
  End If
End Function
