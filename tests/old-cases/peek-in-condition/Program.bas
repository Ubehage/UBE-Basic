Function Main() As Long
  On Error Resume Next
  If PeekLong(0) = 0 Then
    Main = 1
  Else
    Main = 2
  End If
  Main = Err * 10 + Main
End Function
