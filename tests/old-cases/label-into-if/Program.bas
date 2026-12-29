Function Main() As Long
  GoTo Inside
  If False Then
    Main = 1
Inside:
    Main = Main + 5
  End If
End Function
