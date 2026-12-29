Function Main() As Long
  On Error Resume Next
  Dim B() As Byte
  Dim I() As Integer
  Dim T() As Boolean
  Dim Q() As LongLong
  Dim P() As LongPtr
  ReDim B(2), I(2), T(2), Q(2), P(2)
  B(1) = 255
  I(1) = -32768
  T(1) = True
  Q(1) = 9223372036854775807
  P(1) = 12
  If B(1) = 255 And I(1) = -32768 And T(1) And Q(1) = 9223372036854775807 And P(1) = 12 Then Main = 1
  B(2) = 7
  B(2) = B(1) + 1
  If Err.Number = 6 And B(2) = 7 Then Main = Main + 1
End Function
