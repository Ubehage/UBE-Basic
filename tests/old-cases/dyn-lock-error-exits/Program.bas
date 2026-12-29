Dim M() As Long

Sub Two(X As Long, ByVal Y As Long)
  On Error Resume Next
  X = X + Y
End Sub

Sub Small(X As Long, ByVal Y As Integer)
  On Error Resume Next
End Sub

Function Handled() As Long
  Dim N As Long
  On Error GoTo Failed
  Two M(1), 1 \ N
  ReDim M(5)
  Handled = UBound(M)
  Exit Function
Failed:
  Resume Next
End Function

Function Main() As Long
  On Error Resume Next
  Dim N As Long
  Dim R As Long
  ReDim M(100)
  Two M(1), 1 \ N
  R = Err
  Err.Clear
  ReDim M(3)
  R = (R * 100) + Err + UBound(M)
  Small M(1), 100000
  R = (R * 100) + Err
  Err.Clear
  ReDim M(4)
  R = (R * 10) + Err
  R = (R * 100) + Handled()
  Main = R
End Function