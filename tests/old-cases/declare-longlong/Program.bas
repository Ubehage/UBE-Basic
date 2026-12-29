Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef Frequency As LongLong) As Long
Function Main() As Long
  Dim F As LongLong
  If QueryPerformanceFrequency(F) <> 0 Then
    If F > 0 Then Main = 1
  End If
End Function
