Function All(ByVal B As Byte, ByVal I As Integer, ByVal L As Long, ByVal Q As LongLong, ByVal T As Boolean) As Long
  If B = 255 And I = -32768 And L = 2147483647 And Q = -9223372036854775807 - 1 And T Then All = 1
End Function
Function Main() As Long
  Main = All(255, -32768, 2147483647, -9223372036854775807 - 1, True)
End Function
