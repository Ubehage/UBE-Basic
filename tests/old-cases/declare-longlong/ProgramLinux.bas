' Linux's version (Linux has no kernel32's QueryPerformanceFrequency): libc's time writes the seconds since 1970
' through a ByRef LongLong (a 64-bit time_t) and gives them back. The variable starts as -1, all 64 bits set, so
' it equals the result and lies between 1 and 2^40 only when all 64 bits were written.
Declare Function Seconds Lib "libc.so.6" Alias "time" (ByRef T As LongLong) As LongLong
Function Main() As Long
  Dim F As LongLong
  Dim R As LongLong
  F = -1
  R = Seconds(F)
  If (F = R) And (F > 0) And (F < 1099511627776) Then Main = 1
End Function
