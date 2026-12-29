' Linux's version (Linux has no kernel32, and no UTF-16 lstrlenW): libc's time stands in for GetTickCount64, and
' libc's labs, with a parameter named Left, for lstrlenW: labs(-4) is 4, then Left$ is still the function.
Declare Function Seconds Lib "libc.so.6" Alias "time" (ByVal Place As LongPtr) As LongLong
Declare Function AbsOf Lib "libc.so.6" Alias "labs" (ByVal Left As LongLong) As LongLong
Function Main() As Long
  If (Seconds(0) > 0) Then Main = AbsOf(-4) + Len(Left$("xy", 1))
End Function
