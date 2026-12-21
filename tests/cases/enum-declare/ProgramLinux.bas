' Linux's version (Linux has no kernel32's GetTickCount): libc's getpid, never 0, with an Enum as its type.
Enum E
  A = 3
End Enum
Declare Function GetPid Lib "libc.so.6" Alias "getpid" () As E

Function Main() As Long
  If (GetPid() <> 0) Then Main = 1
End Function
