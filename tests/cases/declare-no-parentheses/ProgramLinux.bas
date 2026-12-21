' Linux's version (Linux has no kernel32's GetTickCount): a Declare without parentheses, libc's getpid; CDecl is
' accepted (x86-64 Linux has one way to call too).
Declare Function GetPid CDecl Lib "libc.so.6" Alias "getpid" As Long
Function Main() As Long
  If GetPid <> 0 Then Main = 1
End Function
