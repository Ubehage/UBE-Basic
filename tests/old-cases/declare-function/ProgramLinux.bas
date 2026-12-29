' Linux's version (Linux has no kernel32's GetTickCount): a Declare Function without parameters, libc's getpid,
' which is never 0.
Private Declare Function GetPid Lib "libc.so.6" Alias "getpid" () As Long
Function Main() As Long
  Dim T As Long
  T = GetPid()
  If T <> 0 Then Main = 1
End Function
