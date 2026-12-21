' Linux's version (Linux has no kernel32's CloseHandle): libc's isatty(-1) fails and gives 0, which As Boolean is
' False.
Declare Function IsATerminal Lib "libc.so.6" Alias "isatty" (ByVal Descriptor As Long) As Boolean
Function Main() As Long
  If Not IsATerminal(-1) Then Main = 1
End Function
