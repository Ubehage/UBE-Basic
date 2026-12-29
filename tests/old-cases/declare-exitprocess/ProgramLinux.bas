' Linux's version (Linux has no kernel32's ExitProcess): the program ends itself through libc's exit 7.
Declare Sub ExitProcess Lib "libc.so.6" Alias "exit" (ByVal uExitCode As Long)
Function Main() As Long
  Main = 1
  ExitProcess 7
  Main = 2
End Function
