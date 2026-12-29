Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)
Function Main() As Long
  Main = 1
  ExitProcess 7
  Main = 2
End Function
