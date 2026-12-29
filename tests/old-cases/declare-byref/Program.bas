Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, lpExitCode As Long) As Long
Function Main() As Long
  Dim Code As Long
  If GetExitCodeProcess(-1, Code) <> 0 Then Main = Code
End Function
