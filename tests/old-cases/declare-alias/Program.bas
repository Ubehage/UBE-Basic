Declare Function ExitCodeOf Lib "KERNEL32.DLL" Alias "GetExitCodeProcess" (ByVal hProcess As LongPtr, ByRef lpExitCode As Long) As Long
Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Function Main() As Long
  Dim Code As Long
  Call ExitCodeOf(GetCurrentProcess(), Code)
  Main = Code
End Function
