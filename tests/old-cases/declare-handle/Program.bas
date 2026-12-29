Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Declare Function GetCurrentProcessL Lib "kernel32" Alias "GetCurrentProcess" () As Long
Function Main() As Long
  If GetCurrentProcess() = -1 Then Main = Main + 1
  If GetCurrentProcessL() = -1 Then Main = Main + 2
End Function
