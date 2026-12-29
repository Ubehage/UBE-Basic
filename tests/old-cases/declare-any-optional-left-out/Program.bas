Option Explicit
Private Declare Sub ZeroMemory Lib "kernel32" Alias "RtlZeroMemory" (Optional Dest As Any, Optional ByVal Length As LongPtr)

Sub Main()
  ZeroMemory , 4
End Sub
