Option Explicit
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Dest As Any, Src As Any, ByVal Length As LongPtr)
Private Type TS
  S As String
End Type

Sub Main()
  Dim T As TS, U As TS
  CopyMemory T, U, 8
End Sub
