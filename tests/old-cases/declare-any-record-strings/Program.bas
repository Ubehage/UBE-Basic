Option Explicit
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Dest As Any, Src As Any, ByVal Length As Long)
Private Declare Sub FillMemory Lib "kernel32" Alias "RtlFillMemory" (Dest As Any, ByVal Length As Long, ByVal Fill As Byte)
Private Declare Function lstrlenW Lib "kernel32" (ByVal P As Any) As Long
Private Declare Sub CopyLong Lib "kernel32" Alias "RtlMoveMemory" (Dest As Long, Src As Long, ByVal Length As Long)

Private Type TS
  S As String
End Type

Sub Main()
  Dim T As TS, U As TS
  CopyMemory T, U, 8
End Sub
