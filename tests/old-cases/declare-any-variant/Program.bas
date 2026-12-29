Option Explicit
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Dest As Any, Src As Any, ByVal Length As Long)
Private Declare Sub FillMemory Lib "kernel32" Alias "RtlFillMemory" (Dest As Any, ByVal Length As Long, ByVal Fill As Byte)
Private Declare Function lstrlenW Lib "kernel32" (ByVal P As Any) As Long
Private Declare Sub CopyLong Lib "kernel32" Alias "RtlMoveMemory" (Dest As Long, Src As Long, ByVal Length As Long)

Sub Plain(X As Long)
  X = X + 1
End Sub

Sub Main()
  Dim V As Variant
  Console.Show
  Console.WriteLine CStr(lstrlenW(V))
End Sub
