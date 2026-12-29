'Declares every function of kernel32 that a Declare is bound to (modTargetWindows KERNEL32_FLOOR: those that every
'Windows a made program loads on has), each called once: each gives its result, and ExitProcess ends the program with
'exit code 7 (the case reads the made program's imports: each of them, nothing found at its first call but
'RemoveVectoredExceptionHandler).
Option Explicit

Private Declare PtrSafe Sub ExitProcess Lib "kernel32" (ByVal Code As Long)
Private Declare PtrSafe Function GetLocaleInfoW Lib "kernel32" (ByVal Locale As Long, ByVal Kind As Long, ByVal Data As LongPtr, ByVal Count As Long) As Long
Private Declare PtrSafe Function LoadLibraryW Lib "kernel32" (ByVal Name As LongPtr) As LongPtr
Private Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal Module As LongPtr, ByVal Name As LongPtr) As LongPtr
Private Declare PtrSafe Function GetLastError Lib "kernel32" () As Long
Private Declare PtrSafe Function GetProcessHeap Lib "kernel32" () As LongPtr
Private Declare PtrSafe Function HeapAlloc Lib "kernel32" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Bytes As LongPtr) As LongPtr
Private Declare PtrSafe Function HeapFree Lib "kernel32" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Block As LongPtr) As Long
Private Declare PtrSafe Function HeapReAlloc Lib "kernel32" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Block As LongPtr, ByVal Bytes As LongPtr) As LongPtr
Private Declare PtrSafe Function HeapSize Lib "kernel32" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Block As LongPtr) As LongPtr
Private Declare PtrSafe Function FlsAlloc Lib "kernel32" (ByVal Callback As LongPtr) As Long
Private Declare PtrSafe Function FlsGetValue Lib "kernel32" (ByVal Index As Long) As LongPtr
Private Declare PtrSafe Function FlsSetValue Lib "kernel32" (ByVal Index As Long, ByVal Value As LongPtr) As Long
Private Declare PtrSafe Function FlsFree Lib "kernel32" (ByVal Index As Long) As Long
Private Declare PtrSafe Function SwitchToThread Lib "kernel32" () As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)
Private Declare PtrSafe Function AddVectoredExceptionHandler Lib "kernel32" (ByVal First As Long, ByVal Handler As LongPtr) As LongPtr
Private Declare PtrSafe Function RemoveVectoredExceptionHandler Lib "kernel32" (ByVal Handle As LongPtr) As Long

Sub Main()
  Dim Text(0 To 79) As Integer
  Dim Ascii(0 To 15) As Byte
  Dim Module As LongPtr
  Dim Heap As LongPtr
  Dim Block As LongPtr
  Dim Index As Long
  Dim Handle As LongPtr
  Dim Value As Long

  Console.Show
  Console.WriteLine "locale " & CStr(GetLocaleInfoW(1024, 56, VarPtr(Text(0)), 80) > 0)
  Module = LoadLibraryW(StrPtr("kernel32.dll"))
  Console.WriteLine "library " & CStr(Module <> 0)
  'GetTickCount, in ASCII.
  Ascii(0) = 71: Ascii(1) = 101: Ascii(2) = 116: Ascii(3) = 84: Ascii(4) = 105: Ascii(5) = 99: Ascii(6) = 107
  Ascii(7) = 67: Ascii(8) = 111: Ascii(9) = 117: Ascii(10) = 110: Ascii(11) = 116
  Console.WriteLine "found " & CStr(GetProcAddress(Module, VarPtr(Ascii(0))) <> 0)
  Ascii(0) = 0
  Console.WriteLine "not found " & CStr(GetProcAddress(Module, VarPtr(Ascii(0))) = 0) & " " & CStr(GetLastError() <> 0)
  Heap = GetProcessHeap()
  Block = HeapAlloc(Heap, 8, 100)
  Block = HeapReAlloc(Heap, 8, Block, 200)
  Console.WriteLine "block " & CStr(Block <> 0) & " size " & CStr(HeapSize(Heap, 0, Block))
  Console.WriteLine "freed " & CStr(HeapFree(Heap, 0, Block) <> 0)
  Index = FlsAlloc(0)
  Value = FlsSetValue(Index, 5)
  Console.WriteLine "fiber slot " & CStr(Value <> 0) & " " & CStr(FlsGetValue(Index)) & " " & CStr(FlsFree(Index) <> 0)
  Value = SwitchToThread()
  Sleep 1
  Console.WriteLine "waited"
  'A handler that is never called: no fault comes between these two calls.
  Handle = AddVectoredExceptionHandler(0, VarPtr(Text(0)))
  Console.WriteLine "handler " & CStr(Handle <> 0) & " " & CStr(RemoveVectoredExceptionHandler(Handle) <> 0)
  ExitProcess 7
  Console.WriteLine "not here"
End Sub
