'Declares of procedures the program's start-up code imports itself from kernel32 (all here but SetLastError; the
'library is written in any case, with and without .dll) are called through that import; others are found when first
'called. Each gives its result, and Err.LastDllError is the last error after each call.
Option Explicit

Private Declare PtrSafe Function GetProcessHeap Lib "kernel32" () As LongPtr
Private Declare PtrSafe Function HeapAlloc Lib "KERNEL32.DLL" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Bytes As LongPtr) As LongPtr
Private Declare PtrSafe Function HeapSize Lib "Kernel32.dll" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Block As LongPtr) As LongPtr
Private Declare PtrSafe Function HeapFree Lib "kernel32" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Block As LongPtr) As Long
Private Declare PtrSafe Function GetLastErrorNumber Lib "kernel32" Alias "GetLastError" () As Long
Private Declare PtrSafe Sub SetLastError Lib "kernel32" (ByVal Number As Long)
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)

Sub Main()
  Dim Heap As LongPtr
  Dim Block As LongPtr

  Console.Show
  Heap = GetProcessHeap()
  Block = HeapAlloc(Heap, 8, 100)
  Console.WriteLine "block " & CStr(Block <> 0) & " size " & CStr(HeapSize(Heap, 0, Block))
  PokeLong Block, 12345
  Console.WriteLine "value " & CStr(PeekLong(Block))
  Console.WriteLine "freed " & CStr(HeapFree(Heap, 0, Block) <> 0)
  SetLastError 1234
  Console.WriteLine "last error " & CStr(Err.LastDllError)
  Console.WriteLine "GetLastError " & CStr(GetLastErrorNumber()) & " " & CStr(Err.LastDllError)
  Sleep 1
  Console.WriteLine "slept"
End Sub
