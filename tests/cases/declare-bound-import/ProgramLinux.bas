'Declares of procedures the program's start-up code imports itself from libc.so.6 are called through that import; others
'are found when first called (getpid). Each gives its result.
Option Explicit

Private Declare PtrSafe Function LibcCalloc Lib "libc.so.6" Alias "calloc" (ByVal Count As LongPtr, ByVal Bytes As LongPtr) As LongPtr
Private Declare PtrSafe Function LibcRealloc Lib "libc.so.6" Alias "realloc" (ByVal Block As LongPtr, ByVal Bytes As LongPtr) As LongPtr
Private Declare PtrSafe Sub LibcFree Lib "libc.so.6" Alias "free" (ByVal Block As LongPtr)
Private Declare PtrSafe Function usleep Lib "libc.so.6" (ByVal Microseconds As Long) As Long
Private Declare PtrSafe Function getpid Lib "libc.so.6" () As Long

Sub Main()
  Dim Block As LongPtr

  Console.Show
  Block = LibcCalloc(1, 100)
  Console.WriteLine "block " & CStr(Block <> 0) & " zero " & CStr(PeekLong(Block))
  PokeLong Block, 12345
  Block = LibcRealloc(Block, 200)
  Console.WriteLine "value " & CStr(PeekLong(Block))
  LibcFree Block
  Console.WriteLine "freed"
  Console.WriteLine "slept " & CStr(usleep(1000))
  Console.WriteLine "pid " & CStr(getpid() > 0)
End Sub
