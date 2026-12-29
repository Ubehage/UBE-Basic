Attribute VB_Name = "Platform"
'What UBE's library needs from Windows, behind names every system's library has (std-lib\win-lib for
'Windows; Linux and macOS get their own module of this name): memory from the process heap, and copying and
'comparing memory through the system, not with Peek and Poke, so a program that uses neither does not get
'their fault handling. Only Windows' library lists this module (UBEWin.vbp).
Option Explicit

Private Declare Function GetProcessHeap Lib "kernel32" () As LongPtr
Private Declare Function HeapAlloc Lib "kernel32" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Bytes As LongPtr) As LongPtr
Private Declare Function HeapFree Lib "kernel32" (ByVal Heap As LongPtr, ByVal Flags As Long, ByVal Address As LongPtr) As Long
Private Declare Sub RtlMoveMemory Lib "kernel32" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare Function RtlCompareMemory Lib "ntdll" (ByVal First As LongPtr, ByVal Second As LongPtr, ByVal Length As LongPtr) As LongPtr

'The process heap, found at the first block asked for.
Private Heap As LongPtr

'Returns the address of a new block of Bytes bytes, or 0 when there is no memory for it.
Public Function PlatformAllocate(ByVal Bytes As LongPtr) As LongPtr
  If (Heap = 0) Then Heap = GetProcessHeap()
  PlatformAllocate = HeapAlloc(Heap, 0, Bytes)
End Function

'Gives back a block made by PlatformAllocate (0 is nothing to give back).
Public Sub PlatformFree(ByVal Address As LongPtr)
  If (Address <> 0) Then Call HeapFree(Heap, 0, Address)
End Sub

'Copies Length bytes from Source to Destination; the two may overlap.
Public Sub PlatformCopy(ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
  Call RtlMoveMemory(Destination, Source, Length)
End Sub

'Returns how many bytes at the start of First and Second (Length bytes each) are the same.
Public Function PlatformCompare(ByVal First As LongPtr, ByVal Second As LongPtr, ByVal Length As LongPtr) As LongPtr
  PlatformCompare = RtlCompareMemory(First, Second, Length)
End Function
