Attribute VB_Name = "Threads"
'Runs a procedure on several threads at once (the thread-* cases, T43): CreateThread for each, given its number (0
'to Count - 1), then waits until all have ended (WaitForMultipleObjects, at most 60 seconds). Linux's version is
'ThreadsLinux.bas.
Option Explicit

Private Declare Function CreateThread Lib "kernel32" (ByVal Attributes As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByRef Id As Long) As LongPtr
Private Declare Function WaitForMultipleObjects Lib "kernel32" (ByVal Count As Long, ByVal Handles As LongPtr, ByVal WaitAll As Long, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long

'Runs the procedure at Address on Count threads (at most 64) at once; True when all were started and ended.
Public Function RunThreads(ByVal Address As LongPtr, ByVal Count As Long) As Boolean
  Dim Handles(0 To 63) As LongPtr
  Dim Index As Long
  Dim Id As Long

  For Index = 0 To (Count - 1)
    Handles(Index) = CreateThread(0, 0, Address, Index, 0, Id)
    If (Handles(Index) = 0) Then Exit Function
  Next Index
  RunThreads = (WaitForMultipleObjects(Count, VarPtr(Handles(0)), 1, 60000) = 0)
  For Index = 0 To (Count - 1)
    Call CloseHandle(Handles(Index))
  Next Index
End Function

'Adds Amount to the Long at Place, safe when threads add at once (lock xadd).
Public Sub AtomicAdd(ByVal Place As LongPtr, ByVal Amount As Long)
  Asm
    mov rcx, Place
    mov eax, Amount
    lock xadd dword ptr [rcx], eax
  End Asm
End Sub
