Attribute VB_Name = "Threads"
'Linux's Threads of the thread-* cases (see Threads.bas): pthread_create for each thread, then pthread_join.
Option Explicit

Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByVal Attributes As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long

'Runs the procedure at Address on Count threads (at most 64) at once; True when all were started and ended.
Public Function RunThreads(ByVal Address As LongPtr, ByVal Count As Long) As Boolean
  Dim Ids(0 To 63) As LongPtr
  Dim Thread As LongPtr
  Dim Result As LongPtr
  Dim Index As Long

  For Index = 0 To (Count - 1)
    If (pthread_create(Thread, 0, Address, Index) <> 0) Then Exit Function
    Ids(Index) = Thread
  Next Index
  For Index = 0 To (Count - 1)
    Call pthread_join(Ids(Index), Result)
  Next Index
  RunThreads = True
End Function

'Adds Amount to the Long at Place, safe when threads add at once (lock xadd).
Public Sub AtomicAdd(ByVal Place As LongPtr, ByVal Amount As Long)
  Asm
    mov rcx, Place
    mov eax, Amount
    lock xadd dword ptr [rcx], eax
  End Asm
End Sub
