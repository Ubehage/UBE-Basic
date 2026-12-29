'Eight threads fail at the same moment with an error none of them handles: the first to end the program writes its
'message, the others wait until the program has ended, so the message comes once and whole, and the exit code is 1
'(0.0.300). Windows: threads of CreateThread; Linux: of pthread_create (one source, #If).
Option Explicit

#If Win64 Then
Private Declare Function CreateThread Lib "kernel32" (ByVal Security As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByVal ThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Sub Pause Lib "kernel32" Alias "Sleep" (ByVal Milliseconds As Long)
#Else
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByVal Attributes As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long
Private Declare Function usleep Lib "libc.so.6" (ByVal Microseconds As Long) As Long
#End If

Private Go As Long
Private Ready As Long

'Waits a moment (the system's sleep, so Go is read again each round).
Private Sub Rest()
#If Win64 Then
  Pause 0
#Else
  Call usleep(0)
#End If
End Sub

'Waits for Go, then fails with error 1234, which no handler takes: the error leaves the thread's procedure.
Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Ready = Ready + 1
  Do While (Go = 0)
    Rest
  Loop
  Err.Raise 1234, , "A thread failed"
  Worker = 5
End Function

Function Main() As Long
  Dim Threads(1 To 8) As LongPtr
  Dim Index As Long
  Dim Result As LongPtr
  For Index = 1 To 8
#If Win64 Then
    Threads(Index) = CreateThread(0, 0, AddressOf Worker, Index, 0, 0)
#Else
    Call pthread_create(Threads(Index), 0, AddressOf Worker, Index)
#End If
  Next Index
  For Index = 1 To 2000
    Rest
  Next Index
  Go = 1
  For Index = 1 To 8
#If Win64 Then
    Call WaitForSingleObject(Threads(Index), 10000)
#Else
    Call pthread_join(Threads(Index), Result)
#End If
  Next Index
  Main = 7
End Function
