'A callback on a thread of its own (CreateThread, 1 MB of stack) dives until a call does not fit: error 28 comes back
'up to it, after most of the thread's stack was used, and not before. Its context's stack limits come from the start-up
'code's @ube.thread.stacklimits, which looks GetCurrentThreadStackLimits up when it is needed, so the program does not
'import it and loads on Windows Vista and 7 (the case reads the made program's imports).
Option Explicit

Private Declare Function CreateThread Lib "kernel32" (ByVal Security As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByVal ThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long

Private Top As LongPtr
Private Deepest As LongPtr
Private Depth As Long
Private Failed As Long

'Calls itself until a call does not fit; notes the deepest place on the stack it reached.
Private Sub Dive()
  Dim Here As Long
  Here = Depth
  Depth = (Depth + 1)
  If (Deepest = 0) Then Deepest = VarPtr(Here)
  If (VarPtr(Here) < Deepest) Then Deepest = VarPtr(Here)
  Dive
End Sub

'The thread's procedure: dives and keeps the error that ended the dive.
Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Dim Mark As Long
  Top = VarPtr(Mark)
  On Error Resume Next
  Dive
  Failed = Err.Number
  Worker = 0
End Function

Sub Main()
  Dim Thread As LongPtr
  Dim Used As LongPtr
  Console.Show
  'STACK_SIZE_PARAM_IS_A_RESERVATION (&H10000): 1 MB reserved.
  Thread = CreateThread(0, 1048576, AddressOf Worker, 0, &H10000, 0)
  Call WaitForSingleObject(Thread, 60000)
  Call CloseHandle(Thread)
  Used = (Top - Deepest)
  Console.WriteLine "error " & CStr(Failed)
  Console.WriteLine "deep " & CStr(Depth > 1000)
  Console.WriteLine "most of the stack " & CStr((Used > 524288) And (Used < 1048576))
End Sub
