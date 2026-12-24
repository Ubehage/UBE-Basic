'A thread of 1 MB releases an object whose Class_Terminate has a frame of about 765 KB: with the 4 KB kept for the
'routines that run it, that is more than the thread's whole stack above the limit, but the frame alone is less. So the
'release tries it at once with the exact check of the routine that runs it, and it ends there, as VB6 runs a
'Class_Terminate (0.0.301; 0.0.300 let it wait for its thread's end). It must not end the program with error 28 (0.0.300
'fix round 8: the test for "can never end" used the frame and the 4 KB). Windows: a thread of CreateThread with 1 MB.
Option Explicit

Public Type TB
  A As LongLong
  B As LongLong
End Type
Public Type TC
  P As TB
  Q As TB
  R As TB
  S As TB
End Type
Public Type TD
  P As TC
  Q As TC
  R As TC
  S As TC
End Type
Public Type TE
  P As TD
  Q As TD
  R As TD
  S As TD
End Type
Public Type TF
  P As TE
  Q As TE
  R As TE
  S As TE
End Type
Public Type TG
  P As TF
  Q As TF
  R As TF
  S As TF
End Type

Private Declare Function CreateThread Lib "kernel32" (ByVal Security As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByVal ThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long

'Counted by Wide's Class_Terminate.
Public Ended As Long
'The records' addresses go here, so that LLVM keeps their frames.
Public Sink As Long

'Releases one Wide; it ends at its release, as its frame alone fits there.
Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Dim O As Wide
  Set O = New Wide
  Set O = Nothing
  Console.WriteLine "waited at the release: " & IIf(Ended = 0, "yes", "no")
  Worker = 0
End Function

Sub Main()
  Dim T As LongPtr
  Console.Show
  'STACK_SIZE_PARAM_IS_A_RESERVATION (&H10000): 1 MB reserved.
  T = CreateThread(0, 1048576, AddressOf Worker, 1, &H10000, 0)
  Call WaitForSingleObject(T, 60000)
  Call CloseHandle(T)
  Console.WriteLine "Class_Terminate ran, counted after the thread: " & CStr(Ended)
End Sub
