'A thread of 1 MB releases an object whose Class_Terminate has a frame of about 765 KB: with the 4 KB kept for the
'routines that run it, that is more than the thread's whole stack above the limit, but the frame alone is less. So the
'object cannot end at once and waits, and the end of its thread runs it, where the frame alone is checked. It must not
'end the program with error 28 at the release (0.0.300 fix round 8: the test for "can never end" used the frame and
'the 4 KB, and error 28 ended the program although the thread's end would have run the object; the frame alone is the
'only certain test). Windows: a thread of CreateThread with 1 MB of stack.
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

'Releases one Wide; it waits, as it does not fit with the 4 KB.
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
  Console.WriteLine "ended at the thread's end: " & CStr(Ended)
End Sub
