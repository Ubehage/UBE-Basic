'A thread of 1 MB and 4 KB releases an object whose Class_Terminate has a frame of about 765 KB: with the 4 KB kept
'for the routines that run it, that is more than the thread's stack above the limit, but the frame alone is less. So
'the object cannot end at once and waits, and the end of its thread runs it, where the frame alone is checked (0.0.300
'fix round 8). Linux's version: a thread of pthread_create. Its stack is 4 KB larger than on Windows because the C
'library's end of a thread, where the waiting object runs, lies more than 4 KB deeper than the release (measured
'with probe never4, 2026-12-24: at 1 MB the object cannot run there at all). So on Linux no false "never" was
'possible: every object the old test declared "never" also failed at the end of its thread.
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

Private Declare Function pthread_attr_init Lib "libc.so.6" (ByRef Attributes As LongLong) As Long
Private Declare Function pthread_attr_setstacksize Lib "libc.so.6" (ByRef Attributes As LongLong, ByVal Size As LongPtr) As Long
Private Declare Function pthread_attr_destroy Lib "libc.so.6" (ByRef Attributes As LongLong) As Long
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByRef Attributes As LongLong, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long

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
  Dim Code As LongPtr
  Dim Attributes(0 To 15) As LongLong
  Console.Show
  Console.WriteLine "init " & CStr(pthread_attr_init(Attributes(0)))
  Console.WriteLine "size " & CStr(pthread_attr_setstacksize(Attributes(0), 1052672))
  Console.WriteLine "create " & CStr(pthread_create(T, Attributes(0), AddressOf Worker, 1))
  Call pthread_join(T, Code)
  Call pthread_attr_destroy(Attributes(0))
  Console.WriteLine "ended at the thread's end: " & CStr(Ended)
End Sub
