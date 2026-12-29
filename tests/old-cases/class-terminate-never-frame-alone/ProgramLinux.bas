'A thread of 1 MB and 4 KB releases an object whose Class_Terminate has a frame of about 765 KB: with the 4 KB kept
'for the routines that run it, that is more than the thread's stack above the limit, but the frame alone is less. So
'the release tries it at once with the exact check of the routine that runs it, and it ends there (0.0.301; 0.0.300
'let it wait for its thread's end). Linux's version: a thread of pthread_create, 4 KB larger than on Windows, as a
'Linux thread of 1 MB gives less stack above the limit: there the frame fits neither at the release nor at the
'thread's end, and error 28 ends the program, with 0.0.300 and 0.0.301 alike (measured 2026-12-24 by adding records
'to the frame: at 1 MB and 4 KB it runs at the release up to about 1.3 KB more, at the thread's end up to about 1.5 KB
'more).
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
  Dim Code As LongPtr
  Dim Attributes(0 To 15) As LongLong
  Console.Show
  Console.WriteLine "init " & CStr(pthread_attr_init(Attributes(0)))
  Console.WriteLine "size " & CStr(pthread_attr_setstacksize(Attributes(0), 1052672))
  Console.WriteLine "create " & CStr(pthread_create(T, Attributes(0), AddressOf Worker, 1))
  Call pthread_join(T, Code)
  Call pthread_attr_destroy(Attributes(0))
  Console.WriteLine "Class_Terminate ran, counted after the thread: " & CStr(Ended)
End Sub
