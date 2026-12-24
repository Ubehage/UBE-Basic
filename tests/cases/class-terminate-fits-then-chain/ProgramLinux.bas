'A thread of 1 MB releases an object whose Class_Terminate has a frame of 720 KB, which fits its stack, then a chain of
'200 objects that each hold the next. The first ends at once, as in VB6, and the chain ends at its release (0.0.300 fix
'round 6: the first waited, as its frame and the library's 64 KB did not fit, and every object after it waited behind it).
'Linux's version: a thread of pthread_create with 1 MB of stack.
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
Public Ended As Long
Public WideEnded As Long

'The records' addresses go here, so that LLVM keeps their frames.
Public Sink As Long

Private Declare Function pthread_attr_init Lib "libc.so.6" (ByRef Attributes As LongLong) As Long
Private Declare Function pthread_attr_setstacksize Lib "libc.so.6" (ByRef Attributes As LongLong, ByVal Size As LongPtr) As Long
Private Declare Function pthread_attr_destroy Lib "libc.so.6" (ByRef Attributes As LongLong) As Long
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByRef Attributes As LongLong, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long

Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Dim B As Wide
  Dim H As Node
  Dim N As Node
  Dim I As Long
  Set B = New Wide
  Set B = Nothing
  Console.WriteLine "after wide release: wide ended " & CStr(WideEnded)
  Set H = New Node
  For I = 2 To 200
    Set N = New Node
    Set N.NextNode = H
    Set H = N
  Next
  Set N = Nothing
  Set H = Nothing
  Console.WriteLine "after chain release: nodes ended " & CStr(Ended)
  Set H = New Node
  Set H = Nothing
  Console.WriteLine "after one more release: nodes ended " & CStr(Ended)
  Worker = 0
End Function

Sub Main()
  Dim T As LongPtr
  Dim Code As LongPtr
  Dim Attributes(0 To 15) As LongLong
  Console.Show
  Console.WriteLine "init " & CStr(pthread_attr_init(Attributes(0)))
  Console.WriteLine "size " & CStr(pthread_attr_setstacksize(Attributes(0), 1048576))
  Console.WriteLine "create " & CStr(pthread_create(T, Attributes(0), AddressOf Worker, 1))
  Call pthread_join(T, Code)
  Call pthread_attr_destroy(Attributes(0))
  Console.WriteLine "main end: nodes ended " & CStr(Ended) & ", wide ended " & CStr(WideEnded)
End Sub
