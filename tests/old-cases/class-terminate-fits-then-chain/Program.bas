'A thread of 1 MB releases an object whose Class_Terminate has a frame of 720 KB, which fits its stack, then a chain of
'200 objects that each hold the next. The first ends at once, as in VB6, and the chain ends at its release (0.0.300 fix
'round 6: the first waited, as its frame and the library's 64 KB did not fit, and every object after it waited behind it).
'Windows: a thread of CreateThread with 1 MB of stack.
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

Private Declare Function CreateThread Lib "kernel32" (ByVal Security As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByVal ThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long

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
  Console.Show
  T = CreateThread(0, 1048576, AddressOf Worker, 1, &H10000, 0)
  Call WaitForSingleObject(T, 60000)
  Call CloseHandle(T)
  Console.WriteLine "main end: nodes ended " & CStr(Ended) & ", wide ended " & CStr(WideEnded)
End Sub
