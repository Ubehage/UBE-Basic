'On a thread of 1 MB an object whose Class_Terminate is small waits (released in a handler of error 28); later, with
'no release between, an object whose Class_Terminate does not fit where it is released waits too. That release lets
'the older one end, since it fits there (0.0.300 fix round 6: a release whose own object waited looked at none, and
'the small one ended only at the next release). Windows: a thread of CreateThread with 1 MB of stack.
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

'The records' addresses go here, so that LLVM keeps their frames.
Public Sink As Long

Private Declare Function CreateThread Lib "kernel32" (ByVal Security As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByVal ThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long

Dim O As Small
Dim Top As LongPtr

Sub R(ByVal N As Long)
  On Error GoTo H
  R N + 1
  Exit Sub
H:
  If Err.Number = 28 Then
    Console.WriteLine "28"
    Set O = Nothing
  End If
End Sub

'Goes 480 KB down the stack (measured with VarPtr from Top), which leaves too little of the thread's stack for Big's
'Class_Terminate, and releases a Big there.
Sub Deep()
  Dim Here As Long
  Dim B As Big
  If (Top - VarPtr(Here)) < 491520 Then
    Deep
  Else
    Set B = New Big
    Set B = Nothing
    Console.WriteLine "after big release"
  End If
End Sub

Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Dim Mark As Long
  Top = VarPtr(Mark)
  Set O = New Small
  R 1
  Deep
  Console.WriteLine "back in worker"
  Worker = 0
End Function

Sub Main()
  Dim T As LongPtr
  Console.Show
  'STACK_SIZE_PARAM_IS_A_RESERVATION (&H10000): 1 MB reserved.
  T = CreateThread(0, 1048576, AddressOf Worker, 1, &H10000, 0)
  Call WaitForSingleObject(T, 60000)
  Call CloseHandle(T)
  Console.WriteLine "main end"
End Sub
