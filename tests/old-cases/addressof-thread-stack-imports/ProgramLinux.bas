'Linux's version: a callback on a thread of its own (pthread_create, 1 MB of stack) dives until a call does not fit:
'error 28 comes back up to it, after most of the thread's stack was used, and not before (the case reads the made
'program's imports).
Option Explicit

'pthread_attr_t: 56 bytes on x86-64.
Private Type ThreadAttributes
  Words(7) As LongLong
End Type

Private Declare Function pthread_attr_init Lib "libc.so.6" (ByRef Attributes As ThreadAttributes) As Long
Private Declare Function pthread_attr_setstacksize Lib "libc.so.6" (ByRef Attributes As ThreadAttributes, ByVal Size As LongPtr) As Long
Private Declare Function pthread_attr_destroy Lib "libc.so.6" (ByRef Attributes As ThreadAttributes) As Long
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByRef Attributes As ThreadAttributes, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long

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
  Dim Result As LongPtr
  Dim Attributes As ThreadAttributes
  Dim Used As LongPtr
  Console.Show
  Call pthread_attr_init(Attributes)
  Call pthread_attr_setstacksize(Attributes, 1048576)
  If (pthread_create(Thread, Attributes, AddressOf Worker, 0) = 0) Then Call pthread_join(Thread, Result)
  Call pthread_attr_destroy(Attributes)
  Used = (Top - Deepest)
  Console.WriteLine "error " & CStr(Failed)
  Console.WriteLine "deep " & CStr(Depth > 1000)
  Console.WriteLine "most of the stack " & CStr((Used > 524288) And (Used < 1048576))
End Sub
