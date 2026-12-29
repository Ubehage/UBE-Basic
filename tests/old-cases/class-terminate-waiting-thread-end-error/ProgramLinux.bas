'A thread lets the last reference to an object go in a handler of error 28, with the stack nearly used up, and makes no
'release after that: the object waits for room and ends as the thread ends, after the thread's last statement (Phase 2).
'With "fail" as the argument its Class_Terminate raises an error there, which ends the program before Main goes on.
'Linux's version: a thread of pthread_create.
Option Explicit

Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByVal Attributes As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long

Public Phase As Long
Public FailIt As Boolean

Sub R(ByVal N As Long, B As Big)
  On Error GoTo H
  R N + 1, B
  Exit Sub
H:
  If Err.Number = 28 Then Set B = Nothing
End Sub

Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Dim B As Big
  Set B = New Big
  B.Tag = "one"
  B.Fail = FailIt
  Phase = 1
  R 1, B
  Phase = 2
  Worker = 0
End Function

Sub Main()
  Dim T As LongPtr
  Dim Code As LongPtr
  Console.Show
  FailIt = (Command$ = "fail")
  Call pthread_create(T, 0, AddressOf Worker, 1)
  Call pthread_join(T, Code)
  Console.WriteLine "main end phase " & CStr(Phase)
End Sub
