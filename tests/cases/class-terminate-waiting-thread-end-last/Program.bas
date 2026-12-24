'A thread lets the last reference to an object go in a handler of error 28, with the stack nearly used up, and makes no
'release after that: the object waits for room and ends as the thread ends, after the thread's last statement (Phase 2).
'With "fail" as the argument its Class_Terminate raises an error there, which ends the program before Main goes on.
'Windows: a thread of CreateThread.
Option Explicit

Private Declare Function CreateThread Lib "kernel32" (ByVal Security As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByVal ThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long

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
  Console.Show
  FailIt = (Command$ = "fail")
  T = CreateThread(0, 0, AddressOf Worker, 1, 0, 0)
  Call WaitForSingleObject(T, 60000)
  Call CloseHandle(T)
  Console.WriteLine "main end phase " & CStr(Phase)
End Sub
