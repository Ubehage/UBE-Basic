'Two threads, one after the other, each three times lets the last reference to an object go in a handler of error 28,
'with the stack nearly used up; the objects wait for room. Linux's version: threads of pthread_create.
Option Explicit

Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByVal Attributes As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long

Sub R(ByVal N As Long, B As Big)
  On Error GoTo H
  R N + 1, B
  Exit Sub
H:
  If Err.Number = 28 Then Set B = Nothing
End Sub

Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Dim B As Big
  Dim I As Long
  For I = 1 To 3
    Set B = New Big
    B.Tag = "t" & CStr(Param) & "." & CStr(I)
    Set B.Kid = New Small
    B.Kid.Tag = "k" & CStr(Param) & "." & CStr(I)
    R 1, B
  Next I
  Worker = 0
End Function

Sub Main()
  Dim T As LongPtr
  Dim Code As LongPtr
  Dim Param As LongPtr

  Console.Show
  For Param = 1 To 2
    Call pthread_create(T, 0, AddressOf Worker, Param)
    Call pthread_join(T, Code)
    Console.WriteLine "thread " & Param & " ended"
  Next Param
  Console.WriteLine "main end"
End Sub
