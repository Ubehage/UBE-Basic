'Two threads, one after the other, each three times lets the last reference to an object go in a handler of error 28,
'with the stack nearly used up; the objects wait for room. Windows: threads of CreateThread.
Option Explicit

Private Declare Function CreateThread Lib "kernel32" (ByVal Security As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByVal ThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long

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
  Dim Param As LongPtr

  Console.Show
  For Param = 1 To 2
    T = CreateThread(0, 0, AddressOf Worker, Param, 0, 0)
    Call WaitForSingleObject(T, 60000)
    Call CloseHandle(T)
    Console.WriteLine "thread " & Param & " ended"
  Next Param
  Console.WriteLine "main end"
End Sub
