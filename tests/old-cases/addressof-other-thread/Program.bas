'AddressOf (T42): a procedure called by the system on a thread the program did not start runs on it, with a
'context of that thread's own (T42 part 2, T43), and gives its result. Windows: a thread of CreateThread; Linux's
'version: one of pthread_create.
Option Explicit

Private Declare Function CreateThread Lib "kernel32" (ByVal Security As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByVal ThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function GetExitCodeThread Lib "kernel32" (ByVal Handle As LongPtr, ByRef Code As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long

Private Runs As Long

Private Function Worker(ByVal Param As LongPtr) As Long
  Runs = Runs + 1
  Worker = 5
End Function

Function Main() As Long
  Dim Thread As LongPtr
  Dim Code As Long
  Console.Show
  Thread = CreateThread(0, 0, AddressOf Worker, 7, 0, 0)
  Console.WriteLine "made " & (Thread <> 0) & " " & WaitForSingleObject(Thread, 10000)
  Code = 99
  Call GetExitCodeThread(Thread, Code)
  Call CloseHandle(Thread)
  Console.WriteLine "ran " & Runs & " " & Code & " " & Worker(0) & " " & Runs
End Function
