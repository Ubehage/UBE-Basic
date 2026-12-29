'AddressOf (T42), Linux's version: a thread of pthread_create (in the C library since glibc 2.34) calls the
'procedure, which runs with a context of that thread's own and gives its result.
Option Explicit

Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByVal Attributes As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long

Private Runs As Long

Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Runs = Runs + 1
  Worker = 5
End Function

Function Main() As Long
  Dim Thread As LongPtr
  Dim Code As LongPtr
  Console.Show
  Console.WriteLine "made " & (pthread_create(Thread, 0, AddressOf Worker, 7) = 0) & " " & 0
  Code = 99
  Call pthread_join(Thread, Code)
  Console.WriteLine "ran " & Runs & " " & Code & " " & Worker(0) & " " & Runs
End Function
