'Declares a function of libc.so.6 that came there with glibc 2.34 (pthread_getattr_np, from libpthread.so.0): it is
'found at its first call, so naming it never stops the program loading where it loaded before. Then libc.so.6 written as
'LIBC.SO.6, another file's name on Linux: a library like any other, found at the first call, and there is none (53).
'Writes each result and Err.Number.
Option Explicit

Private Declare PtrSafe Function pthread_self Lib "libc.so.6" () As LongPtr
Private Declare PtrSafe Function pthread_getattr_np Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Attributes As LongLong) As Long
Private Declare PtrSafe Function pthread_attr_destroy Lib "libc.so.6" (ByRef Attributes As LongLong) As Long
Private Declare PtrSafe Sub UpperFree Lib "LIBC.SO.6" Alias "free" (ByVal Block As LongPtr)
Private Declare PtrSafe Function UpperPid Lib "LIBC.SO.6" Alias "getpid" () As Long

Sub Main()
  Dim Attributes(0 To 15) As LongLong
  Dim Pid As Long

  Console.Show
  On Error Resume Next
  Console.WriteLine "attributes " & CStr(pthread_getattr_np(pthread_self(), Attributes(0))) & " " & CStr(Err.Number)
  Console.WriteLine "destroyed " & CStr(pthread_attr_destroy(Attributes(0)))
  UpperFree 0
  Console.WriteLine "free " & CStr(Err.Number)
  Err.Clear
  Pid = UpperPid()
  Console.WriteLine "pid " & CStr(Pid) & " " & CStr(Err.Number)
End Sub
