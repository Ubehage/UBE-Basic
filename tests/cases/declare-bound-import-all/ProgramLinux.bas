'Declares every function of libc.so.6 that a Declare is bound to (modTargetLinux LIBC_FLOOR: those that every glibc a
'made program loads on has), each called once: each gives its result, and exit ends the program with exit code 7 (the
'case reads the made program's imports: each of them).
Option Explicit

Private Declare PtrSafe Sub LibcExit Lib "libc.so.6" Alias "exit" (ByVal Code As Long)
Private Declare PtrSafe Function getrlimit Lib "libc.so.6" (ByVal Resource As Long, ByRef Limits As LongLong) As Long
Private Declare PtrSafe Function setrlimit Lib "libc.so.6" (ByVal Resource As Long, ByRef Limits As LongLong) As Long
Private Declare PtrSafe Function newlocale Lib "libc.so.6" (ByVal Mask As Long, ByVal Name As LongPtr, ByVal Base As LongPtr) As LongPtr
Private Declare PtrSafe Function fcntl Lib "libc.so.6" (ByVal Descriptor As Long, ByVal Command As Long) As Long
Private Declare PtrSafe Function LibcOpen Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long) As Long
Private Declare PtrSafe Function calloc Lib "libc.so.6" (ByVal Count As LongPtr, ByVal Bytes As LongPtr) As LongPtr
Private Declare PtrSafe Function realloc Lib "libc.so.6" (ByVal Block As LongPtr, ByVal Bytes As LongPtr) As LongPtr
Private Declare PtrSafe Sub free Lib "libc.so.6" (ByVal Block As LongPtr)
Private Declare PtrSafe Function ErrnoPlace Lib "libc.so.6" Alias "__errno_location" () As LongPtr
Private Declare PtrSafe Function pthread_self Lib "libc.so.6" () As LongPtr
Private Declare PtrSafe Function pthread_attr_destroy Lib "libc.so.6" (ByRef Attributes As LongLong) As Long
Private Declare PtrSafe Function sched_yield Lib "libc.so.6" () As Long
Private Declare PtrSafe Function usleep Lib "libc.so.6" (ByVal Microseconds As Long) As Long
Private Declare PtrSafe Function sigaction Lib "libc.so.6" (ByVal Number As Long, ByVal Action As LongPtr, ByRef Old As LongLong) As Long
Private Declare PtrSafe Function signal Lib "libc.so.6" (ByVal Number As Long, ByVal Handler As LongPtr) As LongPtr

Sub Main()
  Dim Limits(0 To 1) As LongLong
  Dim Attributes(0 To 7) As LongLong
  Dim Old(0 To 31) As LongLong
  Dim Ascii(0 To 15) As Byte
  Dim Block As LongPtr

  Console.Show
  'RLIMIT_STACK (3), set again as it is.
  Console.WriteLine "limits " & CStr(getrlimit(3, Limits(0))) & " " & CStr(setrlimit(3, Limits(0)))
  'LC_CTYPE_MASK (1), "C".
  Ascii(0) = 67
  Console.WriteLine "locale " & CStr(newlocale(1, VarPtr(Ascii(0)), 0) <> 0)
  'F_GETFD (1) of standard output.
  Console.WriteLine "descriptor " & CStr(fcntl(1, 1) >= 0)
  '/dev/null, O_RDONLY.
  Ascii(0) = 47: Ascii(1) = 100: Ascii(2) = 101: Ascii(3) = 118: Ascii(4) = 47: Ascii(5) = 110: Ascii(6) = 117: Ascii(7) = 108: Ascii(8) = 108
  Console.WriteLine "opened " & CStr(LibcOpen(VarPtr(Ascii(0)), 0) >= 0)
  Block = calloc(1, 100)
  Block = realloc(Block, 200)
  Console.WriteLine "block " & CStr(Block <> 0)
  free Block
  Console.WriteLine "errno " & CStr(ErrnoPlace() <> 0)
  Console.WriteLine "thread " & CStr(pthread_self() <> 0) & " " & CStr(pthread_attr_destroy(Attributes(0)))
  Console.WriteLine "waited " & CStr(sched_yield()) & " " & CStr(usleep(1))
  'SIGUSR1 (10): read only; SIGUSR2 (12) to its default, which it has.
  Console.WriteLine "signals " & CStr(sigaction(10, 0, Old(0))) & " " & CStr(signal(12, 0))
  LibcExit 7
  Console.WriteLine "not here"
End Sub
