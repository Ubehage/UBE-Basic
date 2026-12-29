' Linux's version (Linux has no kernel32's SetLastError): Err.LastDllError is errno; a memcpy into errno's own place
' (__errno_location) sets it to 123 (shown as the exit code, as 1234 is no 8-bit one). The library's own calls of
' the system after it do not change Err.LastDllError: Strings made and freed (malloc, free); the first line written
' to standard output, whose isatty fails inside the library (standard output is a pipe or a file here: errno 25,
' ENOTTY) while the line is written as it should be; and an Open of a file that is not there (its open fails: errno
' 2; the program gets error 53). Without the library's guard (modEmit: no LastDllError after a Declare of the
' library) the program would see one of those, not 123.
Private Declare Function ErrnoPlace Lib "libc.so.6" Alias "__errno_location" () As LongPtr
Private Declare Sub CopyLong Lib "libc.so.6" Alias "memcpy" (ByVal Target As LongPtr, ByRef Source As Long, ByVal Bytes As LongPtr)

Function Main() As Long
  Dim S As String
  Dim T As String
  CopyLong ErrnoPlace(), 123, 4
  S = "abc"
  T = S
  S = ""
  Console.Show
  Console.WriteLine "written"
  On Error Resume Next
  Open "no-such-file-ube.txt" For Input As #1
  If (Err.Number <> 53) Then Exit Function
  Main = Err.LastDllError
End Function
