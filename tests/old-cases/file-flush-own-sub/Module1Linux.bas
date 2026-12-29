Attribute VB_Name = "Module1"
'A program's own Flush wins over the library's (T41, 0.0.243): Flush "x" and Flush alone call it; Flush # is
'always the statement for files.
Option Explicit

'Linux's version: the size on the disk read through a file descriptor of its own: libc's open, lseek to the end and
'close in CreateFileW's, GetFileSizeEx's and CloseHandle's place (the name as bytes, StrConv). Print # writes LF on
'Linux, one byte where Windows writes two, so the sizes are Linux's.
Declare Function LibcOpen Lib "libc.so.6" Alias "open" (ByVal Name As String, ByVal Flags As Long) As Long
Declare Function LibcSeek Lib "libc.so.6" Alias "lseek" (ByVal Handle As Long, ByVal Offset As LongLong, ByVal Whence As Long) As LongLong
Declare Function LibcClose Lib "libc.so.6" Alias "close" (ByVal Handle As Long) As Long

'The size of a file on the disk, read through a descriptor of its own: what has been written to it so far.
Function OnDisk(ByVal Name As String) As String
  Dim H As Long
  Dim Size As LongLong
  H = LibcOpen(StrConv(Name, vbFromUnicode), 0)
  If H = -1 Then
    OnDisk = "none"
    Exit Function
  End If
  Size = LibcSeek(H, 0, 2)
  Call LibcClose(H)
  OnDisk = CStr(Size)
End Function

Sub Flush(Optional ByVal What As String = "nothing")
  Console.WriteLine "own flush: " & What & ", on disk " & OnDisk("g.txt")
End Sub

Sub Main()
  Console.Show
  Open "g.txt" For Output As #1
  Print #1, "abc"
  Flush "x"
  Flush
  Flush #1
  Console.WriteLine "flush #1: on disk " & OnDisk("g.txt")
  Close #1
End Sub
