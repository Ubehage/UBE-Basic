Attribute VB_Name = "Module1"
'Print # waits in a buffer of 512 bytes per file, as in VB6 (T41, 0.0.243; measured 2026-12-17): the size on the
'disk, read through a handle of its own, after each Print #, LOF and Close; Loc counts what waits too. Files left
'open hold all their text when the program ends.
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

Sub Main()
  Dim T As String
  Dim N As String
  Console.Show
  N = "b.txt"
  Open N For Output As #1
  T = "open " & OnDisk(N)
  Print #1, String$(298, "a")
  T = T & "; 299 " & OnDisk(N)
  Print #1, String$(298, "b")
  T = T & "; 598 " & OnDisk(N)
  Print #1, String$(1000, "c")
  T = T & "; 1599 " & OnDisk(N) & " loc " & CStr(Loc(1))
  T = T & "; lof " & CStr(LOF(1)) & " " & OnDisk(N)
  Print #1, "dd"
  T = T & "; 1602 " & OnDisk(N)
  Print #1, String$(600, "e")
  T = T & "; 2203 " & OnDisk(N) & " loc " & CStr(Loc(1))
  Print #1, String$(5000, "f");
  T = T & "; 7203 " & OnDisk(N)
  Close #1
  T = T & "; closed " & OnDisk(N)
  Console.WriteLine T
  Open N For Append As #1
  T = "append " & OnDisk(N)
  Print #1, "12345678"
  T = T & "; +9 " & OnDisk(N) & " loc " & CStr(Loc(1))
  Close #1
  T = T & "; closed " & OnDisk(N)
  Console.WriteLine T
  Open "c.txt" For Output As #2
  Print #2, String$(698, "g")
  T = "c " & OnDisk("c.txt")
  Console.WriteLine T
  N = "d.txt"
  Open N For Output As #3
  Print #3, String$(511, "x")
  T = "d 512 " & OnDisk(N)
  Close #3
  Open N For Output As #3
  Print #3, String$(1024, "y");
  T = T & "; 1024 " & OnDisk(N)
  Print #3, String$(100, "z");
  T = T & "; +100 " & OnDisk(N)
  Print #3, String$(924, "w");
  T = T & "; +924 " & OnDisk(N)
  Print #3, String$(511, "v");
  T = T & "; +511 " & OnDisk(N)
  Print #3, "u";
  T = T & "; +1 " & OnDisk(N)
  Console.WriteLine T
End Sub
