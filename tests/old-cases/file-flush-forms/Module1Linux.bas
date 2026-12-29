Attribute VB_Name = "Module1"
'Flush # (UBE's own, T41, 0.0.243): writes what waits in a file's buffer at once and leaves the file open. Flush #n,
'#m, Flush alone (every file), Flush n (an ordinary call of the library's Flush); numbers checked as Close checks
'them; it leaves Err as it was; Loc is not changed by it.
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
  Dim L As String
  Dim V As Variant
  Console.Show
  Open "e.txt" For Output As #4
  Print #4, String$(98, "e")
  T = "e " & OnDisk("e.txt")
  Flush #4
  T = T & "; flush " & OnDisk("e.txt") & " loc " & CStr(Loc(4))
  Print #4, String$(48, "e")
  Open "f.txt" For Output As #5
  Print #5, String$(18, "f")
  Flush #4, #5
  T = T & "; both " & OnDisk("e.txt") & " " & OnDisk("f.txt")
  Print #4, "x"
  Print #5, "y"
  Flush
  T = T & "; all " & OnDisk("e.txt") & " " & OnDisk("f.txt")
  Print #4, "z"
  Flush 4
  T = T & "; call " & OnDisk("e.txt")
  Print #5, "w";
  Flush #4, 5
  T = T & "; mixed " & OnDisk("f.txt")
  Flush #4
  T = T & "; again " & OnDisk("e.txt")
  Console.WriteLine T
  On Error Resume Next
  Flush #6
  T = "not open " & CStr(Err.Number)
  Err.Clear
  Flush #0
  T = T & "; 0 " & CStr(Err.Number)
  Err.Clear
  Flush #600
  T = T & "; 600 " & CStr(Err.Number)
  Err.Clear
  Flush #-1
  T = T & "; -1 " & CStr(Err.Number)
  Err.Clear
  V = "x"
  Flush #V
  T = T & "; text " & CStr(Err.Number)
  Err.Clear
  V = Null
  Flush #V
  T = T & "; null " & CStr(Err.Number)
  Err.Clear
  Print #4, "q"
  Print #5, "r"
  Flush #4, 700, #5
  T = T & "; 4 700 5: " & CStr(Err.Number) & " " & OnDisk("e.txt") & " " & OnDisk("f.txt")
  Err.Clear
  Print #4, "s"
  Err.Number = 5
  Flush #4
  T = T & "; err kept " & CStr(Err.Number) & " " & OnDisk("e.txt")
  Err.Clear
  Console.WriteLine T
  Close #5
  Open "f.txt" For Input As #5
  Flush #5
  Line Input #5, L
  T = "input " & CStr(Err.Number) & " " & CStr(Len(L))
  Close
  T = T & "; closed " & OnDisk("e.txt") & " " & OnDisk("f.txt")
  Flush
  T = T & "; none open " & CStr(Err.Number)
  Console.WriteLine T
End Sub
