Option Explicit
'Linux's version: the C library fills records through a Declare, as Windows does on Windows. stat and fstat fill a
'struct stat (144 bytes as C's on x86-64: 8-byte members, then three Longs and padding to 8 before the next 8-byte
'member, as STARTUPINFOW has after its first Long) in GetStartupInfoW's place: a file the program wrote (999 characters and LF: 1000 bytes) reads back
'with its size, kind, links, owner and time, and the redirected output's and error's files read back as the
'same files through /proc/self/fd (GetStdHandle's place). gmtime_r fills a struct tm (nine Longs, then an
'8-byte member after padding and a pointer) in FileTimeToSystemTime's place: one day after Linux's day 0 is
'1970-01-02, a Friday (5). This is the test of the owner's 64-bit record layout decision (2026-12-11) with the API.

Private Type STAT
  st_dev As LongLong
  st_ino As LongLong
  st_nlink As LongLong
  st_mode As Long
  st_uid As Long
  st_gid As Long
  st_rdev As LongLong
  st_size As LongLong
  st_blksize As LongLong
  st_blocks As LongLong
  st_atime As LongLong
  st_atime_ns As LongLong
  st_mtime As LongLong
  st_mtime_ns As LongLong
  st_ctime As LongLong
  st_ctime_ns As LongLong
  Reserved(2) As LongLong
End Type

Private Type TM
  tm_sec As Long
  tm_min As Long
  tm_hour As Long
  tm_mday As Long
  tm_mon As Long
  tm_year As Long
  tm_wday As Long
  tm_yday As Long
  tm_isdst As Long
  tm_gmtoff As LongLong
  tm_zone As LongPtr
End Type

Private Declare Function FileInfo Lib "libc.so.6" Alias "stat" (Path As Byte, Info As STAT) As Long
Private Declare Function OpenInfo Lib "libc.so.6" Alias "fstat" (ByVal Handle As Long, Info As STAT) As Long
Private Declare Function gmtime_r Lib "libc.so.6" (Time As LongLong, Parts As TM) As LongPtr
Private Declare Function unlink Lib "libc.so.6" (Path As Byte) As Long
Private Declare Function getuid Lib "libc.so.6" () As Long
Private Declare Function Clock Lib "libc.so.6" Alias "time" (ByVal Result As LongPtr) As LongLong

'Whether the file a handle is open on is the file its /proc/self/fd link names (same device and node).
Function SameFile(ByVal Handle As Long) As Boolean
  Dim A As STAT, B As STAT, Path() As Byte
  Path = StrConv("/proc/self/fd/" & CStr(Handle) & vbNullChar, vbFromUnicode)
  If (OpenInfo(Handle, A) <> 0) Then Exit Function
  If (FileInfo(Path(0), B) <> 0) Then Exit Function
  SameFile = ((A.st_dev = B.st_dev) And (A.st_ino = B.st_ino) And (A.st_ino <> 0))
End Function

Function Main() As Long
  Console.Show
  Dim Info As STAT
  Dim Parts As TM
  Dim Stamp As LongLong
  Dim Path() As Byte
  Dim Now1 As LongLong
  Dim Zone As String
  Dim I As Long
  Open "record-windows.bin" For Output As #1
  Print #1, String$(999, "x")
  Close #1
  Now1 = Clock(0)
  Info.st_uid = -1
  Path = StrConv("record-windows.bin" & vbNullChar, vbFromUnicode)
  If (FileInfo(Path(0), Info) <> 0) Then Main = 1
  Console.WriteLine "size" & Str$(LenB(Info)) & Str$(LenB(Parts)) & ", file" & Str$(Info.st_size) & " " & ((Info.st_mode And &HF000&) = &H8000&) & Str$(Info.st_nlink) & " " & (Info.st_uid = getuid()) & " " & (Info.st_blksize > 0) & " " & (Abs(Info.st_mtime - Now1) < 100)
  Call unlink(Path(0))
  Console.WriteLine "output same " & SameFile(1)
  Console.WriteLine "error same " & SameFile(2)
  'Day 0 is 1970-01-01 00:00:00 UTC; 86400 seconds is a day.
  Stamp = 86400
  Parts.tm_gmtoff = -1
  If (gmtime_r(Stamp, Parts) <> VarPtr(Parts)) Then Main = 1
  For I = 0 To 7
    If (PeekByte(Parts.tm_zone + I) = 0) Then Exit For
    Zone = Zone & Chr$(PeekByte(Parts.tm_zone + I))
  Next I
  Console.WriteLine "date" & Str$(1900 + Parts.tm_year) & Str$(Parts.tm_mon + 1) & Str$(Parts.tm_mday) & Str$(Parts.tm_wday) & Str$(Parts.tm_hour) & Str$(Parts.tm_yday) & Str$(Parts.tm_gmtoff) & " " & Zone
End Function
