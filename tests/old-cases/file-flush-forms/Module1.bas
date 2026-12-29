Attribute VB_Name = "Module1"
'Flush # (UBE's own, T41, 0.0.243): writes what waits in a file's buffer at once and leaves the file open. Flush #n,
'#m, Flush alone (every file), Flush n (an ordinary call of the library's Flush); numbers checked as Close checks
'them; it leaves Err as it was; Loc is not changed by it.
Option Explicit

Declare Function CreateFileW Lib "kernel32" (ByVal Name As LongPtr, ByVal Access As Long, ByVal Share As Long, ByVal Security As LongPtr, ByVal Disposition As Long, ByVal Flags As Long, ByVal Template As LongPtr) As LongPtr
Declare Function GetFileSizeEx Lib "kernel32" (ByVal Handle As LongPtr, ByRef Size As LongLong) As Long
Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long

'The size of a file on the disk, read through a handle of its own: what has been written to it so far.
Function OnDisk(ByVal Name As String) As String
  Dim H As LongPtr
  Dim Size As LongLong
  H = CreateFileW(StrPtr(Name), &H80000000, 7, 0, 3, 0, 0)
  If H = -1 Then
    OnDisk = "none"
    Exit Function
  End If
  Call GetFileSizeEx(H, Size)
  Call CloseHandle(H)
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
