Attribute VB_Name = "Module1"
'Print # waits in a buffer of 512 bytes per file, as in VB6 (T41, 0.0.243; measured 2026-12-17): the size on the
'disk, read through a handle of its own, after each Print #, LOF and Close; Loc counts what waits too. Files left
'open hold all their text when the program ends.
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
  Dim N As String
  Console.Show
  N = "b.txt"
  Open N For Output As #1
  T = "open " & OnDisk(N)
  Print #1, String$(298, "a")
  T = T & "; 300 " & OnDisk(N)
  Print #1, String$(298, "b")
  T = T & "; 600 " & OnDisk(N)
  Print #1, String$(1000, "c")
  T = T & "; 1602 " & OnDisk(N) & " loc " & CStr(Loc(1))
  T = T & "; lof " & CStr(LOF(1)) & " " & OnDisk(N)
  Print #1, "dd"
  T = T & "; 1606 " & OnDisk(N)
  Print #1, String$(600, "e")
  T = T & "; 2208 " & OnDisk(N) & " loc " & CStr(Loc(1))
  Print #1, String$(5000, "f");
  T = T & "; 7208 " & OnDisk(N)
  Close #1
  T = T & "; closed " & OnDisk(N)
  Console.WriteLine T
  Open N For Append As #1
  T = "append " & OnDisk(N)
  Print #1, "12345678"
  T = T & "; +10 " & OnDisk(N) & " loc " & CStr(Loc(1))
  Close #1
  T = T & "; closed " & OnDisk(N)
  Console.WriteLine T
  Open "c.txt" For Output As #2
  Print #2, String$(698, "g")
  T = "c " & OnDisk("c.txt")
  Console.WriteLine T
  N = "d.txt"
  Open N For Output As #3
  Print #3, String$(510, "x")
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
