Attribute VB_Name = "Module1"
'A program's own Flush wins over the library's (T41, 0.0.243): Flush "x" and Flush alone call it; Flush # is
'always the statement for files.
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
