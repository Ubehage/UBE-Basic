' Open and Print # 200 times, then Open, Line Input # and Close 5000 times (T33 part 1): Windows' count of the
' program's handles is the same after as before (none left open), and the memory the program has taken (its
' commit) grows by less than 4 MB from the first round to the last, where an Open for Input that takes a 64 KB
' block for reading ahead and never gives it back would grow by hundreds of MB. Writing is the slow part (Windows
' takes about 3 ms to write and close a file, in VB6 too), so it has fewer rounds. The limit of 64 MB keeps a
' leaking library from taking the PC's memory; a failed allocation does not stop the program, the count does.
' Exit code: 0 when all is well, 1 for a handle left open, 2 for a wrong line, 3 for memory not given back.
Private Type MemoryCounters
  Size As Long
  PageFaults As Long
  PeakWorkingSet As LongPtr
  WorkingSet As LongPtr
  PeakPagedPool As LongPtr
  PagedPool As LongPtr
  PeakNonPagedPool As LongPtr
  NonPagedPool As LongPtr
  Commit As LongPtr
  PeakCommit As LongPtr
End Type

Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function GetProcessHandleCount Lib "kernel32" (ByVal Process As LongPtr, ByRef Count As Long) As Long
Private Declare Function K32GetProcessMemoryInfo Lib "kernel32" (ByVal Process As LongPtr, ByRef Counters As MemoryCounters, ByVal Size As Long) As Long

'Returns the memory the program has taken (committed), in bytes.
Private Function Commit() As LongPtr
  Dim Counters As MemoryCounters
  Counters.Size = 72
  Call K32GetProcessMemoryInfo(GetCurrentProcess(), Counters, 72)
  Commit = Counters.Commit
End Function

Function Main() As Long
  Dim Pass As Long
  Dim Before As Long
  Dim After As Long
  Dim Start As LongPtr
  Dim L As String

  Call GetProcessHandleCount(GetCurrentProcess(), Before)
  For Pass = 1 To 200
    Open "leak.txt" For Output As #1
    Print #1, String$(100, "x"); Pass
    Close #1
  Next Pass
  For Pass = 1 To 5000
    Open "leak.txt" For Input As #1
    Line Input #1, L
    Close #1
    If (Pass = 1) Then Start = Commit()
  Next Pass
  Call GetProcessHandleCount(GetCurrentProcess(), After)
  If (After <> Before) Then
    Main = 1
  ElseIf (L <> String$(100, "x") & " 200 ") Then
    Main = 2
  ElseIf ((Commit() - Start) >= 4194304) Then
    Main = 3
  End If
End Function
