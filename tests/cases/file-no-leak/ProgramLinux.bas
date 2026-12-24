' Open and Print # 200 times, then Open, Line Input # and Close 5000 times (T33 part 1), Linux: the count of the
' program's open file descriptors (fcntl F_GETFD succeeds) is the same after as before (none left open). Memory not
' given back is caught by the case's memory limit: a leak of a 64 KB read-ahead block per Open would pass it, and a
' failed allocation then ends the program with error 7 (0.0.300). Until 0.0.300 Program.bas ran here too and its
' kernel32 calls were skipped.
' Exit code: 0 when all is well, 1 for a descriptor left open, 2 for a wrong line.
Private Declare Function FileControl Lib "libc.so.6" Alias "fcntl" (ByVal Descriptor As Long, ByVal Command As Long) As Long

'Returns how many file descriptors from 0 to 1023 are open (fcntl F_GETFD gives no error).
Private Function OpenDescriptors() As Long
  Dim Descriptor As Long
  For Descriptor = 0 To 1023
    If (FileControl(Descriptor, 1) >= 0) Then OpenDescriptors = (OpenDescriptors + 1)
  Next Descriptor
End Function

Function Main() As Long
  Dim Pass As Long
  Dim Before As Long
  Dim After As Long
  Dim L As String

  Before = OpenDescriptors()
  For Pass = 1 To 200
    Open "leak.txt" For Output As #1
    Print #1, String$(100, "x"); Pass
    Close #1
  Next Pass
  For Pass = 1 To 5000
    Open "leak.txt" For Input As #1
    Line Input #1, L
    Close #1
  Next Pass
  After = OpenDescriptors()
  If (After <> Before) Then
    Main = 1
  ElseIf (L <> String$(100, "x") & " 200 ") Then
    Main = 2
  End If
End Function
