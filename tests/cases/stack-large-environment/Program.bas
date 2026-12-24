'A recursion until error 28 (Out of stack space), which its handler takes; on Linux the case gives the program 1.5 MB
'of environment, which the system puts on its stack above Main.
Option Explicit

Dim Deepest As Long

Sub R(ByVal N As Long)
  On Error GoTo H
  If N > Deepest Then Deepest = N
  R N + 1
  Exit Sub
H:
  If Err.Number = 28 Then Deepest = -N
End Sub

Sub Main()
  Console.Show
  R 1
  Console.WriteLine "28 " & (Deepest < -1000)
End Sub
