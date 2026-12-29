Option Explicit
Sub Main()
  Dim C As Boolean
  Dim N As Long
  Console.Show
  Dim P As Long
  For P = 0 To 1
    C = (P = 1)
    N = 0
    If C Then While N < 3: N = N + 1: Wend Else N = 10
    Console.WriteLine "Wend " & N
    N = 0
    If C Then Do: N = N + 1: Loop While N < 3 Else N = 20
    Console.WriteLine "Loop While " & N
    N = 0
    If C Then Do: N = N + 1: Loop Until N > 3 Else N = 30
    Console.WriteLine "Loop Until " & N
    N = 0
    If C Then For N = 1 To 2: Next N Else N = 40
    Console.WriteLine "Next N " & N
    N = 0
    If C Then For N = 1 To 5: Next: Else N = 50
    Console.WriteLine "Next: " & N
    N = 0
    If C Then Do While N < 4: N = N + 1: Loop: Else N = 60
    Console.WriteLine "Loop: " & N
    N = 0
    If C Then Select Case N: Case 0: N = 7: End Select Else N = 70
    Console.WriteLine "End Select " & N
  Next P
End Sub
