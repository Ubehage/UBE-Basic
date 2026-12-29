Option Explicit
Private Function Bits(ByVal D As Double) As String
  Dim Lo As Long, Hi As Long
  Lo = PeekLong(VarPtr(D)): Hi = PeekLong(VarPtr(D) + 4)
  Bits = Hex$(Hi) & ":" & Hex$(Lo)
End Function
Private Function SBits(ByVal S As Single) As String
  SBits = Hex$(PeekLong(VarPtr(S)))
End Function
Private Function GetD(ByVal X As Double) As Double
  Console.WriteLine "  eval " & X
  GetD = X
End Function
Sub T1()
  Dim D As Double, N As Long, S As String
  For D = 0 To 1 Step 0.1
    N = N + 1: S = S & " " & D
  Next D
  Console.WriteLine "D 0 to 1 step .1: n=" & N & " after=" & D & " " & Bits(D) & " |" & S
End Sub
Sub T2()
  Dim F As Single, N As Long, S As String
  For F = 0 To 1 Step 0.1
    N = N + 1: S = S & " " & F
  Next F
  Console.WriteLine "F 0 to 1 step .1: n=" & N & " after=" & F & " " & SBits(F) & " |" & S
End Sub
Sub T3()
  Dim F As Single, N As Long
  For F = 0.1 To 0.3 Step 0.1
    N = N + 1
  Next F
  Console.WriteLine "F .1 to .3 step .1: n=" & N & " after=" & F & " " & SBits(F)
End Sub
Sub T4()
  Dim F As Single, N As Long
  On Error Resume Next
  For F = 1 To 1.0000001 Step 0.00000001
    N = N + 1
    If N > 20 Then Exit For
  Next F
  Console.WriteLine "F step 1e-8: n=" & N & " after=" & F & " " & SBits(F) & " err=" & Err.Number
End Sub
Sub T5()
  Dim D As Double, N As Long
  For D = 1 To 0 Step -0.25
    N = N + 1
  Next D
  Console.WriteLine "D 1 to 0 step -.25: n=" & N & " after=" & D
End Sub
Sub T6()
  Dim D As Double, N As Long
  For D = 1 To 3 Step 0
    N = N + 1
    If N > 5 Then Exit For
  Next D
  Console.WriteLine "D step 0: n=" & N & " after=" & D
End Sub
Sub T7()
  Dim F As Single, N As Long
  On Error Resume Next
  F = 7
  For F = 0 To 1E+39
    N = N + 1
    If N > 3 Then Exit For
  Next F
  Console.WriteLine "F to 1e39: n=" & N & " after=" & F & " err=" & Err.Number
End Sub
Sub T8()
  Dim F As Single, N As Long
  On Error Resume Next
  For F = 3E+38 To 3.4E+38 Step 1E+38
    N = N + 1
    If N > 5 Then Exit For
  Next F
  Console.WriteLine "F overflow step: n=" & N & " after=" & F & " err=" & Err.Number
End Sub
Sub T9()
  Dim D As Double, N As Long
  On Error Resume Next
  For D = 1E+308 To 1.7E+308 Step 1E+308
    N = N + 1
    If N > 5 Then Exit For
  Next D
  Console.WriteLine "D overflow step: n=" & N & " after=" & D & " err=" & Err.Number
End Sub
Sub T10()
  Dim D As Double, N As Long
  For D = GetD(1) To GetD(2) Step GetD(0.5)
    N = N + 1
  Next D
  Console.WriteLine "D eval order: n=" & N & " after=" & D
End Sub
Sub T11()
  Dim D As Double, N As Long
  For D = 1 To 3
    N = N + 1
    D = D + 0.5
  Next D
  Console.WriteLine "D changed inside: n=" & N & " after=" & D
End Sub
Sub T12()
  Dim F As Single, D As Double, N As Long
  D = 0.1
  For F = 0 To 0.3 Step D
    N = N + 1
  Next F
  Console.WriteLine "F step dbl var: n=" & N & " after=" & F & " " & SBits(F)
End Sub
Sub T13()
  Dim D As Double, N As Long
  For D = 0.5 To 2.5
    N = N + 1
  Next D
  Console.WriteLine "D .5 to 2.5 step 1: n=" & N & " after=" & D
End Sub
Sub T14()
  Dim L As Long, N As Long
  For L = 0.5 To 2.5
    N = N + 1
  Next L
  Console.WriteLine "L .5 to 2.5: n=" & N & " after=" & L
End Sub
Sub T15()
  Dim D As Double, N As Long, S As String
  For D = 0 To 1 Step 0.25
    N = N + 1: S = S & " " & D
  Next D
  Console.WriteLine "D 0 to 1 step .25: n=" & N & " after=" & D & " |" & S
End Sub
Sub T16()
  Dim F As Single, N As Long, S As String
  For F = 16777215 To 16777220
    N = N + 1: S = S & " " & F
    If N > 8 Then Exit For
  Next F
  Console.WriteLine "F 2^24 stuck: n=" & N & " after=" & F & " |" & S
End Sub
Sub T18()
  Dim F As Single, N As Long
  For F = 0 To 3 Step 1.5
    N = N + 1
  Next F
  Console.WriteLine "F step 1.5: n=" & N & " after=" & F
End Sub
Sub Main()
  Console.Show
  Call T1: T2: T3: T4: T5: T6: T7: T8: T9: T10: T11: T12: T13: T14: T15: T16: T18
End Sub
