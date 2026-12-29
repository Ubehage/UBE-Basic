Attribute VB_Name = "FI"
' The numbers of windows' scroll bars, and when they come and go: random calls. Command line: seeds from, to
Option Explicit
Option Console
Const STEPS As Long = 40
Sub Main()
    Dim s As Long, k As Long, i As Long, a() As String, b() As String, style As Long, c() As String, w As Long, h As Long, ex As Long
    ReDim a(0 To STEPS): ReDim b(0 To STEPS)
    Console.Show: ProbeStart
    BenchStart "out/fi.txt": ProbeRegister
    BenchQuiet = True
    c = Split(Command$, " ")
    For s = Val(c(0)) To Val(c(1))
        DiceSeed s
        style = Dice(4) * &H100000 Or Dice(2) * &H800000
        ex = Dice(2) * &H200
        ProbeFrames style, ex, 90 + Dice(150), 90 + Dice(150)
        For k = 0 To 1
            DiceSeed s + 99
            For i = 0 To STEPS - 1
                If k = 0 Then a(i) = OneStep(k) Else b(i) = OneStep(k)
            Next
        Next
        ProbeSame "seed " & s & " style " & Hex$(style), a, b, STEPS
    Next
    BenchEnd
End Sub
Function Num() As Long
    Select Case Dice(4)
    Case 0: Num = Dice(10)
    Case 1: Num = Dice(300) - 100
    Case 2: Num = Dice(16000) * 65535 + Dice(65536)
    Case 3: Num = Dice(32767) - Dice(32767)
    End Select
End Function
Function OneStep(ByVal K As Long) As String
    Dim t As String, r As LongLong, m As Long, bar As Long, p As Long, q As Long, v As Long, u As Long, d As Long
    bar = Dice(2)
    Select Case Dice(10)
    Case 0 To 7
        m = Dice(16): p = Num: q = Num: u = Num: v = Num: d = Dice(4) > 0
        If Dice(4) Then u = Dice(50)
        If Dice(3) = 0 Then p = 0: q = Dice(400)
        If Dice(5) = 0 Then p = 10: q = 20: u = Dice(2) * 5: v = 12
        t = "bar" & bar & " info" & d & "/" & m & ":" & p & "," & q & "," & u & "," & v
        r = ProbeSetBar(K, bar, m, p, q, u, v, d)
    Case 8: m = Choose(Dice(3) + 1, 0, 1, 3): p = Dice(2): t = "show" & m & "," & p: ProbeShowBar K, m, p
    Case 9: t = "x"
    End Select
    OneStep = t & "=" & r & " h" & ProbeBar(K, 0) & " v" & ProbeBar(K, 1) & " " & ProbeStyle(K) & " " & ProbeInsets(K) & " #" & ProbeSum(K)
End Function
