Attribute VB_Name = "BR"
' The class BUTTON: random messages, answers, notifications, styles and pictures. Command line: seeds from, to
Option Explicit
Option Console
Const STEPS As Long = 60
Sub Main()
    Dim s As Long, k As Long, i As Long, a() As String, b() As String, style As Long, c() As String, kind As Long
    ReDim a(0 To STEPS): ReDim b(0 To STEPS)
    Console.Show: ProbeStart
    BenchStart "out/br.txt"
    ProbeRegister
    BenchQuiet = True
    c = Split(Command$, " ")
    For s = Val(c(0)) To Val(c(1))
        DiceSeed s
        kind = Dice(12)
        If kind = 10 Then kind = 11
        style = kind Or Choose(Dice(6) + 1, 0, &H4000, &H1000, &H20, &H8000&, &H6000)
        If kind = 5 Or kind = 6 Then style = style And Not &H8000&
        If kind = 7 Then style = style And Not &H1000
    If kind = 11 Then style = kind Or (style And &H4000)
        BenchPair "BUTTON", "UBE.Button", style, 0, "A&bc", 70, 24
        For k = 0 To 1
            DiceSeed s
            BenchLog(0) = "": BenchLog(1) = ""
            For i = 0 To STEPS - 1
                If k = 0 Then a(i) = OneStep(k, i) Else b(i) = OneStep(k, i)
            Next
            ProbeDo k, 7, 0
        Next
        If UBound(c) > 1 Then ProbeAll a, b, STEPS
        ProbeSame "seed " & s & " style " & Hex$(style), a, b, STEPS
    Next
    BenchEnd
End Sub
Function OneStep(ByVal K As Long, ByVal I As Long) As String
    Dim t As String, r As LongLong, x As Long, p As Long, m As Long, w As LongLong
    x = Dice(100)
    p = IIf(Dice(4) = 0, &H50060 + Dice(20), &H50008)
    Select Case x
    Case 0 To 11: m = 513: w = 1
    Case 12 To 23: m = 514: w = 0
    Case 24 To 33: m = 512: w = 1
    Case 34 To 37: m = 515: w = 1
    Case 38 To 45: m = 256: p = 1: w = Choose(Dice(4) + 1, 32, 32, 32, Choose(Dice(9) + 1, 13, 65, 187, 189, 107, 109, 9, 27, 16))
    Case 46 To 53: m = 257: p = 1: w = Choose(Dice(3) + 1, 32, 32, Choose(Dice(7) + 1, 13, 65, 187, 189, 107, 109, 9))
    Case 54 To 57: m = 258: p = 1: w = Choose(Dice(4) + 1, 32, 43, 45, 61)
    Case 58 To 61: m = 243: w = Dice(2): p = 0
    Case 62 To 65: m = 241: w = Dice(4) - (Dice(9) = 0) * -5: p = 0
    Case 66 To 67: m = 245: w = 0: p = 0
    Case 68 To 69: m = 248: w = Dice(3) \ 2: p = 0
    Case 70: m = 31: w = 0: p = 0
    Case 71 To 72: m = IIf(Dice(2) = 0, 260, 261): w = IIf(Dice(2) = 0, 32, 65): p = &H20000001
    Case 73: m = 135: w = 0: p = 0
    Case 74: m = 296: w = 1 + Dice(2) + 65536 * (1 + Dice(3)): p = 0
    Case 75: m = 297: w = 0: p = 0
    Case 76 To 83: t = "focus": ProbeDo K, 0, 0
    Case 84 To 89: t = "unfocus": ProbeDo K, 1, 0
    Case 90 To 91: r = Dice(3): t = "enable" & r: ProbeDo K, 2, r
    Case 92: t = "release": ProbeDo K, 3, 0
    Case 93: t = "steal": ProbeDo K, 4, 0
    Case 94: r = Dice(4) * 5: t = "show" & r: ProbeDo K, 5, IIf(r = 0, 0, 5)
    Case 95: r = Dice(60): t = "size" & r: ProbeDo K, 6, r
    Case 96: m = 516: w = 2
    Case 97: m = 132: w = 0: p = 0
    Case 98: m = 8: w = 0: p = 0
    Case Else: m = 7: w = 0: p = 0
    End Select
    If m <> 0 Then r = ProbeSend(K, m, w, p): t = m & ":" & w & ":" & Hex$(p) & "=" & r
    OneStep = t & " s" & Hex$(ProbeSend(K, 242, 0, 0)) & " " & ProbeStyle(K) & " " & ProbeWho(K) & BenchLog(K)
    BenchLog(K) = ""
    If (I And 7) = 7 Then If (ProbeSend(K, 242, 0, 0) And 4) = 0 Or InStr(ProbeStyle(K), "8") <> 2 Then OneStep = OneStep & " #" & ProbeSum(K): BenchLog(K) = ""
End Function
