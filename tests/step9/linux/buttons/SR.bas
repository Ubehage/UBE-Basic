Attribute VB_Name = "SR"
' The class SCROLLBAR: random numbers and messages, the answers and pictures. Command line: seeds from, to
Option Explicit
Option Console
Const STEPS As Long = 40
Sub Main()
    Dim s As Long, k As Long, i As Long, a() As String, b() As String, style As Long, c() As String, w As Long, h As Long
    ReDim a(0 To STEPS): ReDim b(0 To STEPS)
    Console.Show: ProbeStart
    BenchStart "out/sr.txt"
    ProbeRegister
    BenchQuiet = True
    c = Split(Command$, " ")
    For s = Val(c(0)) To Val(c(1))
        DiceSeed s
        style = Dice(2)
        If style = 0 Then w = 12 + Dice(200): h = 6 + Dice(30) Else h = 12 + Dice(200): w = 6 + Dice(30)
        BenchPair "SCROLLBAR", "UBE.Scroll", style, 0, "", w, h
        For k = 0 To 1
            DiceSeed s + 99
            BenchLog(0) = "": BenchLog(1) = ""
            For i = 0 To STEPS - 1
                If k = 0 Then a(i) = OneStep(k) Else b(i) = OneStep(k)
            Next
            ProbeDo k, 7, 0
        Next
        ProbeSame "seed " & s & " style " & Hex$(style) & " " & w & "x" & h, a, b, STEPS
    Next
    BenchEnd
End Sub
Function Num() As Long
    Select Case Dice(5)
    Case 0: Num = Dice(10)
    Case 1: Num = Dice(300) - 100
    Case 2: Num = Dice(32767) * 65535 + Dice(65536)
    Case 3: Num = Dice(32767) - Dice(32767)
    Case 4: Num = Choose(Dice(5) + 1, 2147483647, -2147483647 - 1, 0, 100, -1)
    End Select
End Function
Function OneStep(ByVal K As Long) As String
    Dim t As String, r As LongLong, m As Long, w As LongLong, l As LongLong, p As Long, q As Long, v As Long, u As Long
    Select Case Dice(16)
    Case 0 To 6: m = Dice(16): p = Num: q = Num: u = Num: v = Num: If Dice(4) Then u = Dice(50)
        If Dice(3) = 0 Then p = 0: q = Dice(400)
        l = Dice(2)
        If q = 2147483647 Then q = q - 1
        If CLngLng(q) - p >= 2147483647 Then p = 0
        r = ProbeSetInfo(BenchBox(K), m, p, q, u, v, l): t = "info" & l & "/" & m & ":" & p & "," & q & "," & u & "," & v
    Case 7: m = 224: w = Num: l = Dice(2)
    Case 8: m = 226 + Dice(2) * 4: w = Num: l = Num: l = l + (l = 2147483647): If l - w >= 2147483647 Then w = 0
    Case 9: m = 228: w = Dice(4)
    Case 10: r = Dice(2): t = "enable" & r: ProbeDo K, 2, r
    Case 11: m = 225
    Case 12: m = Choose(Dice(3) + 1, 135, 132, 20)
    Case 13: m = 256: w = 32 + Dice(10): l = 1
    Case 14: m = 257: w = 32 + Dice(10): l = 1
    Case 15: t = "x"
    End Select
    If t = "" Then r = ProbeSend(K, m, w, l): t = m & ":" & w & ":" & l
    OneStep = t & "=" & r & " " & ProbeInfo(BenchBox(K)) & " " & ProbeStyle(K) & BenchLog(K) & " #" & ProbeSum(K)
    BenchLog(K) = ""
End Function
