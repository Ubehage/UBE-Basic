Attribute VB_Name = "TT"
' When a tool tip comes and goes: random steps. Command line: seeds from, to
Option Explicit
Option Console
Sub Main()
    Dim s As Long, i As Long, c() As String, k As Long, t As String, r(0 To 1) As String, a As String, w As Long
    Console.Show: ProbeStart
    BenchStart "out/tt.txt"
    ProbeRegister
    ProbeFakePointer
    BenchQuiet = True
    c = Split(Trim$(Command$), " ")
    For s = Val(c(0)) To Val(c(1))
        DiceSeed s
        t = "c:32512 p:100:100 a:First": w = 0
        For i = 0 To 14
            Select Case Dice(20)
            Case 0 To 5: a = "m:" & 100 + Dice(3) & ":" & 100 + Dice(3): w = 0
            Case 6 To 11: a = "w:800": w = w + 800
            Case 12, 13: If w < 300 Then a = "w:100": w = w + 100 Else a = "w:800"
            Case 14: a = "p:900:600"
            Case 15: a = "p:102:103"
            Case 16: a = "e:" & Choose(Dice(8) + 1, 513, 514, 516, 517, 161, 256, 519, 522)
            Case 17: a = "d a:Again" & i: w = 0
            Case 18: a = "d"
            Case 19: a = IIf(Dice(3), "d a:More|lines" & i, "w:5400")
            End Select
            t = t & " " & a
        Next
        For k = 0 To 1
            ProbeTipStart k
            r(k) = ProbeTipEnds(k, t)
        Next
        BenchCheck "seed " & s & " " & t, r(0), r(1)
    Next
    BenchEnd
End Sub
