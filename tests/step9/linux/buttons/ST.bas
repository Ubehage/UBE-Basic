Attribute VB_Name = "ST"
' The class SCROLLBAR and the mouse: random scripts. Command line: seeds from, to [x: shows all]
Option Explicit
Option Console
Sub Main()
    Dim s As Long, k As Long, i As Long, style As Long, c() As String, w As Long, h As Long, t As String, a As String, x As Long, y As Long, r(0 To 1) As String
    Dim lo As Long, hi As Long, pg As Long, ps As Long, off As Long
    Console.Show: ProbeStart
    BenchStart "out/st.txt"
    ProbeRegister
    BenchQuiet = True
    c = Split(Command$, " ")
    For s = Val(c(0)) To Val(c(1))
        DiceSeed s
        style = Dice(2) Or &H10000 * -(Dice(3) = 0)
        If style And 1 Then h = 20 + Dice(200): w = 6 + Dice(30) Else w = 20 + Dice(200): h = 6 + Dice(30)
        lo = Dice(100) - 50: hi = lo + Choose(Dice(3) + 1, Dice(20), Dice(500), Dice(30000) * 20&): pg = Choose(Dice(3) + 1, 0, Dice(10), Dice(hi - lo + 1)): ps = lo + Dice(hi - lo + 1)
        off = Dice(20)
        If IIf(style And 1, h, w) < 70 Or pg * 2 > hi - lo Or hi - lo < 2 Then style = style And 1
        If pg > hi - lo Then pg = hi - lo
        x = Dice(w): y = Dice(h)
        t = "? " & IIf(Dice(5), 513, 515) & ":1:" & x & ":" & y & " ?"
        For i = 0 To Dice(5)
            Select Case Dice(12)
            Case 0 To 4: x = x + Dice(15) - 7: y = y + Dice(15) - 7
            Case 5 To 7: x = Dice(w): y = Dice(h)
            Case 8: x = Dice(w + 300) - 150: y = Dice(h + 300) - 150
            Case 9: t = t & " ~5"
            Case 10: x = Dice(w + 80) - 40: y = Dice(h + 80) - 40
            Case 11: If Dice(5) = 0 Then t = t & " !31:0:0"
            End Select
            t = t & " 512:1:" & x & ":" & y & " ?"
        Next
        t = t & " 514:0:" & x & ":" & y & " ?"
        BenchObey = Dice(4) > 0: BenchSnap = True
        BenchPair "SCROLLBAR", "UBE.Scroll", style, 0, "", w, h
        For k = 0 To 1
            ProbeDo k, 1, 0
            ProbeSetInfo BenchBox(k), 7, lo, hi, pg, ps
            If off < 3 And Not BenchObey Then ProbeSend k, 228, off, 0
            BenchLog(0) = "": BenchLog(1) = ""
            HoldKeys 8: ProbePlay k, t: HoldKeys 0
            r(k) = BenchLog(k) & " " & ProbeInfo(BenchBox(k))
            ProbeDo k, 7, 0
        Next
        BenchCheck "seed " & s & " style " & Hex$(style) & " " & w & "x" & h & " " & lo & ".." & hi & "/" & pg & "@" & ps & " off " & off & " " & t, r(0), r(1)
    Next
    BenchEnd
End Sub
