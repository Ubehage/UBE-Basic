Attribute VB_Name = "FM"
' The scroll bars of windows and the mouse: random scripts. Command line: seeds from, to
Option Explicit
Option Console
Sub Main()
    Dim s As Long, k As Long, i As Long, style As Long, ex As Long, c() As String, w As Long, h As Long, t As String, x As Long, y As Long, r(0 To 1) As String
    Dim lo As Long, hi As Long, pg As Long, ps As Long, off As Long, bar As Long, n As Long, z As Long, u As Long
    Console.Show: ProbeStart
    BenchStart "out/fm.txt"
    ProbeRegister
    BenchQuiet = True: ProbeInFrame = True
    c = Split(Trim$(Command$), " ")
    For s = Val(c(0)) To Val(c(1))
        DiceSeed s
        bar = Dice(2)
        style = Choose(Dice(3) + 1, &H300000, &H300000, IIf(bar, &H200000, &H100000))
        If Dice(2) Then style = style Or &H800000
        ex = Choose(Dice(6) + 1, 0, 0, &H200, &H20000, &H4000, &H4200)
        w = 100 + Dice(150): h = 100 + Dice(150)
        n = IIf(style And &H800000, 1, 0) + IIf(ex And &H200, 2, 0) + IIf(ex And &H20000, 1, 0)
        lo = Dice(100) - 50: hi = lo + Choose(Dice(3) + 1, 2 + Dice(20), 2 + Dice(500), 1 + Dice(30000) * 20&): pg = Choose(Dice(3) + 1, 0, Dice(10), Dice(hi - lo + 1)): ps = lo + Dice(hi - lo + 1)
        If pg > hi - lo Then pg = hi - lo
        off = Dice(20)
        z = IIf(style And IIf(bar, &H100000, &H200000), 17, 0)             ' (the other bar's room)
        If bar Then
            y = n + Dice(h - 2 * n - z): x = w - n - 1 - Dice(17)
            If ex And &H4000 Then x = n + Dice(17)
        Else
            x = n + Dice(w - 2 * n - z): y = h - n - 1 - Dice(17)
            If ex And &H4000 Then x = x + z
        End If
        t = "? " & IIf(Dice(5), 161, 163) & ":" & 6 + bar & ":" & x & ":" & y & " ?"
        For i = 0 To Dice(5)
            Select Case Dice(12)
            Case 0 To 4: x = x + Dice(15) - 7: y = y + Dice(15) - 7
            Case 5 To 7: If bar Then y = Dice(h) Else x = Dice(w)
            Case 8: x = Dice(w + 300) - 150: y = Dice(h + 300) - 150
            Case 9: t = t & " ~5"
            Case 10: x = Dice(w): y = Dice(h)
            Case 11: If Dice(5) = 0 Then t = t & " !31:0:0"
            End Select
            t = t & " 512:1:" & x & ":" & y & " ?"
        Next
        t = t & " 514:0:" & x & ":" & y & " ?"
        BenchObey = Dice(4) > 0: BenchSnap = True
        ProbeFrames style, ex, w, h
        For k = 0 To 1
            ProbeDo k, 1, 0
            For u = 0 To 1
                If style And IIf(u, &H200000, &H100000) Then ProbeSetBar k, u, 7, lo, hi, pg, ps, 1
            Next
            If off = 0 Then ProbeSetBar k, bar, 15, 1, 1, 0, 0, 1
            BenchLog(0) = "": BenchLog(1) = ""
            HoldKeys 8: ProbePlay k, t: HoldKeys 0
            r(k) = BenchLog(k) & " " & ProbeBar(k, 0) & " " & ProbeBar(k, 1)
            ProbeDo k, 7, 0
        Next
        BenchCheck "seed " & s & " style " & Hex$(style) & "/" & Hex$(ex) & " " & w & "x" & h & " " & lo & ".." & hi & "/" & pg & "@" & ps & " off " & off & " " & t, r(0), r(1)
    Next
    BenchEnd
End Sub
