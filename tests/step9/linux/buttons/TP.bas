Attribute VB_Name = "TP"
' Tool tips with random texts at random places of the screen: size, place, picture. Command line: seeds from, to
Option Explicit
Option Console
Sub Main()
    Dim s As Long, i As Long, c() As String, t As String, x As Long, y As Long, v As String, r(0 To 1) As String, k As Long, w As Long, q As Long
    Console.Show: ProbeStart
    BenchStart "out/tp.txt"
    ProbeRegister
    ProbeFakePointer
    BenchQuiet = True
    ProbeTipStart 0: ProbeTipStart 1
    c = Split(Trim$(Command$), " ")
    For s = Val(c(0)) To Val(c(1))
        DiceSeed s
        t = ""
        For i = 0 To Choose(Dice(4) + 1, Dice(5), Dice(20), Dice(60), Dice(200))
            q = Dice(40)
            Select Case q
            Case 0: t = t & vbCrLf
            Case 1: If Dice(4) = 0 Then t = t & Choose(Dice(4) + 1, vbCr, vbLf, vbTab, vbTab)
            Case 2 To 8: t = t & " "
            Case 9: t = t & "&"
            Case 10: t = t & ChrW$(Choose(Dice(4) + 1, 248, 8364, 1078, 20013))
            Case Else: t = t & Mid$("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789.,-/(!", 1 + Dice(68), 1)
            End Select
        Next
        x = Dice(3840): y = Dice(1080)
        If Dice(3) = 0 Then x = Choose(Dice(3) + 1, Dice(150), 1919 - Dice(150), 3839 - Dice(150))
        If Dice(3) = 0 Then y = 1079 - Dice(60)
        w = IIf(Dice(3), 32767, Choose(Dice(3) + 1, 32767, 150 + Dice(300), 200))
        If UBound(c) > 1 Then w = Val(c(2))
        For k = 0 To 1: r(k) = ProbeTipOnce(k, t, x, y, w): Next
        v = Replace(Replace(Replace(t, vbCr, "<CR>"), vbLf, "<LF>"), vbTab, "<TAB>")
        BenchCheck "seed " & s & " at " & x & "," & y & " wide " & w & " [" & v & "]", r(0), r(1)
    Next
    BenchEnd
End Sub
