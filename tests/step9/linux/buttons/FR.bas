Attribute VB_Name = "FR"
' The edges and scroll bars of windows: insets, pictures and what is hit, for every style
Option Explicit
Option Console
Sub Main()
    Dim b As Long, x As Long, s As Long, e As Long, z As Long, w As Long, h As Long, i As Long, j As Long, t(0 To 1) As String, k As Long, n As String
    Console.Show: ProbeStart
    BenchStart "out/fr.txt": ProbeRegister
    BenchQuiet = True
    For b = 0 To 31
        If (b And 3) <> 3 Then
            s = (b And 1) * &H800000 Or (b And 2) * &H200000 Or (b And 4) * &H10000 Or (b And 8) * &H40000 Or (b And 16) * &H10000
            For x = 0 To 31
                e = (x And 1) Or (x And 2) * &H100 Or (x And 4) * &H8000& Or (x And 8) * &H20 Or (x And 16) * &H400
                For z = 0 To 1
                    w = Choose(z + 1, 100, 130): h = Choose(z + 1, 110, 75)
                    ProbeFrames s, e, w, h
                    n = Hex$(s) & "/" & Hex$(e) & " " & w & "x" & h
                    If BenchCheck(n & " insets", ProbeInsets(0), ProbeInsets(1)) Then BenchLook n
                    t(0) = "": t(1) = ""
                    For k = 0 To 1
                        For i = 0 To h Step 3
                            For j = 0 To w Step 5 + i Mod 7: t(k) = t(k) & " " & ProbeHit(k, j, i): Next
                            t(k) = t(k) & "/"
                        Next
                    Next
                    BenchCheck n & " hits", t(0), t(1)
                Next
            Next
        End If
    Next
    BenchEnd
End Sub
