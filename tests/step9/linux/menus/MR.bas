Attribute VB_Name = "MR"
Option Explicit
Option Console
' MR.exe first last [trace] : random steps, one sequence for each seed
Function Pick(ByVal N As Long) As Long
    Pick = Int(Rnd * N)
End Function
' (Windows' scroll bars come and go oddly for a child that sticks out by less than two of their units: not compared)
Function Place(ByVal N As Long) As Long
    Place = Pick(N) - 50
    If Place < 0 And Place > -17 Then Place = 0
End Function
Sub Main()
    Dim a() As String, seed As Long, i As Long, s As String, n As Long, k As Long, how As String
    a = Split(Command$ & "    ", " ")
    MdiStart "out/mr" & a(0) & ".txt", 7, a(2) = "trace"
    mNoFocus = True
    For seed = Val(a(0)) To Val(a(1))
        Rnd -1: Randomize seed
        how = Choose(Pick(4) + 1, "500,400", "640,480", "400,300", "300,500") & "," & Choose(Pick(4) + 1, "a", "sa", "s", "sae")
        s = "": n = 0
        For i = 1 To 8 + Pick(18)
            k = Pick(n + 1)
            If n < 2 Then k = 99
            If n < 11 And (k = 99 Or Pick(6) = 0) Then
                s = s & " new:" & Choose(Pick(8) + 1, "10CF0000", "10CF0000", "10CF0000", "00CF0000", "10C80000", "00CA0000", "10CE0000", "10000000") & ":" & Chr$(97 + n)
                If Pick(4) = 0 Then s = s & ":" & Place(400) & "," & Place(300) & "," & Pick(300) + 50 & "," & Pick(300) + 30
                n = n + 1
            Else
                k = Pick(n) + 1
                Select Case Pick(34)
                Case 0, 1: s = s & " act:" & k
                Case 2, 3: s = s & " next"
                Case 4: s = s & " prev"
                Case 5: s = s & " del:" & k
                Case 6, 7: s = s & " sw:" & k & ":3"
                Case 8, 9: s = s & " sw:" & k & ":6"
                Case 10, 11: s = s & " sw:" & k & ":9"
                Case 12: s = s & " sw:" & k & ":0"
                Case 13, 14: s = s & " sw:" & k & ":5"
                Case 15: s = s & " sys:" & k & ":" & Choose(Pick(6) + 1, "F020", "F030", "F120", "F040", "F050", "F060")
                Case 16: s = s & " cmd:" & Choose(Pick(5) + 1, "F020", "F120", "F060", "E000", "E001")
                Case 17, 18: s = s & " tile:" & Pick(2)
                Case 19: s = s & " casc:0"
                Case 20: s = s & " arr"
                Case 21, 22: s = s & " pos:" & k & ":" & Place(400) & "," & Place(300) & "," & Pick(300) + 60 & "," & Pick(300) + 40
                Case 23: s = s & " text:" & k & ":" & Choose(Pick(3) + 1, "Neu", "Other_text", "")
                Case 24: s = s & " ftext:New_title" & i
                Case 25: s = s & " size:" & 300 + Pick(400) & "," & 200 + Pick(400)
                Case 26: s = s & " menu:" & Pick(3) * 2
                Case 27: s = s & " refresh"
                Case 28: s = s & " scroll:" & 276 + Pick(2) & ":" & Pick(4)
                Case 29: s = s & " key:" & Choose(Pick(3) + 1, "9:", "117:s", "115:")
                Case 30: s = s & " click:" & Pick(400) & "," & Pick(300)
                Case 31: s = s & " on:" & k & ":" & IIf(seed Mod 5 = 0, Pick(2), 1)
                Case 32: s = s & " top:" & k
                Case 33: s = s & " next:" & k
                End Select
            End If
        Next
        MdiBench.Compare CStr(seed), how, Mid$(s, 2)
    Next
    MdiEnd
End Sub
