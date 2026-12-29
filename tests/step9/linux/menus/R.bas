Attribute VB_Name = "R"
' R.exe first last [trace] : random menus and random scripts, one for each seed
Option Explicit
Option Console
Private mSeed As Long
Private mColumns As Boolean

Private Function Pick(ByVal N As Long) As Long
    mSeed = (mSeed * 1103515^ + 12345) And &H7FFFFFFF
    Pick = (mSeed \ 65536) Mod N
End Function

Private Function OneOf(ByVal List As String) As String
    Dim a() As String
    a = Split(List, " ")
    OneOf = a(Pick(UBound(a) + 1))
End Function

Private Function Menu1(ByVal Name As String, ByVal Unders As String) As String
    Dim n As Long, i As Long, s As String, fl As String, bar As Boolean, hasDef As Boolean
    bar = (Name = "bar")
    n = 1 + Pick(8)
    s = Name & "="
    For i = 1 To n
        If i > 1 Then s = s & "|"
        fl = ""
        If Pick(6) = 0 And Not bar Then
            s = s & "-"
        Else
            s = s & OneOf("&Open &Save E&xit &File &Edit S&how Print &All Go Last &Find Long&er Some")
            If Pick(4) = 0 And Not bar Then s = s & "^" & OneOf("Ctrl+O F5 Shift+Del Del")
            If Pick(5) = 0 Then fl = fl & "g"
            If Pick(5) = 0 Then fl = fl & "c"
            If Pick(8) = 0 Then fl = fl & "r"
            If Pick(9) = 0 And Not hasDef Then fl = fl & "d": hasDef = True
            If Unders <> "" And (Pick(3) = 0 Or bar And Pick(5) > 0) Then fl = fl & ">" & OneOf(Unders)
        End If
        If mColumns Then If Pick(9) = 0 And i > 1 And Not bar Then fl = OneOf("b n") & fl
        If fl <> "" Then s = s & "~" & fl
    Next
    Menu1 = s & vbLf
End Function

Private Function Spot(ByVal Bar As Boolean) As String
    Select Case Pick(8)
    Case 0: Spot = "mv:" & 90 + Pick(420) & "," & 100 + Pick(330)
    Case 1, 2, 3: Spot = "mv:" & IIf(Bar, "bar", "C") & "." & Pick(8)
    Case Else: Spot = "mv:" & OneOf("A B C D") & "." & Pick(8)
    End Select
End Function

Sub Main()
    Dim a() As String, s As Long, m As String, how As String, t As String, n As Long, i As Long, bar As Boolean, down As Long, place As String
    a = Split(Command$ & "  ", " ")
    MenuStart "out/r" & a(0) & ".txt", 0
    mTrace = Len(a(2)) > 0
    For s = Val(a(0)) To Val(a(1))
        mSeed = s * 7919 + 13
        For i = 1 To 5: n = Pick(9): Next
        m = Menu1("D", "") & Menu1("A", "D") & Menu1("B", "D A") & Menu1("C", "A B")
        bar = Pick(2) = 0
        down = 0: t = "": place = ""
        If Pick(5) = 0 Then place = 1500 + Pick(400) & "," & 700 + Pick(300) & "," & 150 + Pick(300) & ",200"
        If bar Then
            m = m & Menu1("bar", "A B C")
            how = "keys": t = "f10"
        Else
            how = IIf(Pick(6) = 0, "trackl ", "track ") & 20 + Pick(1890) & "," & 20 + Pick(1050) & "," & 256 + 2 * Pick(2) + 4 * Pick(3) + 16 * Pick(3) + IIf(Pick(6) = 0, 128, 0) & " " & OneOf("A B C")
        End If
        n = 3 + Pick(14)
        For i = 1 To n
            If t <> "" Then t = t & " "
            Select Case Pick(26)
            Case 0 To 3: t = t & "dn"
            Case 4, 5: t = t & "up"
            Case 6, 7: t = t & "lf"
            Case 8 To 10: t = t & "rt"
            Case 11: t = t & "esc"
            Case 12, 13: t = t & OneOf("'o 's 'x 'f 'e 'h 'a 'g 'l 'q")
            Case 14: t = t & OneOf("ent home end pgdn tab f1")
            Case 15 To 19: t = t & Spot(bar)
            Case 20 To 23
                If down = 1 Then
                    t = t & "lu": down = 0
                ElseIf down = 2 Then
                    t = t & "ru": down = 0
                ElseIf Pick(8) = 0 Then
                    t = t & "rd": down = 2
                ElseIf Pick(7) = 0 Then
                    t = t & "ld lu ldd lu": down = 0
                Else
                    t = t & "ld": down = 1
                End If
            Case Else: If Pick(2) = 0 Then t = t & "w:" & OneOf("500 900") Else t = t & "dn"
            End Select
        Next
        If place = "" Then place = "100,100,400,300"
        If Not MenuBench.Compare(CStr(s), m, how, t, place) Then MenuBench.Say Replace(m, vbLf, " / "): MenuBench.Say "place " & place
    Next
    MenuEnd
End Sub
