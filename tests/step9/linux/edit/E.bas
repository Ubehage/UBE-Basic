Attribute VB_Name = "E"
Option Explicit
' E show script [pic] [scr]      what Windows' control does
' E cmp script [pic] [scr]       both, step for step
' E fuzz seed count steps kinds  random scripts (kinds: letters, see Generate), the first differences made short
Private mLines() As String
Private mCount As Long
Private mWhere As Long                  ' the step that differs
Private mTheirs As String
Private mOurs As String
Private mFocus As Boolean
Private mShots As Long
Private mLocked As Boolean             ' read-only: no undo, which does strange things in Windows
Private mNote As Boolean               ' keeps the script in out/last.txt, for when the program ends by itself

Sub Main()
    Dim a() As String
    a = Split(Command$, " ")
    PlayStart
    mNote = InStr(Command$, " note") > 0
    PlayPrint = InStr(Command$, " pic") > 0: PlayScreen = InStr(Command$, " scr") > 0
    ReDim mLines(0 To 9999)
    Select Case a(0)
    Case "show": ReadScript a(1): ShowIt
    Case "cmp"
        ReadScript a(1)
        If Same(mLines, mCount) Then Console.WriteLine mCount & " steps, all the same" Else Report
    Case "fuzz": Fuzz a(1), a(2), a(3), a(4)
    End Select
    Open "temp/lx/edit/out/shots.txt" For Output As #1
    Print #1, mShots
    Close #1
End Sub

Private Sub ReadScript(ByVal File As String)
    Dim s As String
    Open File For Input As #1
    Do Until EOF(1)
        Line Input #1, s
        If s <> "" And Left$(s, 1) <> "#" Then mLines(mCount) = s: mCount = mCount + 1
    Loop
    Close #1
End Sub

Private Sub ShowIt()
    Dim i As Long, s As String, old As String
    For i = 0 To mCount - 1
        s = PlayStep(IIf(InStr(Command$, " ours") > 0, "UBE.Edit", "EDIT"), mLines(i))
        Console.WriteLine mLines(i) & "  ->  " & Changed(old, s)
        old = s
        If PlayScreen Then PictureSave "temp/lx/edit/out/scr" & i & ".bmp"
    Next
End Sub

Private Function Same(ByRef Lines() As String, ByVal N As Long) As Boolean
    Dim them() As String, i As Long, s As String
    ReDim them(0 To N)
    If mNote Then
        Open "temp/lx/edit/out/last.txt" For Output As #2
        For i = 0 To N - 1: Print #2, Lines(i): Next
        Close #2
    End If
    For i = 0 To N - 1: them(i) = PlayStep("EDIT", Lines(i)): Next
    If mNote Then Note "both"
    For i = 0 To N - 1
        s = PlayStep("UBE.Edit", Lines(i))
        If s <> them(i) Then mWhere = i: mTheirs = them(i): mOurs = s: Exit Function
    Next
    Same = True
End Function

Private Sub Note(ByVal Line As String)
    Open "temp/lx/edit/out/last.txt" For Append As #2
    Print #2, "# " & Line
    Close #2
End Sub

Private Sub Report()
    Dim i As Long
    Console.WriteLine "---- differs at step " & mWhere
    For i = 0 To mWhere: Console.WriteLine mLines(i): Next
    If PlayPrint Then
        For i = 0 To mWhere: PlayStep "EDIT", mLines(i): Next
        Picture PlayScreen: PictureSave "temp/lx/edit/out/d" & mShots & "a.bmp"
        For i = 0 To mWhere: PlayStep "UBE.Edit", mLines(i): Next
        Picture PlayScreen: PictureSave "temp/lx/edit/out/d" & mShots & "b.bmp"
        mShots = mShots + 1
    End If
    Console.WriteLine "  Windows: " & Changed(mOurs, mTheirs)
    Console.WriteLine "  ours:    " & Changed(mTheirs, mOurs)
End Sub

' What of the state is not as before.
Private Function Changed(ByVal Before As String, ByVal After As String) As String
    Dim a() As String, b() As String, i As Long
    a = Cut(Before): b = Cut(After)
    For i = 0 To UBound(b)
        If i > UBound(a) Then
            Changed = Changed & b(i) & " "
        ElseIf a(i) <> b(i) Or i = 0 Or (Left$(b(i), 5) = "told " And Len(b(i)) > 5) Then
            Changed = Changed & b(i) & " "
        End If
    Next
End Function

Private Function Cut(ByVal s As String) As String()
    Dim n As Variant
    For Each n In Array("sel", "len", "lines", "first", "mod", "undo", "told", "V", "H", "caret", "fmt", "client", "margins", "style", "pic", "scr", "zero", "starts", "text", "limit")
        s = Replace$(s, " " & n & " ", ChrW$(1) & n & " ", , 1)
        s = Replace$(s, " " & n & ChrW$(1), ChrW$(1) & n & ChrW$(1), , 1)
    Next
    Cut = Split(s, ChrW$(1))
End Function

Private Sub Fuzz(ByVal Seed As Long, ByVal Count As Long, ByVal Steps As Long, ByVal Kinds As String)
    Dim k As Long, bad As Long, done As Long
    For k = Seed To Seed + Count - 1
        Rnd -1: Randomize k
        Generate Steps, Kinds
        done = done + mCount
        If Not Same(mLines, mCount) Then
            bad = bad + 1
            If bad <= 3 Then
                mCount = mWhere + 1
                Shorten
                Console.WriteLine "seed " & k
                Report
            End If
            If bad = 20 Then Exit For
        End If
    Next
    Console.WriteLine done & " steps in " & (k - Seed) & " scripts, " & bad & " scripts differ"
End Sub

' Leaves out what is not needed for the difference.
Private Sub Shorten()
    Dim i As Long, size As Long, some() As String, n As Long, j As Long, less As Boolean
    size = mCount \ 2
    Do While size >= 1
        less = False
        i = mCount - size
        Do While i >= 1
            some = mLines
            n = 0
            For j = 0 To mCount - 1
                If j < i Or j >= i + size Then some(n) = mLines(j): n = n + 1
            Next
            If Valid(some, n) Then If Not Same(some, n) Then mLines = some: mCount = mWhere + 1: less = True: If i > mCount Then i = mCount
            i = i - size
        Loop
        If Not less Or size > 1 Then size = size \ 2
    Loop
    If Same(mLines, mCount) Then Console.WriteLine "(not repeatable)"
End Sub

' The mouse goes down before it moves and up.
Private Function Valid(ByRef Lines() As String, ByVal N As Long) As Boolean
    Dim i As Long, k As String
    For i = 0 To N - 1
        k = Left$(Lines(i), 6)
        If k = "m 203 " Then If Left$(Lines(i - 1), 6) <> "m 202 " Then Exit Function
        If k = "m 200 " Or k = "m 202 " Then If Left$(Lines(i - 1), 4) <> "m 20" Then Exit Function
        If i > 0 Then If Left$(k, 4) <> "m 20" And InStr("m 201 m 200 m 203 ", Left$(Lines(i - 1), 6)) > 0 Then Exit Function
    Next
    Valid = True
End Function

Private Function Pick(ByVal N As Long) As Long
    Pick = Int(Rnd * N)
End Function

Private Function OneOf(ByVal List As String) As String
    Dim a() As String
    a = Split(List, "|")
    OneOf = a(Pick(UBound(a) + 1))
End Function

Private Function SomeText(ByVal N As Long, ByVal Multi As Boolean, ByVal Odd As Boolean) As String
    Dim i As Long
    For i = 1 To N
        If Multi And Pick(6) = 0 Then
            SomeText = SomeText & "\r\n"
        ElseIf Odd And Pick(8) = 0 Then
            SomeText = SomeText & OneOf("\u00A0|\u00E9|\t\t|\u2014|\u2026|\u201C|\u00BF|\u20AC|\u00AD")
        Else
            SomeText = SomeText & OneOf(" |  |a|bc|def|hello|World|fjord|W|iii|mmmm|x-y|1,234|(a)|five.|\t|      |VAV|abcdefghijklmnopqrst|To")
            If Pick(2) = 0 Then SomeText = SomeText & " "
        End If
    Next
End Function

' Kinds: s single line, m several, w wrapped only, h not wrapped only, a other alignments, p password, n no typing, t only typing and keys, o odd characters, k mouse, z sizes and fonts
Private Sub Generate(ByVal Steps As Long, ByVal Kinds As String)
    Dim style As Long, multi As Boolean, i As Long, s As String, odd As Boolean, ex As Long, wide As Long, high As Long, fnt As Long
    multi = InStr(Kinds, "m") > 0
    If multi And InStr(Kinds, "s") > 0 Then multi = Pick(2) = 0
    odd = InStr(Kinds, "o") > 0
    style = &HC0
    If multi Then
        style = style Or 4
        i = Pick(4)
        If InStr(Kinds, "w") > 0 Then i = i And 2
        If InStr(Kinds, "h") > 0 Then i = i Or 1
        If i And 1 Then style = style Or &H100000 Else style = style And Not 128
        If i And 2 Then style = style Or &H200000
    End If
    If InStr(Kinds, "a") > 0 Then style = style Or Pick(3)
    If Pick(2) = 0 Then style = style Or 256
    If InStr(Kinds, "p") > 0 And Not multi And Pick(2) = 0 Then style = style Or 32
    If InStr(Kinds, "l") > 0 Then style = style Or CLng(OneOf("0|0|2048|8192|8|16"))
    If Pick(3) = 0 Then ex = 512 Else If Pick(2) = 0 Then style = style Or &H800000
    wide = 60 + Pick(140): high = IIf(PlayScreen, 22, 16) + Pick(24): If multi Then high = 50 + Pick(80)
    If InStr(Kinds, "u") > 0 Then fnt = Pick(6) + 1 Else fnt = Pick(2) * 3 + 1
    mLocked = (style And 2048) <> 0
    mCount = 0
    Add "make " & Hex$(style) & " " & Hex$(ex) & " " & wide & " " & high & " " & fnt & " " & SomeText(Pick(IIf(multi, 40, 12)), multi, odd) & IIf(multi, "z", "")
    Add "m C5 0 0"
    If InStr(Kinds, "c") > 0 Then Add "c " & Pick(2)
    If Pick(3) > 0 Then Margins 0, wide, high, multi
    If InStr(Kinds, "e") > 0 Then Add "d " & Pick(2)
    mFocus = False
    If Pick(3) > 0 Then Add "f 1"
    Do While mCount < Steps
        i = Pick(100)
        If InStr(Kinds, "n") > 0 And i < 50 Then i = 50 + Pick(50)
        If InStr(Kinds, "t") > 0 And i >= 80 Then i = Pick(80)
        Select Case i
        Case 0 To 19: Add "k " & 65 & " " & Asc(OneOf("a|b|W|i| | |m|.|-|)|x")) & " 0"
        Case 20 To 22: If multi Then Add "k 13 13 0" Else Add "k 32 32 0"
        Case 23 To 25: If multi Then Add "k 9 9 0" Else Add "k 32 32 0"
        Case 26 To 34: Add "k 8 8 0"
        Case 35 To 41: Add "k 46 0 0"
        Case 42: Add "k 90 26 2"
        Case 43: Add "m C7 0 0"
        Case 44: Add "k 46 0 2"
        Case 45 To 47: If InStr(Kinds, "q") > 0 Then Add "m C5 " & Pick(60) & " 0" Else Add "t C2 " & Pick(2) & " " & SomeText(Pick(4), multi, odd)
        Case 48: Add "m 303 0 0"
        Case 49: Add "t C 0 " & SomeText(Pick(IIf(multi, 40, 12)), multi, odd) & IIf(multi, "z", "")
        Case 50 To 56: Add "k 39 0 " & Pick(4)
        Case 57 To 63: Add "k 37 0 " & Pick(4)
        Case 64 To 67: Add "k 38 0 " & Pick(2)
        Case 68 To 71: Add "k 40 0 " & Pick(2)
        Case 72, 73: Add "k 35 0 " & Pick(4)
        Case 74, 75: Add "k 36 0 " & Pick(4)
        Case 76, 77: Add "k 34 0 " & Pick(4)
        Case 78, 79: Add "k 33 0 " & Pick(4)
        Case 80, 81: Add "b " & Pick(80) & " " & Pick(80)
        Case 82: If InStr(Kinds, "l") > 0 And Not multi Then Add OneOf("m CC 0 0|m CC 65 0") Else Add "m C6 0 0"
        Case 83: Add "m B1 " & OneOf("0 -1|-1 0|-1 5|0 0|5 5000")
        Case 84: If InStr(Kinds, "l") > 0 Then Add OneOf("m CF 1 0|m CF 0 0|m B9 0 0|m CD 0 0") Else Add "m B7 0 0"
        Case 85: If multi And Pick(2) = 0 Then Add OneOf("m 20A 7864320 0|m 20A 4287102976 0|m 20E 7864320 0|k 9 0 2") Else Add "f " & Pick(2)
        Case 86: If multi Then Add "m 115 " & Pick(4) & " 0" Else Add "f 1"
        Case 87: If multi Then Add "m 114 " & Pick(4) & " 0" Else Add "f 1"
        Case 88: If multi Then Add "m " & OneOf("114|115") & " " & (Pick(12) * 65536 + 4 + Pick(2)) & " 0"
        Case 89: If multi Then Add "m B5 " & Pick(4) & " 0"
        Case 90: If multi Then Add "m B6 " & (Pick(9) - 4) & " " & (Pick(9) - 4)
        Case 91: Add "m C1 " & (Pick(60) - 1) & " 0"
        Case 92: Add "m C9 " & (Pick(60) - 1) & " 0"
        Case 93: Add "m D6 " & Pick(60) & " 0"
        Case 94: Add "m D7 0 " & (Pick(high) * 65536 + Pick(wide))
        Case 94 To 97: If InStr(Kinds, "k") > 0 Then Mouse wide, high
        Case 98: If InStr(Kinds, "z") > 0 Then Add "s " & (40 + Pick(160)) & " " & (IIf(multi, 50, 16) + Pick(60))
        Case 99
            If InStr(Kinds, "z") > 0 Then
                If Pick(2) = 0 Or multi Then Add "m 30 " & (Pick(2) * 3 + 1) & " 1" Else Margins Pick(9) * 65536 + Pick(9), wide, high, multi
            End If
        End Select
    Loop
End Sub

' (Rows that wrap are laid out for the new width first when the size changes.)
Private Sub Margins(ByVal Sides As Long, ByVal Wide As Long, ByVal High As Long, ByVal Multi As Boolean)
    Add "m D3 3 " & Sides
    If Multi Then Add "s " & (Wide + 3) & " " & (High + Pick(9))
End Sub

Private Sub Mouse(ByVal Wide As Long, ByVal High As Long)
    Dim i As Long, p As Long, k As String
    p = Pick(High) * 65536 + Pick(Wide)
    k = OneOf("1|1|1|5")
    Add "m 201 " & k & " " & p
    If Pick(3) = 0 Then
        Add "m 202 " & (k And 4) & " " & p: Add "m 203 " & k & " " & p
        If k = "5" Then Add "m 202 0 " & p: Exit Sub                     ' (dragging after a double click with Shift differs a little)
    End If
    For i = 1 To Pick(4)
        Add "m 200 1 " & ((Pick(High + 40) - 20 And 65535) * 65536^ + (Pick(Wide + 40) - 20 And 65535))
    Next
    Add "m 202 0 " & p
End Sub

Private Sub Add(ByVal Line As String)
    If Left$(Line, 5) = "m CF " Then mLocked = Mid$(Line, 6, 1) = "1"
    If (mLocked And (InStr("|m C7 0 0|k 90 26 2|", "|" & Line & "|") > 0)) Then Line = "m C6 0 0"
    If Left$(Line, 2) = "f " Then mFocus = Line = "f 1"
    If Left$(Line, 2) = "k " And Not mFocus Then Add "f 1"
    If Left$(Line, 5) = "m 201" Or Left$(Line, 5) = "m 203" Then mFocus = True
    mLines(mCount) = Line
    mCount = mCount + 1
End Sub
