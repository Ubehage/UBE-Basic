Attribute VB_Name = "ListFuzz"
' Random lines for ListBench.
Option Explicit

Private L() As String
Private N As Long
Private S As Long                ' the style

Private Sub Add(ByVal Text As String)
    If N > UBound(L) Then ReDim Preserve L(0 To N * 2)
    L(N) = Text: N = N + 1
End Sub

' A message with a text; where the items are none, with a number.
Private Sub AddText(ByVal Msg As Long, ByVal W As Long, ByVal Text As String)
    If (S And &H30) <> 0 And (S And IIf(Msg < 384, &H200, &H40)) = 0 Then Add "M " & Msg & " " & W & " " & (Len(Text) + Rand(5)) Else Add "M " & Msg & " " & W & " 0;" & Text
End Sub

' (after letters were typed in a sorted list, Windows also draws the line for the next letter in an empty text)
Private Function NewText() As String
    NewText = RandText()
    If NewText = "" And (S And &H80A) = 2 Then NewText = "a"
End Function

Private Function Idx() As Long
    Select Case Rand(10)
    Case 0: Idx = -1
    Case 1: Idx = Rand(60)
    Case Else: Idx = Rand(12)
    End Select
End Function

' Level: 1 messages, 2 keys, 4 the mouse, 8 sizes and looks. Styles: extra bits always set. A list box.
Private Sub ListLines(ByVal Steps As Long, ByVal Level As Long, ByVal Fixed As Long)
    Dim i As Long, ex As Long, m As Long, owner As Boolean, draws As Long
    N = 0: ReDim L(0 To Steps + 60)
    s = Pick(0, 1, 1, 1) Or Pick(0, 2) Or Pick(0, 0, 8, &H800, &H800) Or Pick(0, 256) Or Pick(0, &H800000) Or Pick(0, &H200000, &H200000) Or Pick(0, 0, 0, &H1000) Or Pick(0, 0, &H80)
    If Rand(4) = 0 Then s = (s And Not &H200000) Or &H200
    If Rand(3) = 0 Then s = s Or &H100000
    If Rand(6) = 0 Then s = s Or &H400
    If (Level And 16) <> 0 And Rand(2) = 0 Then
        If Rand(3) = 0 And (s And &H200) = 0 Then s = s Or &H20 Else s = s Or &H10
        If Rand(3) > 0 Then s = s Or &H40
        m = 16 Or Pick(0, 32): draws = 0
    End If
    s = s Or Fixed
    ex = Pick(0, 512)
    m = m Or Pick(0, 0, 1, 2) Or Pick(0, 4)
    Add "N " & s & " " & ex & " " & (60 + Rand(120)) & " " & (60 + Rand(90)) & " " & m & " 0 " & draws
    If Rand(8) > 0 Then Add "f 1 0"
    If (S And &H200) <> 0 Then Add "J 405 " & (10 + Rand(30)) & " 0"
    For i = 0 To Rand(40): AddText 384, 0, NewText(): Next
    For i = 1 To Steps
        Select Case Rand(4)
        Case 0: Contents
        Case 1: If (Level And 2) <> 0 Then Keys Else Contents
        Case 2: If (Level And 4) <> 0 Then Mouse Else Contents
        Case 3: If (Level And 8) <> 0 Then Looks Else Contents
        End Select
    Next
    Add "X"
End Sub

' Lines for a combo box. Level: 1 messages, 2 keys, 4 the mouse, 8 sizes and looks, 16 drawn by the parent.
Private Sub ComboLines(ByVal Steps As Long, ByVal Level As Long, ByVal Fixed As Long)
    Dim i As Long, m As Long
    N = 0: ReDim L(0 To Steps * 3 + 60)
    S = Pick(1, 2, 2, 3, 3) Or Pick(0, &H200000, &H200000) Or Pick(0, &H40, &H40) Or Pick(0, &H100) Or Pick(0, 0, &H400) Or Pick(0, 0, 0, &H800)
    If (Level And 16) <> 0 And Rand(2) = 0 Then S = S Or Pick(&H10, &H10, &H20) Or Pick(0, &H200, &H200): m = 16 Or Pick(0, 32)
    If Fixed > 0 Then S = Fixed
    m = m Or Pick(0, 0, 1, 2)
    Add "N " & S & " 0 " & (60 + Rand(120)) & " " & (60 + Rand(90)) & " " & m & " 1 0"
    If Rand(8) > 0 Then Add "f 1 0"
    For i = 0 To Rand(12): AddText &H143, 0, NewText(): Next
    For i = 1 To Steps
        Select Case Rand(4)
        Case 0: ComboContents
        Case 1: If (Level And 2) <> 0 Then ComboKeys Else ComboContents
        Case 2: If (Level And 4) <> 0 Then ComboMouse Else ComboContents
        Case 3: If (Level And 8) <> 0 Then ComboLooks Else ComboContents
        End Select
    Next
    Add "X"
End Sub

Private Sub ComboContents()
    Select Case Rand(24)
    Case 0, 1: AddText &H143, 0, NewText()
    Case 2: AddText &H14A, Idx(), NewText()
    Case 3, 4: Add "M 324 " & Idx() & " 0"
    Case 5: If Rand(6) = 0 Then Add "M 331 0 0"
    Case 6, 7, 8: Add "M 334 " & Idx() & " 0"
    Case 9: Add "G 328 " & Idx()
    Case 10: Add "M 329 " & Idx() & " 0"
    Case 11: AddText &H14C, Idx(), Strings.Left$(NewText(), 1 + Rand(3))
    Case 12, 13: AddText &H14D, Idx(), Strings.Left$(NewText(), 1 + Rand(3))
    Case 14: AddText &H158, Idx(), NewText()
    Case 15: Add "M 348 " & Idx() & " 0"
    Case 16, 17: Add "M 12 0 0;" & RandText()
    Case 18, 19, 20: Add "M 335 " & Rand(2) & " 0"
    Case 21: Add "M 322 0 " & Rand(5) + 65536 * Rand(9)
    Case 22: If (S And &H30) = 0 Or (S And &H200) <> 0 Then Add "M 14 0 0"
    Case 23: Add "M 336 " & Idx() & " 0"
    End Select
End Sub

Private Sub ComboLooks()
    Select Case Rand(10)
    Case 0, 1: Add "Z " & (60 + Rand(120)) & " " & (60 + Rand(100))
    Case 2: Add "E " & Rand(2)
    Case 3, 4: Add "F " & Rand(2)
    Case 5: If (S And 3) <> 1 Then Add "M 339 -1 " & (18 + Rand(12))
    Case 6: If (S And 3) <> 1 Then Add "M 339 0 " & (14 + Rand(12))
    Case 7: Add "P 0 514 0 0 0": Add "M 352 " & Rand(200) & " 0"
    Case 8: If (S And 3) <> 1 Then Add "f " & Rand(2) & " 1"
    Case 9: Add "M 341 " & Rand(2) & " 0"
    End Select
End Sub

Private Sub ComboKeys()
    Dim k As Long
    Select Case Rand(6)
    Case 0, 1: k = Pick(97, 98, 99, 101, 122, 91, 49): Add "K " & Asc(UCase$(Chr$(k))) & " " & k & " 0"
    Case 2: Add Pick("K 13 13 0", "K 27 27 0", "K 115 0 0", "K 8 8 0")
    Case 3: Add "K " & Pick(38, 40) & " 0 4"
    Case Else: Add "K " & Pick(33, 34, 35, 36, 38, 40, 38, 40) & " 0 0"
    End Select
    If Rand(12) = 0 Then Add "F 1"
End Sub

Private Sub ComboMouse()
    Dim part As Long, i As Long, x As Long, y As Long
    x = Rand(190) - 10: y = Rand(110) - 10
    Select Case Rand(6)
    Case 0, 1
        Add "P 0 513 0 " & x & " " & Rand(20): Add "P 0 514 0 " & x & " " & Rand(20)
    Case 2: Add "P 2 512 0 " & x & " " & y
    Case 3
        Add "P 2 513 0 " & x & " " & y
        For i = 1 To Rand(3): Add "P 2 512 0 " & (Rand(190) - 10) & " " & (Rand(110) - 10): Next
        If Rand(2) = 0 Then x = Rand(100): y = Rand(50)
        Add "P 2 514 0 " & x & " " & y
    Case 4                                         ' held on the button and into the list
        Add "P 0 513 0 " & x & " " & Rand(20)
        For i = 1 To Rand(3): Add "P 2 512 0 " & (Rand(190) - 10) & " " & (Rand(110) - 10): Next
        Add "P 2 514 0 " & x & " " & y
    Case 5: Add "M 522 " & Pick(120, -120, 240, -240, 80, -40) * 65536 & " 0"
    End Select
End Sub

Private Sub Contents()
    Select Case Rand(30)
    Case 0, 1: AddText 384, 0, NewText()
    Case 2, 3: AddText 385, Idx(), NewText()
    Case 4, 5: Add "M 386 " & Idx() & " 0"
    Case 6: Add "M 387 " & Idx() & " " & Idx()
    Case 7: If Rand(8) = 0 Then Add "M 388 0 0"
    Case 8, 9: Add "M 389 " & Rand(2) & " " & Idx()
    Case 10, 11: Add "M 390 " & Idx() & " 0"
    Case 12: Add "M 391 " & Idx() & " 0"
    Case 13: Add "G 393 " & Idx()
    Case 14: Add "M 394 " & Idx() & " 0"
    Case 15: AddText 396, Idx(), Strings.Left$(NewText(), 1 + Rand(3))
    Case 16: AddText 399, Idx(), Strings.Left$(NewText(), 1 + Rand(3))
    Case 17: AddText 418, Idx(), NewText()
    Case 18, 19: Add "M 407 " & Idx() & " 0"
    Case 20: Add "R " & IIf((S And &H20) <> 0, Rand(12), Idx())
    Case 21: Add "M 409 " & Idx() & " 0"
    Case 22: Add "M 410 " & Idx() & " " & Rand(1000)
    Case 23: Add "M 411 " & Rand(2) & " " & (Rand(15) + 65536 * Rand(15))
    Case 24: Add "M 412 " & Idx() & " 0"
    Case 25, 26: Add "Q " & Idx() & " " & Rand(2)
    Case 27: Add "M 425 0 " & ((Rand(200) - 20) And 65535) + 65536^ * ((Rand(200) - 20) And 65535)
    Case 28: Add Pick("M 400 0 0", "M 135 0 0", "t", "t 10", "t 30 50", "t 5 20 70"): If (S And &H20) <> 0 Then Add "J 416 " & Rand(9) & " " & (12 + Rand(12))
    Case 29: Add "M 417 " & IIf((S And &H20) <> 0, Rand(12), Idx()) & " 0"
    End Select
End Sub

Private Sub Looks()
    Select Case Rand(14)
    Case 0, 1: Add "Z " & (60 + Rand(120)) & " " & (60 + Rand(100))
    Case 2: Add "E " & Rand(2)
    Case 3, 4: Add "V 1": Add "F " & Rand(2)
    Case 5: Add "M 11 " & Rand(2) & " 0"
    Case 6: Add "M 404 " & Rand(300) & " 0"
    Case 7: If (S And &H200) <> 0 Then Add "J 405 " & (10 + Rand(30)) & " 0"
    Case 8: If Rand(3) = 0 Then Add "J 416 0 " & (16 + Rand(12))
    Case 9: Add "f " & Rand(2) & " 1"
    Case 10: Add "F 0": Add "V " & IIf((S And &H200) <> 0, 1, Rand(2))
    Case 11: Add "M 277 " & Pick(0, 1, 2, 3, 4 + 65536 * Rand(20), 5 + 65536 * Rand(20), 6, 7, 8) & " 0"
    Case 12: Add "M 276 " & Pick(0, 1, 2, 3, 4 + 65536 * Rand(20), 5 + 65536 * Rand(20), 6, 7, 8) & " 0"
    Case 13: Add "M 522 " & Pick(120, -120, 240, 80, -40) * 65536 & " 0"
    End Select
End Sub

Private Sub Keys()
    Dim s As Long, k As Long
    s = Pick(0, 0, 0, 1, 2, 3)
    Select Case Rand(6)
    Case 0: k = Pick(97, 98, 99, 101, 122, 91, 49): Add "K " & Asc(UCase$(Chr$(k))) & " " & k & " " & (s And 1)
    Case 1: Add "K 32 32 " & s
    Case 2: Add "K " & Pick(119, 191, 220, 13, 27, 9, 115, 113) & " 0 " & s
    Case Else: Add "K " & Pick(33, 34, 35, 36, 37, 38, 39, 40, 38, 40) & " 0 " & s
    End Select
    Add "W"
    If Rand(20) = 0 Then Add "V 1": Add "F 1"
End Sub

Private Sub Mouse()
    Dim k As Long, x As Long, y As Long, i As Long
    k = Pick(0, 0, 1, 2, 3)
    x = Rand(170) + ((S And &H200) = 0) * 20: y = Rand(150) - 20
    Select Case Rand(6)
    Case 0, 1, 2
        If x < 0 Then x = 5
        If y < 0 Then y = 7
        Add "P 0 513 " & k & " " & x & " " & y
        For i = 1 To Rand(4): Add "P 0 512 " & k & " " & (Rand(170) + ((S And &H200) = 0) * 20) & " " & (Rand(150) - 20)
        Next
        If Rand(10) = 0 Then Add Pick("F 0", "E 0", "K 40 0 0", "K 65 97 0", "M 31 0 0")
        Add "P 0 514 " & k & " " & IIf(Rand(2) = 0, x, Rand(150) - 10) & " " & IIf(Rand(2) = 0, y, Rand(150) - 10)
    Case 3
        x = Abs(x): y = Abs(y)
        For i = 0 To 3: Add "P 0 " & Choose(i + 1, 513, 514, 515, 514) & " " & k & " " & x & " " & y: Next
    Case 4: Add "P 0 512 " & k & " " & x & " " & y
    Case 5: Add "P 0 514 " & k & " " & x & " " & y
    End Select
End Sub

' Command: "list from to steps level fixed" or "file name [picture]".
Public Sub ListFuzzRun(ByVal Command As String)
    Dim p() As String, i As Long, bad As Long, start As Double, s As String, a() As String, b() As String, limit As Long, bad2 As Long
    p = Split(Command, " ")
    s = "fuzz": If UBound(p) > 5 Then s = p(6)
    limit = 240: If UBound(p) > 6 Then limit = CLng(p(7))
    BenchStart "temp/lx/lists/out/" & s & ".txt"
    LbStart
    Register "UBE.ListBox", AddressOf ListBoxes.ListProc
    Register "UBE.ComboLBox", AddressOf ListBoxes.ListProc
    Register "UBE.ComboBox", AddressOf ComboBoxes.ComboProc
    Register "UBE.Edit", AddressOf EditBox.EditProc
    EditBox.EditPretend = True
    If InStr(Command, " ownedit") > 0 Then ComboBoxes.ComboEditClass = "UBE.Edit"
    ComboBoxes.ComboListClass = "UBE.ComboLBox"
    If p(0) = "big" Then LbBig CLng(p(1)), CLng(p(2)): BenchEnd: Exit Sub
    If p(0) = "perf" Then LbPerf CLng(p(1)), CLng(p(2)): BenchEnd: Exit Sub
    If p(0) = "chars" Then CharProbe: BenchEnd: Exit Sub
    If p(0) = "file" Then
        N = 0: ReDim L(0 To 5000)
        Open p(1) For Input As #3
        Do While Not EOF(3)
            Line Input #3, s
            If LTrim$(s) <> "" Then Add LTrim$(s)
        Loop
        Close #3
        ReDim a(0 To N): ReDim b(0 To N)
        LbRun 0, L, N, a: LbRun 1, L, N, b
        For i = 0 To N - 1
            Say L(i)
            If a(i) = b(i) Then Say "      " & a(i) Else Say "    W " & a(i): Say "    o " & b(i)
        Next
        If UBound(p) > 1 Then LbPicture L, N, p(2)
    Else
        start = Timer
        For i = CLng(p(1)) To CLng(p(2))
            Seed i
            If p(0) = "list" Then ListLines CLng(p(3)), CLng(p(4)), CLng(p(5)) Else ComboLines CLng(p(3)), CLng(p(4)), CLng(p(5))
            Open "temp/lx/lists/out/" & s & "-last.txt" For Output As #4
            For bad2 = 0 To N - 1: Print #4, L(bad2): Next
            Close #4
            If Not LbCompare(L, N, "seed " & i) Then bad = bad + 1: If bad >= 3 Then Exit For
            If Timer - start > limit Or Timer < start Then Exit For
        Next
        Say "sequences " & p(1) & " to " & i & ", " & bad & " failed"
    End If
    BenchEnd
End Sub

Private Declare Function IsCharAlphaNumericW Lib "user32" (ByVal C As Integer) As Long

Public Sub CharProbe()
    Dim h As LongLong, c As Long, s As String, r As Long, plain As Long, n1 As Long, n2 As Long, n3 As Long, n4 As Long, w As Integer, a As Boolean, b As Boolean
    h = Win32.CreateWindowExW(0, StrPtr("LISTBOX"), 0, &H50000002, 0, 0, 100, 100, LbHost, 1, SysInstance(), 0)
    For c = 1 To 65535
        s = ChrW$(c)
        Win32.SendMessageW h, &H184, 0, 0
        Win32.SendMessageW h, &H180, 0, StrPtr(s)
        r = Win32.SendMessageW(h, &H180, 0, StrPtr("["))
        plain = StrComp("[", s, vbTextCompare)
        If plain > 0 Then n1 = n1 + 1
        w = MemInteger(StrPtr(s))
        a = StrComp(s, "0", vbTextCompare) >= 0
        ' where the plain order says "[" is not above it, but the list puts it below
        If plain <= 0 Then
            b = r = 1
            If b Then n2 = n2 + 1
            If b <> a Then n3 = n3 + 1: If n3 < 60 Then Say Hex$(c) & " list " & b & " alnum " & a & " plain " & plain
        ElseIf r <> 1 Then
            n4 = n4 + 1: Say "odd " & Hex$(c)
        End If
    Next
    Say "plain above " & n1 & " special " & n2 & " differs from alnum " & n3 & " odd " & n4
End Sub
