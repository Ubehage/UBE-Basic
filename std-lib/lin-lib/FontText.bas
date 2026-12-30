Attribute VB_Name = "FontText"
' What characters need before a font can show them: which font stands in for one of Windows', marks, the order of Hebrew and Arabic, Arabic's forms.
Option Explicit

' What stands in for one of Windows' fonts when it is not there itself.
Public Type FontRule
    Strikes As Long              ' the number for StrikeText, 0: none
    Outline As Long              ' the number for OutlineText, 0: none
    Same As Boolean              ' Liberation's fonts have the same widths
    Codes As Long                ' the characters are pictures: 1 Symbol, 2 Wingdings, 3 Marlett
    Faces As String              ' the fonts to try, the best one first
End Type

Public Const MIRRORED As Long = &H40000000

Private Const SANS As String = "Liberation Sans,Arimo,Arial,Nimbus Sans,FreeSans,DejaVu Sans,Noto Sans"
Private Const SERIF As String = "Liberation Serif,Tinos,Times New Roman,Nimbus Roman,FreeSerif,DejaVu Serif,Noto Serif"
Private Const MONO As String = "Liberation Mono,Cousine,Courier New,Nimbus Mono PS,FreeMono,DejaVu Sans Mono,Noto Sans Mono"
Private Const HUMAN As String = "Noto Sans,Open Sans,DejaVu Sans,Liberation Sans"

Public Sub RuleOf(ByVal Name As String, ByRef R As FontRule)
    Select Case LCase$(Name)
    Case "ms sans serif", "helv", "ms shell dlg": R.Strikes = 1: R.Faces = SANS
    Case "ms serif", "tms rmn": R.Strikes = 2: R.Faces = SERIF
    Case "small fonts": R.Strikes = 3: R.Faces = SANS
    Case "courier": R.Strikes = 4: R.Faces = MONO
    Case "system": R.Strikes = 5: R.Faces = SANS
    Case "fixedsys": R.Strikes = 6: R.Faces = MONO
    Case "terminal": R.Strikes = 7: R.Faces = MONO
    Case "arial", "helvetica": R.Outline = 1: R.Same = True: R.Faces = SANS
    Case "times new roman", "times": R.Outline = 2: R.Same = True: R.Faces = SERIF
    Case "courier new": R.Outline = 3: R.Same = True: R.Faces = MONO
    Case "tahoma", "ms shell dlg 2": R.Outline = 4: R.Faces = "DejaVu Sans," & HUMAN
    Case "verdana": R.Outline = 5: R.Faces = "DejaVu Sans," & HUMAN
    Case "segoe ui": R.Outline = 6: R.Faces = HUMAN
    Case "microsoft sans serif": R.Outline = 7: R.Faces = SANS
    Case "georgia": R.Outline = 8: R.Faces = "DejaVu Serif," & SERIF
    Case "trebuchet ms": R.Outline = 9: R.Faces = HUMAN
    Case "comic sans ms": R.Outline = 10: R.Faces = "Comic Neue,Comic Relief," & HUMAN
    Case "calibri": R.Outline = 11: R.Faces = "Carlito," & HUMAN
    Case "consolas": R.Outline = 12: R.Faces = "DejaVu Sans Mono," & MONO
    Case "lucida console": R.Outline = 13: R.Faces = "DejaVu Sans Mono," & MONO
    Case "symbol": R.Codes = 1: R.Faces = "Standard Symbols PS,Symbol,Standard Symbols L"
    Case "wingdings": R.Codes = 2: R.Faces = "DejaVu Sans,Noto Sans Symbols2,Noto Sans Symbols"
    Case "marlett": R.Codes = 3: R.Faces = "DejaVu Sans,Noto Sans Symbols2,Noto Sans Symbols"
    End Select
End Sub

' The Unicode character for a code of Symbol (1), Wingdings (2) or Marlett (3).
Public Function PictureCode(ByVal Font As Long, ByVal Code As Long) As Long
    Dim t As String, i As Long
    PictureCode = Code
    If Code >= &HF000& And Code <= &HF0FF& Then Code = Code - &HF000&
    If Font = 1 Then
        t = "4103914203924303A74403944503954603A64703934803974903994A03D14B039A4C039B4D039C4E039D4F039F5003A05103985203A15303A3" & _
            "5403A45503A55603C25703A958039E5903A85A03966103B16203B26303C76403B46503B56603C66703B36803B76903B96A03D56B03BA6C03BB" & _
            "6D03BC6E03BD6F03BF7003C07103B87203C17303C37403C47503C57603D67703C97803BE7903C87A03B622220024220327220B2A22172D2212" & _
            "4022455C22345E22A57E223CA103D2A22032A32264A42044A5221EA60192A72663A82666A92665AA2660AB2194AC2190AD2191AE2192AF2193" & _
            "B22033B32265B400D7B5221DB62202B72022B800F7B92260BA2261BB2248BC2026BD23D0BE23AFBF21B5C02135C12111C2211CC32118C42297" & _
            "C52295C62205C72229C8222AC92283CA2287CB2284CC2282CD2286CE2208CF2209D02220D12207D200AED300A9D42122D5220FD6221AD722C5" & _
            "D800ACD92227DA2228DB21D4DC21D0DD21D1DE21D2DF21D3E025CAE12329E52211F1232AF2222B"
    ElseIf Font = 3 Then
        t = "3020133125A13227503325C23425B83525B43625BE3725C23825B86127136227136825CF6920227227157425B47525BE"
    Else
        t = "21270F22270223270128260E2927062A270936231B3E27073F270D41270C45261C46261E47261D48261F4A263A4C26394E26204F2690502691" & _
            "51270852263C54274455271D56271E5827205927215A262A5B262F5C09505D26385E26485F264960264A61264B62264C63264D64264E65264F" & _
            "6626506726516826526926536C25CF6D274D6E25A06F25A17027517127517227527326667426667525C67627567725C67823277A23187B2740" & _
            "7C273F7D275D7E275E8024EA8124608224618324628424638524648624658724668824678924688A24698B24FF8C27768D27778E27788F2779" & _
            "90277A91277B92277C93277D94277E95277F9E00B79F2022A025AAA125CBA425C9A525CEA725AAA825FBAA2726AB2605AC2736AD2734AE2739" & _
            "AF2735D5232BD62326D827A2DC27B2DF2190E02192E12191E22193E32196E42197E52199E62198E82794EF21E6F021E8F121E7F221E9F32194" & _
            "F421F3FB2717FC2713FD2612FE2611"
    End If
    For i = 1 To Len(t) Step 6
        If Val("&H" & Mid$(t, i, 2)) = Code Then PictureCode = Val("&H" & Mid$(t, i + 2, 4) & "&"): Exit Function
    Next
End Function

' ---------------------------------------------------------------- kinds of characters

' It stands over, under or in the letter before it.
Public Function IsMark(ByVal C As Long) As Boolean
    Select Case C
    Case &H300& To &H36F&, &H483& To &H489&, &H591& To &H5BD&, &H5BF&, &H5C1& To &H5C2&, &H5C4& To &H5C5&, &H5C7&, &H610& To &H61A&, &H64B& To &H65F&, _
        &H670&, &H6D6& To &H6DC&, &H6DF& To &H6E4&, &H6E7& To &H6E8&, &H6EA& To &H6ED&, &HE31&, &HE34& To &HE3A&, &HE47& To &HE4E&, &HEB1&, &HEB4& To &HEBC&, _
        &HEC8& To &HECD&, &H1AB0& To &H1AFF&, &H1DC0& To &H1DFF&, &H20D0& To &H20FF&, &H3099& To &H309A&, &HFE20& To &HFE2F&
        IsMark = True
    End Select
End Function

' It is only a sign for the layout or for the character before it: it has no width.
Public Function IsUnseen(ByVal C As Long) As Boolean
    Select Case C
    Case &H200B& To &H200F&, &H202A& To &H202E&, &H2060& To &H2064&, &H2066& To &H206F&, &HFE00& To &HFE0F&, &HFEFF&, &HE0000 To &HE01EF
        IsUnseen = True
    End Select
End Function

' ---------------------------------------------------------------- the character at a place

Private Function UnitAt(ByVal P As LongLong, ByVal N As Long, ByVal I As Long) As Long
    If I >= 0 And I < N Then UnitAt = MemInteger(P + I * 2&) And 65535
End Function

' Character I of the N at P: a surrogate pair as one (Pair), an Arabic letter in the form its neighbors ask for, -1 for one that is part of the last one.
Public Function CodeAt(ByVal P As LongLong, ByVal N As Long, ByVal I As Long, ByRef Pair As Boolean) As Long
    Dim low As Long
    CodeAt = MemInteger(P + I * 2&) And 65535
    Pair = False
    If CodeAt < &H621& Then Exit Function
    If CodeAt <= &H64A& Then CodeAt = ArabicForm(P, N, I, CodeAt): Exit Function
    If CodeAt >= &HD800& And CodeAt < &HDC00& Then
        low = UnitAt(P, N, I + 1)
        If low >= &HDC00& And low < &HE000& Then
            CodeAt = &H10000 + (CodeAt - &HD800&) * 1024 + low - &HDC00&
            Pair = True
        End If
    End If
End Function

' How many forms letter C has (from U+0621 on): 1 stands alone, 2 joins the letter before it, 4 also the next one.
Private Function FormsOf(ByVal C As Long) As Long
    If C >= &H621& And C <= &H64A& Then FormsOf = Val(Mid$("122224242444442222444444440000044444444224", C - &H620&, 1))
End Function

' The next letter to one side (Way 1 or -1), past marks.
Private Function Neighbor(ByVal P As LongLong, ByVal N As Long, ByVal I As Long, ByVal Way As Long) As Long
    Do
        I = I + Way
        Neighbor = UnitAt(P, N, I)
    Loop While IsMark(Neighbor)
End Function

' Unicode has the forms from U+FE80 on: alone, joined to the letter before, to the next, to both.
Private Function ArabicForm(ByVal P As LongLong, ByVal N As Long, ByVal I As Long, ByVal C As Long) As Long
    Dim before As Long, after As Long, joined As Boolean, k As Long, forms As Long, form As Long
    ArabicForm = C
    forms = FormsOf(C)
    If C = &H640& Or forms = 0 Then Exit Function
    before = Neighbor(P, N, I, -1): after = Neighbor(P, N, I, 1)
    If before = &H644& And (C = &H622& Or C = &H623& Or C = &H625& Or C = &H627&) Then ArabicForm = -1: Exit Function
    joined = FormsOf(before) = 4 And forms > 1
    If joined Then form = 1
    If C = &H644& And (after = &H622& Or after = &H623& Or after = &H625& Or after = &H627&) Then     ' lam and alef are one picture
        ArabicForm = &HFEF5& + after - &H622& + form
        If after = &H625& Then ArabicForm = ArabicForm + 1
        If after = &H627& Then ArabicForm = ArabicForm + 1
        If after = &H623& Then ArabicForm = ArabicForm + 1
        Exit Function
    End If
    If forms = 4 And FormsOf(after) > 1 Then form = form + 2
    ArabicForm = &HFE80& + form
    For k = &H621& To C - 1
        If k <> &H640& Then ArabicForm = ArabicForm + FormsOf(k)
    Next
End Function

' ---------------------------------------------------------------- right to left

' How a character takes part in the order of a line.
Private Const TO_RIGHT As Long = 0
Private Const TO_LEFT As Long = 1             ' Hebrew
Private Const NUMBER As Long = 2
Private Const NUMBER_ARABIC As Long = 3
Private Const SIGN As Long = 4                ' + and - belong to two numbers that they join
Private Const UNIT As Long = 5                ' % and $ belong to the number beside them
Private Const POINT As Long = 6               ' . and , belong to two numbers of the same kind
Private Const NEUTRAL As Long = 7             ' it goes as what is around it
Private Const TO_LEFT_ARABIC As Long = 8      ' numbers after it are Arabic ones
Private Const BLANK As Long = 9               ' neutral, but at the end of the line it goes as the line
Private Const TABULATOR As Long = 10          ' it goes as the line

Private Function IsRight(ByVal C As Long) As Boolean
    Select Case C
    Case &H590& To &H8FF&, &H200F&, &HFB1D& To &HFDFF&, &HFE70& To &HFEFE&: IsRight = Not (C >= &H660& And C <= &H669&)
    End Select
End Function

Public Function HasRightToLeft(ByVal P As LongLong, ByVal N As Long) As Boolean
    Dim i As Long, c As Long
    For i = 0 To N - 1
        c = MemInteger(P + i * 2&) And 65535
        If c >= &H590& Then
            If IsRight(c) Then HasRightToLeft = True: Exit Function
        End If
    Next
End Function

Private Function WayOf(ByVal C As Long) As Long
    Select Case C
    Case 48 To 57, &HB2&, &HB3&, &HB9&, &H6F0& To &H6F9&, &H2070& To &H2079&, &H2080& To &H2089&: WayOf = NUMBER
    Case &H660& To &H669&, &H66B&, &H66C&: WayOf = NUMBER_ARABIC
    Case 43, 45, &H207A&, &H207B&, &H208A&, &H208B&, &H2212&: WayOf = SIGN
    Case 35 To 37, &HA2& To &HA5&, &HB0&, &HB1&, &H609&, &H60A&, &H66A&, &H2030& To &H2034&, &H20A0& To &H20CF&: WayOf = UNIT
    Case 44, 46, 47, 58, &HA0&, &H60C&, &H202F&, &H2044&: WayOf = POINT
    Case 9 To 11, 13, 28 To 31, &H85&, &H2029&: WayOf = TABULATOR
    Case 12, 32, &H2000& To &H200A&, &H2028&, &H3000&: WayOf = BLANK
    Case &H200E&: WayOf = TO_RIGHT
    Case 0 To 64, 91 To 96, 123 To 169, 171 To 180, 182 To 185, 187 To 191, 215, 247, &H606& To &H60F&, &H6DE&, &H6E9&, _
        &H2010& To &H206F&, &H207C& To &H207E&, &H2190& To &H2335&, &H2400& To &H249B&, &H2500& To &H27FF&, &H3001& To &H3004&, &H3008& To &H3020&
        WayOf = NEUTRAL
    Case Else
        If IsRight(C) Then WayOf = IIf(C >= &H600& And C < &H7C0& Or C >= &H8A0& And C < &H900& Or C >= &HFB50&, TO_LEFT_ARABIC, TO_LEFT)
    End Select
End Function

' 1 a Hebrew letter, 2 an Arabic one, 3 a digit, 4 another letter, 0 what is none of them.
Public Function LetterKind(ByVal C As Long) As Long
    Select Case WayOf(C)
    Case TO_LEFT: LetterKind = 1
    Case TO_LEFT_ARABIC: LetterKind = 2
    Case NUMBER, NUMBER_ARABIC: LetterKind = 3
    Case TO_RIGHT: LetterKind = 4
    End Select
End Function

' Levels gets a byte for each of the N characters of a line: an odd one goes from right to left, one that is greater by 1 lies inside its neighbors'
' direction. FromRight: the line as a whole goes from right to left. (The rules are Unicode's, without its signs for parts of a line.)
Public Sub LevelsOf(ByVal P As LongLong, ByVal N As Long, ByVal FromRight As Boolean, ByVal Levels As LongLong)
    Dim i As Long, k As Long, m As Long, c As Long, w As Long, last As Long, whole As Long, before As Long, after As Long
    whole = -FromRight
    last = whole
    For i = 0 To N - 1
        c = UnitAt(P, N, i)
        w = WayOf(c)
        If i > 0 And (IsMark(c) Or (c >= &HDC00& And c < &HE000&)) Then w = MemByte(Levels + i - 1)     ' it goes with the one before it
        If w = NUMBER And last = TO_LEFT_ARABIC Then w = NUMBER_ARABIC
        If w = TO_RIGHT Or w = TO_LEFT Or w = TO_LEFT_ARABIC Then last = w
        MemByte(Levels + i) = w
    Next
    before = -1
    For i = 0 To N - 1                                    ' what belongs to numbers
        w = MemByte(Levels + i)
        If w = SIGN Or w = POINT Then
            after = -1
            If i < N - 1 Then after = MemByte(Levels + i + 1)
            If before = after And (before = NUMBER Or before = NUMBER_ARABIC And w = POINT) Then MemByte(Levels + i) = before
        End If
        before = MemByte(Levels + i)
    Next
    For i = 0 To N - 1
        If MemByte(Levels + i) = UNIT Then
            k = i
            Do While k < N - 1
                If MemByte(Levels + k + 1) <> UNIT Then Exit Do
                k = k + 1
            Loop
            w = NEUTRAL
            If i > 0 Then If MemByte(Levels + i - 1) = NUMBER Then w = NUMBER
            If k < N - 1 Then If MemByte(Levels + k + 1) = NUMBER Then w = NUMBER
            For m = i To k: MemByte(Levels + m) = w: Next
            i = k
        End If
    Next
    If N <= 4096 Then BracketPairs P, N, whole, Levels
    last = whole
    For i = 0 To N - 1
        w = MemByte(Levels + i)
        Select Case w
        Case TO_RIGHT, TO_LEFT, TO_LEFT_ARABIC: last = w
        Case NUMBER
            k = i
            Do While k < N - 1
                If MemByte(Levels + k + 1) <> NUMBER Then Exit Do
                k = k + 1
            Loop
            w = TO_RIGHT
            If k < N - 1 And Not FromRight Then w = MemByte(Levels + k + 1)      ' (Windows: one right before such letters goes with them)
            If last = TO_RIGHT And w <> TO_LEFT And w <> TO_LEFT_ARABIC Then
                For m = i To k: MemByte(Levels + m) = TO_RIGHT: Next
            End If
            i = k
        Case SIGN, POINT: MemByte(Levels + i) = NEUTRAL
        End Select
        If MemByte(Levels + i) = TO_LEFT_ARABIC Then MemByte(Levels + i) = TO_LEFT
    Next
    before = whole
    For i = 0 To N - 1                                    ' neutral ones between two that go the same way go as they do, others as the line
        w = MemByte(Levels + i)
        If w = NEUTRAL Or w = BLANK Then
            k = i
            Do While k < N - 1
                w = MemByte(Levels + k + 1)
                If w <> NEUTRAL And w <> BLANK Then Exit Do
                k = k + 1
            Loop
            after = whole
            If k < N - 1 And w <> TABULATOR Then after = IIf(w = TO_RIGHT, TO_RIGHT, TO_LEFT)
            If before <> after Then before = whole
            If k = N - 1 Or w = TABULATOR Then            ' the spaces at the end
                Do While k >= i
                    If MemByte(Levels + k) <> BLANK Then Exit Do
                    MemByte(Levels + k) = TABULATOR
                    k = k - 1
                Loop
            End If
            For m = i To k: MemByte(Levels + m) = before: Next
            If k < i Then k = i
            i = k
            w = MemByte(Levels + i)
        End If
        before = IIf(w = TABULATOR, whole, IIf(w = TO_RIGHT, TO_RIGHT, TO_LEFT))
    Next
    For i = 0 To N - 1
        Select Case MemByte(Levels + i)
        Case TO_RIGHT: MemByte(Levels + i) = whole * 2
        Case TO_LEFT: MemByte(Levels + i) = 1
        Case NUMBER, NUMBER_ARABIC: MemByte(Levels + i) = 2
        Case Else: MemByte(Levels + i) = whole
        End Select
    Next
End Sub

' The brackets of a pair go the same way: as the line if a letter in them does, and as the letters in them if one beside the pair goes so too.
' (As Windows. Unicode asks only for a letter before the pair.) A bracket without the other one stays neutral, and so does what is in it.
Private Sub BracketPairs(ByVal P As LongLong, ByVal N As Long, ByVal Whole As Long, ByVal Levels As LongLong)
    Dim pairs As LongLong, i As Long, k As Long, m As Long, c As Long, w As Long, opened As Long, limit As Long
    Dim last As Long, before As Long, after As Long, inside As Long, way As Long
    opened = -1
    For i = 0 To N - 1
        If MemByte(Levels + i) = NEUTRAL Then
            c = UnitAt(P, N, i)
            Select Case c
            Case 40, 91, 123                              ' ( [ {: for each the one that was open before it, later the one that closes it
                If pairs = 0 Then pairs = MemAlloc(N * 4&)
                MemLong(pairs + i * 4&) = opened: opened = i
            Case 41, 93, 125
                k = opened
                Do While k >= 0
                    If UnitAt(P, N, k) = Mirror(c) Then Exit Do
                    k = MemLong(pairs + k * 4&)
                Loop
                If k < 0 Then Exit For
                Do While opened > k
                    m = MemLong(pairs + opened * 4&)
                    MemLong(pairs + opened * 4&) = 0
                    opened = m
                Loop
                opened = MemLong(pairs + k * 4&)
                MemLong(pairs + k * 4&) = i
            End Select
        End If
    Next
    If pairs = 0 Then Exit Sub
    limit = i
    Do While opened >= 0
        limit = opened
        opened = MemLong(pairs + opened * 4&)
    Loop
    last = Whole: before = Whole
    For i = 0 To limit - 1
        w = MemByte(Levels + i)
        k = 0
        If w = NEUTRAL Then
            Select Case UnitAt(P, N, i)
            Case 40, 91, 123: k = MemLong(pairs + i * 4&)
            End Select
        End If
        If k > 0 Then
            inside = NEUTRAL: m = last
            For c = i + 1 To k - 1
                w = MemByte(Levels + c)
                If w = TO_LEFT_ARABIC Then w = TO_LEFT
                If w <= TO_LEFT Then
                    m = w
                    If inside <> Whole Then inside = w
                End If
            Next
            after = Whole
            For c = k + 1 To N - 1
                w = SideOf(MemByte(Levels + c), m)
                If w <> NEUTRAL Then after = w: Exit For
            Next
            way = Whole
            If inside = NEUTRAL Then
                If before <> Whole And after <> Whole Then way = 1 - Whole
            ElseIf inside <> Whole Then
                If before <> Whole Or after <> Whole Then way = inside
            End If
            MemByte(Levels + i) = way: MemByte(Levels + k) = way
            before = way
        Else
            If w = TO_RIGHT Or w = TO_LEFT Or w = TO_LEFT_ARABIC Then last = SideOf(w, 0)
            w = SideOf(w, last)
            If w <> NEUTRAL Then before = w
        End If
    Next
    MemFree pairs
End Sub

' The side to which something of the kind Way goes, NEUTRAL for none; Last: that of the letter before it.
Private Function SideOf(ByVal Way As Long, ByVal Last As Long) As Long
    Select Case Way
    Case TO_RIGHT: SideOf = TO_RIGHT
    Case NUMBER: SideOf = Last
    Case TO_LEFT, TO_LEFT_ARABIC, NUMBER_ARABIC: SideOf = TO_LEFT
    Case Else: SideOf = NEUTRAL
    End Select
End Function

' Order gets for each place from the left on which of the N characters comes there (Longs). FromRight: the line as a whole goes from right to left.
' MIRRORED: the bracket is turned round. A letter's marks stay behind it.
Public Sub OrderOf(ByVal P As LongLong, ByVal N As Long, ByVal FromRight As Boolean, ByVal Order As LongLong)
    Dim levels As LongLong, i As Long, k As Long, c As Long
    levels = MemAlloc(N)
    LevelsOf P, N, FromRight, levels
    For i = 0 To N - 1
        MemLong(Order + i * 4&) = i
        If MemByte(levels + i) = 1 Then
            c = UnitAt(P, N, i)
            If Mirror(c) <> c Then MemLong(Order + i * 4&) = i Or MIRRORED
        End If
    Next
    TurnRuns levels, N, Order, 2
    TurnRuns levels, N, Order, 1
    For i = 0 To N - 1                                    ' a letter again before its marks
        k = i
        Do While k < N - 1
            c = UnitAt(P, N, MemLong(Order + k * 4&) And Not MIRRORED)
            If Not (IsMark(c) Or (c >= &HDC00& And c < &HE000&)) Then Exit Do
            If MemByte(levels + (MemLong(Order + k * 4&) And Not MIRRORED)) <> 1 Then Exit Do
            k = k + 1
        Loop
        Turn Order, i, k
        i = k
    Next
    MemFree levels
End Sub

' Where each of N characters stands in a line: Places gets the x of its left side (Longs). Steps: how wide each one is (Longs).
Public Sub PlacesOf(ByVal P As LongLong, ByVal N As Long, ByVal FromRight As Boolean, ByVal Steps As LongLong, ByVal Places As LongLong)
    Dim order As LongLong, i As Long, k As Long, x As Long
    If N <= 0 Then Exit Sub
    order = MemAlloc(N * 4^)
    OrderOf P, N, FromRight, order
    For i = 0 To N - 1
        k = MemLong(order + i * 4^) And Not MIRRORED
        MemLong(Places + k * 4^) = x
        x = x + MemLong(Steps + k * 4^)
    Next
    MemFree order
End Sub

' Turns round every row of characters whose level is Level or more. (The levels lie in the text's order: rows stay where they are.)
Private Sub TurnRuns(ByVal Levels As LongLong, ByVal N As Long, ByVal Order As LongLong, ByVal Level As Long)
    Dim i As Long, first As Long
    first = -1
    For i = 0 To N
        If i < N Then
            If MemByte(Levels + i) >= Level Then
                If first < 0 Then first = i
                GoTo Following
            End If
        End If
        If first >= 0 Then Turn Order, first, i - 1: first = -1
Following:
    Next
End Sub

Private Sub Turn(ByVal Order As LongLong, ByVal First As Long, ByVal Last As Long)
    Dim t As Long
    Do While First < Last
        t = MemLong(Order + First * 4&)
        MemLong(Order + First * 4&) = MemLong(Order + Last * 4&)
        MemLong(Order + Last * 4&) = t
        First = First + 1: Last = Last - 1
    Loop
End Sub

Public Function Mirror(ByVal C As Long) As Long
    Dim k As Long
    Mirror = C
    If C > 187 Then Exit Function
    k = InStr("()<>[]{}" & ChrW$(171) & ChrW$(187), ChrW$(C))
    If k > 0 Then Mirror = AscW(Mid$(")(><][}{" & ChrW$(187) & ChrW$(171), k, 1))
End Function
