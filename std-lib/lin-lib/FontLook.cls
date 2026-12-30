VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FontLook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A font as it looks: name, size and style, with the widths and pictures of its characters. Fonts of the same look share one (GdiFonts.LookOf).
' Many threads may use it: whatever touches the font files or the pictures holds FontLock.
Option Explicit

' A character's picture in memory: these numbers, a GlyphSource, then a byte for each pixel.
Private Const G_ADVANCE As Long = 0           ' Longs
Private Const G_LEFT As Long = 4
Private Const G_TOP As Long = 8
Private Const G_WIDE As Long = 12
Private Const G_HIGH As Long = 16
Private Const G_NUMBER As Long = 20           ' in the font file, for kerning; 0: from another font
Private Const G_CODE As Long = 24
Private Const G_NEXT As Long = 32             ' LongLong
Private Const G_FROM As Long = 40             ' GlyphSource
Private Const G_BITS As Long = 76
Private Const MOST_BYTES As Long = 4000000    ' of pictures; then it starts over

Public Key As String                          ' what CreateFontW was given
Private mReady As Boolean
Private mFace As Long                         ' FreeType.bas
Private mCodes As Long                        ' 1: codes of Symbol, 2: of Wingdings, 3: of Marlett
Private mEmX As Long                          ' the size of the letters, 1/64 pixels
Private mEmY As Long
Private mBolder As Long                       ' the font has no bold: pixels to make it so
Private mLean As Boolean                      ' it has no italic
Private mWidths As String                     ' of characters 32 to 126 and 160 to 255 (Chr$(48 + width)): Windows' own font's
Private mFit As Boolean                       ' each letter is made as wide as its place
Private mShown As String                      ' the name for GetTextFace
Private mMetrics(0 To 14) As Long             ' TEXTMETRICW
Private mBearings(0 To 2) As Long             ' GetCharWidthInfo
Private mUnits As Long                        ' of the em, for kerning
Private mKerns As Boolean
Private mUnder As Boolean
Private mUnderAt As Long                      ' the line: from the top, how thick
Private mUnderHigh As Long
Private mStruck As Boolean
Private mStruckAt As Long
Private mStruckHigh As Long
Private mGlyphs(0 To 255) As LongLong         ' lists by the last 8 bits of the character
Private mBytes As Long
Private mUsers As Long                        ' threads that are drawing them

Private Sub Class_Terminate()
    Forget
End Sub

Private Sub Forget()
    Dim i As Long, g As LongLong, n As LongLong
    For i = 0 To 255
        g = mGlyphs(i)
        Do While g <> 0
            n = MemLongLong(g + G_NEXT)
            MemFree g
            g = n
        Loop
        mGlyphs(i) = 0
    Next
    mBytes = 0
End Sub

Public Property Get High() As Long
    High = mMetrics(0)
End Property

Public Property Get Ascent() As Long
    Ascent = mMetrics(1)
End Property

Public Property Get Leading() As Long
    Leading = mMetrics(4)
End Property

Public Property Get Average() As Long
    Average = mMetrics(5)
End Property

' What the slant of a bitmap font or its bolder last character adds to a line of DrawText.
Public Property Get Overhang() As Long
    Overhang = mMetrics(8)
End Property

Public Property Get Shown() As String
    Shown = mShown
End Property

Public Sub Metrics(ByVal P As LongLong)
    MemCopy P, VarPtr(mMetrics(0)), 60
End Sub

' The smallest distances before and after a character (0 or less), and the smallest width.
Public Sub Bearings(ByVal P As LongLong)
    MemCopy P, VarPtr(mBearings(0)), 12
End Sub

Public Function Ink(ByVal Dc As LongLong) As Long
    Dim back As Long, mode As Long
    DcTextLook Dc, Ink, back, mode
End Function

' ---------------------------------------------------------------- from the name to the numbers

' Height, Wide, Weight ...: as for CreateFontW. Only the first call does it.
Public Sub Load(ByVal Name As String, ByVal Height As Long, ByVal Wide As Long, ByVal Weight As Long, ByVal Italic As Boolean, _
    ByVal Underline As Boolean, ByVal StrikeOut As Boolean, ByVal CharSet As Long)
    If mReady Then Exit Sub
    SysLockEnter FontLock
    If Not mReady Then
        If Weight = 0 Then Weight = 400
        If Height = 0 Then Height = -12
        If Height > 4000 Then Height = 4000
        If Height < -4000 Then Height = -4000
        mUnder = Underline: mStruck = StrikeOut
        TakeFont Name, Height, Weight, Italic
        If Wide <> 0 And mMetrics(5) > 0 Then Stretch Abs(Wide)
        mMetrics(7) = IIf(mMetrics(7) > Weight, mMetrics(7), Weight)
        mMetrics(13) = (mMetrics(13) And &HFF000000) Or (Italic And 255&) Or (Underline And 65280) Or (StrikeOut And &HFF0000)
        mMetrics(14) = CharSet And 255
        mReady = True
    End If
    SysLockLeave FontLock
End Sub

Private Sub TakeFont(ByVal Name As String, ByVal Height As Long, ByVal Weight As Long, ByVal Italic As Boolean)
    Dim r As FontRule, s As FaceSizes, names() As String, i As Long, thick As Long
    RuleOf Name, r
    thick = Weight
    If r.Strikes = 5 Or r.Strikes = 6 Then thick = 700               ' (System and Fixedsys have thick letters)
    mFace = FaceNamed(Name, thick, Italic, False)
    mShown = Name
    If mFace <> 0 Then
        r.Strikes = 0: r.Outline = 0: r.Codes = 0         ' the font itself is there
    ElseIf r.Faces <> "" Then
        names = Split(r.Faces, ",")
        For i = 0 To UBound(names)
            mFace = FaceNamed(names(i), thick, Italic, False)
            If mFace <> 0 Then Exit For
        Next
    End If
    If mFace = 0 Then
        mFace = FaceNamed(IIf(r.Faces = "", Name, "sans-serif"), thick, Italic, True)
        If mFace = 0 Then Exit Sub                        ' (there are no fonts at all: every character is empty)
        If r.Faces = "" Then mShown = FaceTitle(mFace)
    End If
    mCodes = r.Codes
    If thick >= 600 And Not FaceBold(mFace) Then mBolder = 1
    mLean = Italic And Not FaceItalic(mFace)
    SizesOf mFace, s
    mUnits = s.Units
    If r.Strikes > 0 Then
        TakeStrike r.Strikes, Height, Weight, Italic
    ElseIf r.Outline > 0 Then
        TakeOutline r.Outline, Height, Weight >= 600, r.Same And InStr(1, FaceTitle(mFace), "Liberation") = 1, s
    Else
        TakeFile s, Height
    End If
    If mBolder > 0 And r.Strikes = 0 Then mMetrics(5) = mMetrics(5) + 1: mMetrics(6) = mMetrics(6) + 1
    mMetrics(9) = 96: mMetrics(10) = 96
    If mMetrics(11) = 0 Then mMetrics(11) = &HFFFC0020: mMetrics(12) = &H20001F
    If r.Strikes = 0 And r.Outline = 0 Then SetLines s.UnderAt, s.UnderHigh, s.StrikeAt, s.StrikeHigh
End Sub

' The lines under and through the letters, from units of the em.
Private Sub SetLines(ByVal UnderAt As Long, ByVal UnderHigh As Long, ByVal StruckAt As Long, ByVal StruckHigh As Long)
    Dim em As Long
    em = mEmY \ 64
    mUnderHigh = Scaled(UnderHigh, em): mUnderAt = mMetrics(1) + Scaled(-UnderAt, em)
    mStruckHigh = Scaled(StruckHigh, em): mStruckAt = mMetrics(1) - Scaled(StruckAt, em)
    If mUnderHigh < 1 Then mUnderHigh = 1
    If mStruckHigh < 1 Then mStruckHigh = 1
End Sub

Private Function Scaled(ByVal V As Long, ByVal Em As Double) As Long
    Scaled = Int(V * Em / mUnits + 0.5)
End Function

Private Sub SetSizes(ByVal Em As Long, ByVal Ascent As Long, ByVal Descent As Long, ByVal Leading As Long, _
    ByVal Average As Long, ByVal Most As Long, ByVal Kind As Long)
    mEmX = Em * 64: mEmY = Em * 64
    mMetrics(0) = Ascent + Descent: mMetrics(1) = Ascent: mMetrics(2) = Descent
    mMetrics(3) = Ascent + Descent - Em: mMetrics(4) = Leading: mMetrics(5) = Average: mMetrics(6) = Most
    mMetrics(13) = Kind * &H1000000
End Sub

' As the font file says, in GDI's way.
Private Sub TakeFile(ByRef S As FaceSizes, ByVal Height As Long)
    Dim em As Long, k As Long, exact As Double, a As Long
    em = -Height: exact = em
    If Height > 0 Then
        exact = CDbl(S.Units) * Height / (S.Ascent + S.Descent)
        em = Int(exact + 0.52)
        If em < 1 Then em = 1
    End If
    k = IIf(S.Fixed, &H36, IIf(S.Serif, &H17, &H27))
    a = Scaled(S.Ascent, exact)
    SetSizes em, a, IIf(Height > 0, Height - a, Scaled(S.Descent, em)), Scaled(S.Gap, exact), Scaled(S.Average, exact), Scaled(S.Most, exact), k
    mBearings(0) = Scaled(S.MinLeft, em): mBearings(1) = Scaled(S.MinRight, em): mBearings(2) = Scaled(S.MinAdvance, em)
    mKerns = True
End Sub

' The numbers of one of Windows' outline fonts, for a font that stands in for it. Same: one with the same widths.
Private Sub TakeOutline(ByVal Which As Long, ByVal Height As Long, ByVal Bold As Boolean, ByVal Same As Boolean, ByRef S As FaceSizes)
    Dim t() As String, em As Long, asc As Long, desc As Long, i As Long, k As Long, w As String, wide As Long, mine As Long
    t = Split(Split(OutlineText(Which), "|")(-Bold), " ")
    mUnits = 2048
    em = -Height
    If Height > 0 Then
        em = Height
        Do While em > 1
            Heights t, em, asc, desc
            If asc + desc <= Height Then Exit Do
            em = em - 1
        Loop
    End If
    Heights t, em, asc, desc
    k = Val(t(7))
    SetSizes em, asc, desc, Scaled(Val(t(4)), em), Scaled(Val(t(5)), em), Scaled(Val(t(6)), em), IIf(k = 3, &H36, k * 16 + 7)
    mBearings(0) = Scaled(Val(t(8)), em): mBearings(1) = Scaled(Val(t(9)), em): mBearings(2) = Scaled(Val(t(10)), em)
    SetLines Val(t(14)), Val(t(13)), Val(t(12)), Val(t(11))
    mKerns = Same
    If Not Same Then
        w = t(15)
        mWidths = SizedWidths(Which, em, Bold)
        If w = "" Then mWidths = String$(191, ChrW$(48 + mMetrics(5)))
        If mWidths = "" Then
            For i = 0 To 94
                wide = Scaled(Val("&H" & Mid$(w, i * 2 + 1, 2)) * 9 + 4, em)
                mWidths = mWidths & ChrW$(48 + wide)
            Next
        End If
        wide = 0
        For i = 33 To 90                                  ' all letters get wider or narrower, by as much
            wide = wide + AscW(Mid$(mWidths, i, 1)) - 48
            mine = mine + AdvanceOf(mFace, GlyphNumber(mFace, i + 31), mEmX, mEmY) + mBolder
        Next
        If mine > 0 Then mEmX = mEmX * (wide / mine)
    End If
    mUnits = S.Units
End Sub

Private Function SizedWidths(ByVal Which As Long, ByVal Em As Long, ByVal Bold As Boolean) As String
    Dim rows() As String, v() As String, i As Long
    If Em < 11 Or Em > 16 Then Exit Function
    rows = Split(SizedText(Which), "|")
    For i = 0 To UBound(rows)
        v = Split(rows(i), " ")
        If Val(v(0)) = Em Then SizedWidths = v(IIf(Bold, 2, 1))
    Next
End Function

Private Sub Heights(T() As String, ByVal Em As Long, ByRef Ascent As Long, ByRef Descent As Long)
    If Em <= 64 Then
        Ascent = AscW(Mid$(T(0), Em, 1)) - 48: Descent = AscW(Mid$(T(1), Em, 1)) - 48
    Else
        Ascent = Scaled(Val(T(2)), Em): Descent = Scaled(Val(T(3)), Em)
    End If
End Sub

' One of Windows' bitmap fonts: the numbers of the size that GDI takes; its letters are drawn with a font that stands in for it.
Private Sub TakeStrike(ByVal Which As Long, ByVal Height As Long, ByVal Weight As Long, ByVal Leans As Boolean)
    Dim rows() As String, v() As String, n() As String, i As Long, k As Long, em As Long, scale As Double, w As String, c As Long, high As Long
    rows = Split(StrikeText(Which), "|")
    For i = 0 To UBound(rows)
        v = Split(rows(i), " ")
        If Height < 0 Then
            If Val(v(0)) <= -Height Then k = i
        ElseIf Val(v(1)) <= Height And Val(v(1)) >= high Then
            k = i: high = Val(v(1))
        End If
    Next
    v = Split(rows(k), " ")
    em = Val(v(1)) - Val(v(3))
    scale = 1
    If k = UBound(rows) And Abs(Height) > Val(v(1)) + 4 Then scale = Abs(Height) / IIf(Height < 0, em, Val(v(1)))
    SetSizes Int(em * scale + 0.5), Int(Val(v(2)) * scale + 0.5), Int((Val(v(1)) - Val(v(2))) * scale + 0.5), 0, Int(Val(v(4)) * scale + 0.5), _
        Int(Val(v(5)) * scale + 0.5), Choose(Which, &H21, &H11, &H21, &H30, &H21, &H30, &H30)
    If Which = 5 Then mMetrics(7) = 700
    If UBound(v) > 5 Then
        w = v(6)
    ElseIf Which = 4 Or Which > 5 Then
        w = String$(191, ChrW$(48 + mMetrics(5)))
    Else
        For i = 0 To UBound(rows)                         ' (this size's widths are not known: from the nearest larger one that is)
            n = Split(rows(i), " ")
            If UBound(n) > 5 Then
                w = n(6): scale = (mEmY \ 64) / (Val(n(1)) - Val(n(3)))
                If i > k Then Exit For
            End If
        Next
        For i = 1 To Len(w)
            Mid$(w, i, 1) = ChrW$(48 + Int((AscW(Mid$(w, i, 1)) - 48) * scale + 0.5))
        Next
    End If
    If Weight >= 600 And Which <> 5 Then
        For i = 1 To Len(w)
            c = AscW(Mid$(w, i, 1)): Mid$(w, i, 1) = ChrW$(c + 1)
        Next
        mMetrics(5) = mMetrics(5) + 1: mMetrics(6) = mMetrics(6) + 1: mMetrics(8) = 1
    End If
    If Leans Then mMetrics(8) = mMetrics(8) + (mMetrics(0) - 1) \ 2
    mWidths = w: mFit = True
    mUnderHigh = mMetrics(0) \ 12
    If mUnderHigh < 1 Then mUnderHigh = 1
    mUnderAt = mMetrics(1) + IIf(mUnderHigh > 1, 2, 1)
    mStruckHigh = mUnderHigh
    mStruckAt = Int(mMetrics(1) * 0.74)
End Sub

' CreateFontW was given a width: all characters get as much wider as their average has to.
Private Sub Stretch(ByVal Wide As Long)
    Dim k As Double, i As Long
    k = Wide / mMetrics(5)
    If mEmX * k > 256000 Then k = 256000 / mEmX          ' (4000 pixels)
    mEmX = mEmX * k
    mMetrics(5) = Wide: mMetrics(6) = mMetrics(6) * k
    For i = 1 To Len(mWidths)
        Mid$(mWidths, i, 1) = ChrW$(48 + Int((AscW(Mid$(mWidths, i, 1)) - 48) * k + 0.5))
    Next
End Sub

' ---------------------------------------------------------------- characters

' The picture of character Code.
Private Function Glyph(ByVal Code As Long) As LongLong
    Glyph = mGlyphs(Code And 255)
    Do While Glyph <> 0
        If MemLong(Glyph + G_CODE) = Code Then Exit Function
        Glyph = MemLongLong(Glyph + G_NEXT)
    Loop
    Glyph = MakeGlyph(Code)
End Function

Private Function MakeGlyph(ByVal Code As Long) As LongLong
    Dim g As GlyphPicture, f As Long, n As Long, c As Long, want As Long, emX As Long, emY As Long, k As Long
    Dim shift As Long, leans As Boolean, thick As Long
    f = mFace: emX = mEmX: emY = mEmY: want = -1: thick = mBolder: leans = mLean
    c = Code
    If mCodes > 0 Then c = PictureCode(mCodes, Code)
    If f <> 0 Then n = GlyphNumber(f, c)
    If mWidths <> "" Then
        k = 0
        If Code >= 32 And Code <= 126 Then
            k = Code - 31
        ElseIf Code >= 160 And Code <= 255 Then
            k = Code - 64
        ElseIf Code < 32 Then
            k = 1                                         ' (no control character has a picture)
        End If
        If k > 0 And k <= Len(mWidths) Then want = AscW(Mid$(mWidths, k, 1)) - 48
    End If
    If Code < 32 Or Code >= 127 And Code < 160 Then
        If want < 0 And f <> 0 Then want = AdvanceOf(f, n, emX, emY)
        MakeGlyph = KeepGlyph(Code, g, IIf(want < 0, 0, want), 0)
        Exit Function
    End If
    If IsUnseen(Code) Then MakeGlyph = KeepGlyph(Code, g, 0, 0): Exit Function
    If n = 0 Then
        k = FaceWith(c, thick > 0 Or FaceIsBold())
        If k <> 0 Then
            f = k: n = GlyphNumber(k, c)
            thick = 0: emX = emY
            If mMetrics(7) >= 600 And Not FaceBold(k) Then thick = 1
        End If
    End If
    If f = 0 Then MakeGlyph = KeepGlyph(Code, g, 0, 0): Exit Function
    If want >= 0 And mFit And f = mFace Then emX = FitOf(n, want - thick)
    ' (a large letter's lines get wider by more, but it takes only that one pixel more of the line)
    Paint f, n, emX, emY, IIf(thick > 0, 1 + (emY \ 64 - 1) \ 50, 0), leans, g
    g.From.Code = c
    If g.Colors Then MakeGlyph = ShrinkGlyph(Code, g): Exit Function
    If want < 0 Then
        want = g.Advance + thick
    ElseIf want <> g.Advance + thick Then
        shift = (want - g.Advance - thick) \ 2            ' in the middle of its place
        g.Left = g.Left + shift
    End If
    MakeGlyph = KeepGlyph(Code, g, want, IIf(f = mFace, n, 0))
End Function

Private Function FaceIsBold() As Boolean
    If mFace <> 0 Then FaceIsBold = FaceBold(mFace)
End Function

' The width of the em (1/64 pixels) that makes a character Want pixels wide, or as near to it as can be.
Private Function FitOf(ByVal N As Long, ByVal Want As Long) As Long
    Dim em As Long, a As Long, d As Long, best As Long, off As Long, side As Long, x As Long
    em = mEmX \ 64
    FitOf = mEmX
    a = AdvanceOf(mFace, N, mEmX, mEmY)
    If a = Want Or a = 0 Then Exit Function
    best = Abs(a - Want): off = IIf(a > Want, -1, 1)
    For d = 1 To em \ 2 + 1
        For side = 1 To -1 Step -2
            x = em + d * side * off
            If x > 0 Then
                a = Abs(AdvanceOf(mFace, N, x * 64, mEmY) - Want)
                If a < best Then best = a: FitOf = x * 64
                If a = 0 Then Exit Function
            End If
        Next
    Next
End Function

Private Function NewGlyph(ByVal Code As Long, ByVal Wide As Long, ByVal High As Long) As LongLong
    Dim n As LongLong
    n = G_BITS + CLngLng(Wide) * High
    NewGlyph = MemAlloc(n)
    MemZero NewGlyph + G_FROM, G_BITS - G_FROM
    MemLong(NewGlyph + G_CODE) = Code
    MemLong(NewGlyph + G_WIDE) = Wide: MemLong(NewGlyph + G_HIGH) = High
    MemLongLong(NewGlyph + G_NEXT) = mGlyphs(Code And 255)
    mGlyphs(Code And 255) = NewGlyph
    mBytes = mBytes + n + 32
End Function

Private Function KeepGlyph(ByVal Code As Long, ByRef G As GlyphPicture, ByVal Advance As Long, ByVal Number As Long) As LongLong
    Dim p As LongLong, y As Long, x As Long, s As LongLong, d As LongLong
    p = NewGlyph(Code, G.Wide, G.High)
    MemLong(p + G_ADVANCE) = Advance: MemLong(p + G_LEFT) = G.Left: MemLong(p + G_TOP) = G.Top: MemLong(p + G_NUMBER) = Number
    MemCopy p + G_FROM, VarPtr(G.From), G_BITS - G_FROM
    d = p + G_BITS
    For y = 0 To G.High - 1
        s = G.Bits + CLngLng(y) * G.Pitch
        If G.Dots Then
            For x = 0 To G.Wide - 1
                If (MemByte(s + x \ 8) And 2 ^ (7 - (x And 7))) <> 0 Then MemByte(d + x) = 255 Else MemByte(d + x) = 0
            Next
        ElseIf G.Wide > 0 Then
            MemCopy d, s, G.Wide
        End If
        d = d + G.Wide
    Next
    KeepGlyph = p
End Function

' A picture in colors (emoji), in one size only: made as high as the letters, dark parts thicker than light ones.
Private Function ShrinkGlyph(ByVal Code As Long, ByRef G As GlyphPicture) As LongLong
    Dim p As LongLong, high As Long, wide As Long, x As Long, y As Long, i As Long, j As Long, s As LongLong, sum As Long, n As Long, a As Long
    high = mEmY \ 64: wide = 1
    If G.High > 0 Then wide = (G.Wide * high + G.High \ 2) \ G.High
    If wide < 1 Then wide = 1
    p = NewGlyph(Code, wide, high)
    MemLong(p + G_ADVANCE) = wide + 1: MemLong(p + G_LEFT) = 0: MemLong(p + G_TOP) = mMetrics(1) - mMetrics(3) \ 2: MemLong(p + G_NUMBER) = 0
    For y = 0 To high - 1
        For x = 0 To wide - 1
            sum = 0: n = 0
            For i = y * G.High \ high To (y + 1) * G.High \ high - 1
                For j = x * G.Wide \ wide To (x + 1) * G.Wide \ wide - 1
                    s = G.Bits + CLngLng(i) * G.Pitch + j * 4&          ' blue, green, red, how much of it
                    a = MemByte(s + 3)
                    sum = sum + a - (MemByte(s) + MemByte(s + 1) * 6& + MemByte(s + 2) * 3&) \ 13
                    n = n + 1
                Next
            Next
            If n > 0 Then sum = sum \ n
            MemByte(p + G_BITS + y * wide + x) = sum
        Next
    Next
    ShrinkGlyph = p
End Function

' ---------------------------------------------------------------- texts

' How wide N characters at P are. Kerned: as DrawText has it, with pairs that stand closer, and control characters without a width.
' Steps (0: not wanted) gets how far each one goes, kerning with the one before it included.
Public Function Measure(ByVal P As LongLong, ByVal N As Long, ByVal Kerned As Boolean, ByVal Steps As LongLong) As Long
    Dim i As Long, c As Long, step As Long, before As Long, pair As Boolean
    If N <= 0 Then Exit Function
    SysLockEnter FontLock
    If mBytes > MOST_BYTES And mUsers = 0 Then Forget
    Do While i < N
        c = CodeAt(P, N, i, pair)
        step = StepOf(c, Kerned, before)
        Measure = Measure + step
        If Steps <> 0 Then MemLong(Steps + i * 4^) = step
        i = i + 1
        If pair Then
            If Steps <> 0 Then MemLong(Steps + i * 4^) = 0
            i = i + 1
        End If
    Loop
    SysLockLeave FontLock
End Function

' How far character C goes. Before: the number of the one before it, for kerning; then its own.
Private Function StepOf(ByVal C As Long, ByVal Kerned As Boolean, ByRef Before As Long) As Long
    Dim g As LongLong, n As Long
    If Kerned And C < 32 Then Before = 0: Exit Function
    If C < 0 Then Exit Function                           ' (part of the character before it)
    If C >= 768 Then
        If IsMark(C) Then Exit Function
    End If
    g = Glyph(C)
    StepOf = MemLong(g + G_ADVANCE)
    If Kerned And mKerns Then
        n = MemLong(g + G_NUMBER)
        If Before <> 0 And n <> 0 Then StepOf = StepOf + Scaled(KernOf(mFace, Before, n), mEmY \ 64)
        Before = n
    End If
End Function

' Draws N characters at P, X, Y: the left upper corner of them all.
Public Sub Draw(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal P As LongLong, ByVal N As Long, ByVal Kerned As Boolean)
    Dim color As Long, back As Long, mode As Long, wide As Long, few(0 To 639) As Long, order As LongLong
    Dim row As LongLong, i As Long, count As Long, g As LongLong, fromRight As Boolean
    If N <= 0 Then Exit Sub
    DcTextLook Dc, color, back, mode
    fromRight = (Gdi.GetTextAlign(Dc) And 256) <> 0
    If mode = 2 Or mUnder Or mStruck Then wide = Measure(P, N, Kerned, 0)
    If mode = 2 Then GdiFill Dc, X, Y, X + wide, Y + mMetrics(0), back
    row = VarPtr(few(0))                                  ' 16 bytes for each picture, behind them the order
    If N > 128 Then row = MemAlloc(N * 20^)
    If fromRight Or HasRightToLeft(P, N) Then
        order = row + N * 16^
        OrderOf P, N, fromRight, order
    End If
    SysLockEnter FontLock
    If mBytes > MOST_BYTES And mUsers = 0 Then Forget
    mUsers = mUsers + 1                                   ' (the pictures stay until this thread has drawn them: without the lock)
    count = PlaceRow(X, Y + mMetrics(1), P, N, Kerned, order, row)
    SysLockLeave FontLock
    For i = 0 To count - 1
        g = MemLongLong(row + i * 16^)
        GdiGlyph Dc, MemLong(row + i * 16^ + 8), MemLong(row + i * 16^ + 12), g + G_BITS, MemLong(g + G_WIDE), MemLong(g + G_WIDE), MemLong(g + G_HIGH)
    Next
    SysLockEnter FontLock
    mUsers = mUsers - 1
    SysLockLeave FontLock
    If N > 128 Then MemFree row
    If mUnder Then GdiFill Dc, X, Y + mUnderAt, X + wide, Y + mUnderAt + mUnderHigh, color
    If mStruck Then GdiFill Dc, X, Y + mStruckAt, X + wide, Y + mStruckAt + mStruckHigh, color
End Sub

' Finds the pictures and their places: how many. Row gets for each one its address (LongLong), x and y (Longs). Y: the line the letters stand on.
' Order (0: as they come): which character comes at each place from the left on.
Private Function PlaceRow(ByVal X As Long, ByVal Y As Long, ByVal P As LongLong, ByVal N As Long, _
    ByVal Kerned As Boolean, ByVal Order As LongLong, ByVal Row As LongLong) As Long
    Dim i As Long, k As Long, c As Long, before As Long, pair As Boolean, step As Long, g As LongLong, base As LongLong
    Dim baseX As Long, left As Long, top As Long
    Do While i < N
        k = i
        If Order <> 0 Then k = MemLong(Order + i * 4^)
        c = CodeAt(P, N, k And Not MIRRORED, pair)
        If k >= MIRRORED Then c = Mirror(c)
        i = i + IIf(pair, 2, 1)
        If c >= 768 And base <> 0 Then
            If IsMark(c) Then
                g = Glyph(c)
                left = baseX + MemLong(g + G_LEFT): top = MemLong(g + G_TOP)
                PlaceMark c, g, base, X, baseX, left, top
                PutPlace Row, PlaceRow, g, left, Y - top
                c = -1
            End If
        End If
        step = StepOf(c, Kerned, before)
        If c >= 32 Then
            g = Glyph(c)
            baseX = X + step - MemLong(g + G_ADVANCE)     ' (kerning moves the character itself)
            PutPlace Row, PlaceRow, g, baseX + MemLong(g + G_LEFT), Y - MemLong(g + G_TOP)
            base = g
        ElseIf c >= 0 Then
            base = 0
        End If
        X = X + step
    Loop
End Function

Private Sub PutPlace(ByVal Row As LongLong, ByRef Count As Long, ByVal G As LongLong, ByVal X As Long, ByVal Y As Long)
    MemLongLong(Row + Count * 16^) = G
    MemLong(Row + Count * 16^ + 8) = X: MemLong(Row + Count * 16^ + 12) = Y
    Count = Count + 1
End Sub

' Where a mark goes: over or under the middle of its letter, higher when the letter is high.
Private Sub PlaceMark(ByVal Code As Long, ByVal G As LongLong, ByVal Base As LongLong, ByVal X As Long, _
    ByVal BaseX As Long, ByRef Left As Long, ByRef Top As Long)
    Dim low As Long, high As Long
    If Code >= &HE00& And Code < &H1000& Then                 ' Thai, Lao: the font has them in their place, from the end of the letter on
        Left = X + MemLong(G + G_LEFT)
        If MemLong(G + G_LEFT) >= 0 Then Left = X - MemLong(G + G_WIDE)
        Exit Sub
    End If
    Left = BaseX + MemLong(Base + G_LEFT) + (MemLong(Base + G_WIDE) - MemLong(G + G_WIDE)) \ 2
    If Code >= 880 Then Exit Sub
    high = MemLong(Base + G_TOP): low = Top - MemLong(G + G_HIGH)
    If low > 0 And low <= high Then Top = high + 1 + MemLong(G + G_HIGH)
End Sub
