Attribute VB_Name = "FreeType"
' The font files of the system: fontconfig finds them, FreeType opens them. A face (a font file) is known by its number here and stays open.
' All of this is used by one thread at a time: whoever calls holds FontLock (FreeType's faces are not made for more).
Option Explicit

Private Declare Function FT_Init_FreeType Lib "libfreetype.so.6" (ByRef Library As LongPtr) As Long
Private Declare Function FT_Property_Set Lib "libfreetype.so.6" (ByVal Library As LongPtr, _
    ByVal Module As String, ByVal Name As String, ByRef Value As Long) As Long
Private Declare Function FT_New_Face Lib "libfreetype.so.6" (ByVal Library As LongPtr, ByVal Path As LongPtr, _
    ByVal Index As LongPtr, ByRef Face As LongPtr) As Long
Private Declare Function FT_Get_Char_Index Lib "libfreetype.so.6" (ByVal Face As LongPtr, ByVal Code As LongPtr) As Long
Private Declare Function FT_Set_Char_Size Lib "libfreetype.so.6" (ByVal Face As LongPtr, _
    ByVal Wide As LongPtr, ByVal High As LongPtr, ByVal XDpi As Long, ByVal YDpi As Long) As Long
Private Declare Function FT_Select_Size Lib "libfreetype.so.6" (ByVal Face As LongPtr, ByVal Index As Long) As Long
Private Declare Function FT_Load_Glyph Lib "libfreetype.so.6" (ByVal Face As LongPtr, ByVal Glyph As Long, ByVal Flags As Long) As Long
Private Declare Function FT_Render_Glyph Lib "libfreetype.so.6" (ByVal Slot As LongPtr, ByVal Mode As Long) As Long
Private Declare Function FT_Outline_EmboldenXY Lib "libfreetype.so.6" (ByVal Outline As LongPtr, ByVal X As LongPtr, ByVal Y As LongPtr) As Long
Private Declare Sub FT_Outline_Transform Lib "libfreetype.so.6" (ByVal Outline As LongPtr, ByVal Matrix As LongPtr)
Private Declare Function FT_Get_Kerning Lib "libfreetype.so.6" (ByVal Face As LongPtr, ByVal First As Long, _
    ByVal Second As Long, ByVal Mode As Long, ByVal Vector As LongPtr) As Long
Private Declare Function FT_Load_Sfnt_Table Lib "libfreetype.so.6" (ByVal Face As LongPtr, _
    ByVal Tag As LongPtr, ByVal Offset As LongPtr, ByVal Buffer As LongPtr, ByRef Length As LongPtr) As Long

Private Declare Function FcPatternCreate Lib "libfontconfig.so.1" () As LongPtr
Private Declare Sub FcPatternDestroy Lib "libfontconfig.so.1" (ByVal Pattern As LongPtr)
Private Declare Function FcPatternAddString Lib "libfontconfig.so.1" (ByVal Pattern As LongPtr, ByVal Name As String, ByVal Text As LongPtr) As Long
Private Declare Function FcPatternAddInteger Lib "libfontconfig.so.1" (ByVal Pattern As LongPtr, ByVal Name As String, ByVal Value As Long) As Long
Private Declare Function FcPatternAddBool Lib "libfontconfig.so.1" (ByVal Pattern As LongPtr, ByVal Name As String, ByVal Value As Long) As Long
Private Declare Function FcPatternGetCharSet Lib "libfontconfig.so.1" (ByVal Pattern As LongPtr, _
    ByVal Name As String, ByVal Index As Long, ByRef Chars As LongPtr) As Long
Private Declare Function FcPatternGetBool Lib "libfontconfig.so.1" (ByVal Pattern As LongPtr, _
    ByVal Name As String, ByVal Index As Long, ByRef Value As Long) As Long
Private Declare Function FcPatternGetString Lib "libfontconfig.so.1" (ByVal Pattern As LongPtr, _
    ByVal Name As String, ByVal N As Long, ByRef Text As LongPtr) As Long
Private Declare Function FcPatternGetInteger Lib "libfontconfig.so.1" (ByVal Pattern As LongPtr, _
    ByVal Name As String, ByVal N As Long, ByRef Value As Long) As Long
Private Declare Function FcConfigSubstitute Lib "libfontconfig.so.1" (ByVal Config As LongPtr, ByVal Pattern As LongPtr, ByVal Kind As Long) As Long
Private Declare Sub FcDefaultSubstitute Lib "libfontconfig.so.1" (ByVal Pattern As LongPtr)
Private Declare Function FcFontMatch Lib "libfontconfig.so.1" (ByVal Config As LongPtr, ByVal Pattern As LongPtr, ByRef Result As Long) As LongPtr
Private Declare Function FcFontSort Lib "libfontconfig.so.1" (ByVal Config As LongPtr, ByVal Pattern As LongPtr, ByVal Trim As Long, _
    ByVal Chars As LongPtr, ByRef Result As Long) As LongPtr
Private Declare Function FcCharSetHasChar Lib "libfontconfig.so.1" (ByVal Chars As LongPtr, ByVal Code As Long) As Long
Private Declare Function FcObjectSetCreate Lib "libfontconfig.so.1" () As LongPtr
Private Declare Function FcObjectSetAdd Lib "libfontconfig.so.1" (ByVal Names As LongPtr, ByVal Name As String) As Long
Private Declare Sub FcObjectSetDestroy Lib "libfontconfig.so.1" (ByVal Names As LongPtr)
Private Declare Function FcFontList Lib "libfontconfig.so.1" (ByVal Config As LongPtr, ByVal Pattern As LongPtr, ByVal Names As LongPtr) As LongPtr
Private Declare Sub FcFontSetDestroy Lib "libfontconfig.so.1" (ByVal Fonts As LongPtr)

' Where things are in FreeType's records.
Private Const FACE_FLAGS As Long = 16
Private Const FACE_STYLE As Long = 24
Private Const FACE_NAME As Long = 40
Private Const FACE_XMIN As Long = 104
Private Const FACE_UNITS As Long = 136
Private Const FACE_ASCENT As Long = 138      ' then descent, line height
Private Const FACE_SLOT As Long = 152
Private Const SLOT_ADVANCE As Long = 128
Private Const SLOT_FORMAT As Long = 144
Private Const SLOT_ROWS As Long = 152        ' then width, pitch, pixels, mode
Private Const SLOT_LEFT As Long = 192        ' then top
Private Const SLOT_OUTLINE As Long = 200

Private Const IS_SCALABLE As Long = 1
Private Const IS_FIXED As Long = 4
Private Const HAS_KERNING As Long = 64
Private Const LOAD_PLAIN As Long = 8         ' FT_LOAD_NO_BITMAP
Private Const LOAD_COLOR As Long = &H100000

Private Type Face
    Path As String
    Index As Long
    At As LongLong                           ' FT_Face
    Wide As Long                             ' the size it is set to, 1/64 pixels
    High As Long
End Type

' What a font file says about its lines (units of the em).
Public Type FaceSizes
    Units As Long
    Ascent As Long
    Descent As Long
    Gap As Long
    MinLeft As Long              ' the smallest distance before a character, after one, and how far one goes at least
    MinRight As Long
    MinAdvance As Long
    Average As Long
    Most As Long
    UnderAt As Long
    UnderHigh As Long
    StrikeAt As Long
    StrikeHigh As Long
    Fixed As Boolean
    Serif As Boolean
End Type

' How a character was drawn, for paper: there it is an outline of its font. Its picture has this just before its pixels.
Public Type GlyphSource
    Face As Long                             ' 0: it is only a picture
    Glyph As Long
    EmX As Long                              ' 1/64 pixels
    EmY As Long
    Bolder As Long
    Leaning As Long
    Left As Long                             ' the picture's corner, from the place the character stands on
    Top As Long
    Code As Long                             ' the character
End Type

' A drawn character: a byte for each pixel.
Public Type GlyphPicture
    Advance As Long
    Left As Long
    Top As Long                              ' from the line the letters stand on up
    Wide As Long
    High As Long
    Pitch As Long
    Bits As LongLong                         ' FreeType's own, until the next character
    Dots As Boolean                          ' 1 bit for each pixel
    Colors As Boolean                        ' 4 bytes for each pixel
    From As GlyphSource
End Type

Public FontLock As LongLong
Private mLibrary As LongPtr
Private mFaces() As Face                     ' from 1 on
Private mCount As Long
Private mSpares(0 To 1) As LongPtr            ' fontconfig's list of all fonts, the best ones first: for normal and for bold text

' ---------------------------------------------------------------- finding files

Private Sub AddName(ByVal Pattern As LongLong, ByVal Name As String)
    Dim n As LongLong, p As LongLong
    p = SysLin.Utf8Of(Name, n)
    FcPatternAddString Pattern, "family", p
    MemFree p
End Sub

' fontconfig's number for a weight.
Private Function WeightOf(ByVal Weight As Long) As Long
    Select Case Weight
    Case Is < 150: WeightOf = 0
    Case Is < 250: WeightOf = 40
    Case Is < 350: WeightOf = 50
    Case Is < 450: WeightOf = 80
    Case Is < 550: WeightOf = 100
    Case Is < 650: WeightOf = 180
    Case Is < 750: WeightOf = 200
    Case Is < 850: WeightOf = 205
    Case Else: WeightOf = 210
    End Select
End Function

' What fontconfig shall look for.
Private Function Wanted(ByVal Name As String, ByVal Weight As Long, ByVal Italic As Boolean) As LongPtr
    Wanted = FcPatternCreate()
    AddName Wanted, Name
    FcPatternAddInteger Wanted, "weight", WeightOf(Weight)
    FcPatternAddInteger Wanted, "slant", IIf(Italic, 100, 0)
    FcPatternAddBool Wanted, "scalable", 1
    FcConfigSubstitute 0, Wanted, 0
    FcDefaultSubstitute Wanted
End Function

' The number of the face that fontconfig finds for Name; 0: none. Exact: it has that name.
Private Function Match(ByVal Name As String, ByVal Weight As Long, ByVal Italic As Boolean, ByRef Exact As Boolean) As Long
    Dim p As LongPtr, m As LongPtr, r As Long, i As Long, text As LongPtr
    p = Wanted(Name, Weight, Italic)
    m = FcFontMatch(0, p, r)
    FcPatternDestroy p
    If m = 0 Then Exit Function
    Do While FcPatternGetString(m, "family", i, text) = 0
        If StrComp(SysLin.Utf16Of(text), Name, vbTextCompare) = 0 Then Exact = True
        i = i + 1
    Loop
    Match = FaceOf(m)
    FcPatternDestroy m
End Function

' The face that fontconfig's pattern tells of.
Private Function FaceOf(ByVal Pattern As LongPtr) As Long
    Dim text As LongPtr, i As Long, r As Long
    If FcPatternGetString(Pattern, "file", 0, text) <> 0 Then Exit Function
    r = FcPatternGetInteger(Pattern, "index", 0, i)
    FaceOf = OpenFace(text, i And &H7FFFFFFF)
End Function

Private Function OpenFace(ByVal Path As LongLong, ByVal Index As Long) As Long
    Dim i As Long, name As String, f As LongPtr
    name = SysLin.Utf16Of(Path)
    For i = 1 To mCount
        If mFaces(i).Index = Index Then
            If mFaces(i).Path = name Then OpenFace = i: Exit Function
        End If
    Next
    If mLibrary = 0 Then
        If FT_Init_FreeType(mLibrary) <> 0 Then mLibrary = 0: Exit Function
        i = 35                                ' the letters' hints in both directions: crisp, with whole widths, as GDI has them
        FT_Property_Set mLibrary, "truetype", "interpreter-version", i
    End If
    If FT_New_Face(mLibrary, Path, Index, f) <> 0 Then Exit Function
    mCount = mCount + 1
    ReDim Preserve mFaces(1 To mCount)
    mFaces(mCount).Path = name: mFaces(mCount).Index = Index: mFaces(mCount).At = f
    OpenFace = mCount
End Function

' The face with this name; without one: 0, or whatever fontconfig takes for it (Whatever).
Public Function FaceNamed(ByVal Name As String, ByVal Weight As Long, ByVal Italic As Boolean, ByVal Whatever As Boolean) As Long
    Dim f As Long, exact As Boolean
    f = Match(Name, Weight, Italic, exact)
    If f = 0 Then Exit Function
    If exact Or Whatever Then
        If (MemLongLong(mFaces(f).At + FACE_FLAGS) And IS_SCALABLE) <> 0 Then FaceNamed = f
    End If
End Function

' A face for a character that the font itself does not have; 0: no font has it.
Public Function FaceWith(ByVal Code As Long, ByVal Bold As Boolean) As Long
    Dim p As LongPtr, all As LongPtr, one As LongPtr, chars As LongPtr, i As Long, k As Long, r As Long, colors As Long
    k = -Bold
    If mSpares(k) = 0 Then
        p = Wanted("sans-serif", IIf(Bold, 700, 400), False)
        mSpares(k) = FcFontSort(0, p, 0, 0, r)
        FcPatternDestroy p
        If mSpares(k) = 0 Then Exit Function
    End If
    all = MemLongLong(mSpares(k) + 8)
    For k = 0 To 1                            ' (1: fonts with colors, when no other one has it)
        For i = 0 To MemLong(mSpares(-Bold)) - 1
            one = MemLongLong(all + i * 8^)
            colors = 0
            r = FcPatternGetBool(one, "color", 0, colors)
            If colors = k Then
                If FcPatternGetCharSet(one, "charset", 0, chars) = 0 Then
                    If FcCharSetHasChar(chars, Code) <> 0 Then
                        FaceWith = FaceOf(one)
                        If FaceWith <> 0 Then
                            If GlyphNumber(FaceWith, Code) <> 0 Then Exit Function
                        End If
                        FaceWith = 0
                    End If
                End If
            End If
        Next
    Next
End Function

' The names of all families, sorted.
Public Function FamilyNames(List() As String) As Long
    Dim p As LongLong, o As LongLong, s As LongLong, i As Long, k As Long, n As Long, text As LongPtr, t As String, gap As Long
    p = FcPatternCreate()
    FcPatternAddBool p, "scalable", 1
    o = FcObjectSetCreate()
    FcObjectSetAdd o, "family"
    s = FcFontList(0, p, o)
    FcObjectSetDestroy o
    FcPatternDestroy p
    If s = 0 Then Exit Function
    n = MemLong(s)
    If n > 0 Then ReDim List(0 To n - 1)
    For i = 0 To n - 1
        If FcPatternGetString(MemLongLong(MemLongLong(s + 8) + i * 8^), "family", 0, text) = 0 Then List(i) = SysLin.Utf16Of(text)
    Next
    FcFontSetDestroy s
    gap = n \ 2
    Do While gap > 0
        For i = gap To n - 1
            t = List(i): k = i
            Do While k >= gap
                If StrComp(List(k - gap), t, vbTextCompare) <= 0 Then Exit Do
                List(k) = List(k - gap): k = k - gap
            Loop
            List(k) = t
        Next
        gap = gap \ 2
    Loop
    For i = 0 To n - 1                       ' each name once
        If List(i) <> "" Then
            If FamilyNames = 0 Then
                List(0) = List(i): FamilyNames = 1
            ElseIf StrComp(List(FamilyNames - 1), List(i), vbTextCompare) <> 0 Then
                List(FamilyNames) = List(i): FamilyNames = FamilyNames + 1
            End If
        End If
    Next
    If FamilyNames > 0 Then ReDim Preserve List(0 To FamilyNames - 1)
End Function

' ---------------------------------------------------------------- a face

Public Function GlyphNumber(ByVal F As Long, ByVal Code As Long) As Long
    GlyphNumber = FT_Get_Char_Index(mFaces(F).At, Code)
End Function

' FreeType's own face.
Public Function FaceAt(ByVal F As Long) As LongLong
    FaceAt = mFaces(F).At
End Function

Public Function FaceTitle(ByVal F As Long) As String
    FaceTitle = SysLin.Utf16Of(MemLongLong(mFaces(F).At + FACE_NAME))
End Function

Public Function FaceBold(ByVal F As Long) As Boolean
    FaceBold = (MemLongLong(mFaces(F).At + FACE_STYLE) And 2) <> 0
End Function

Public Function FaceItalic(ByVal F As Long) As Boolean
    FaceItalic = (MemLongLong(mFaces(F).At + FACE_STYLE) And 1) <> 0
End Function

' How much closer the second of two characters stands to the first one: units of the em.
Public Function KernOf(ByVal F As Long, ByVal First As Long, ByVal Second As Long) As Long
    Dim v(0 To 1) As LongLong
    If (MemLongLong(mFaces(F).At + FACE_FLAGS) And HAS_KERNING) = 0 Then Exit Function
    If FT_Get_Kerning(mFaces(F).At, First, Second, 2, VarPtr(v(0))) = 0 Then KernOf = v(0)
End Function

Private Function Table(ByVal F As Long, ByVal Tag As Long, ByVal Into As LongLong, ByVal Bytes As LongLong) As Boolean
    Dim n As LongPtr
    n = Bytes
    Table = FT_Load_Sfnt_Table(mFaces(F).At, Tag, 0, Into, n) = 0
End Function

' A number of 16 bits, the high byte first.
Private Function Word(ByVal P As LongLong) As Long
    Word = MemByte(P) * 256& + MemByte(P + 1)
    If Word > 32767 Then Word = Word - 65536
End Function

Public Sub SizesOf(ByVal F As Long, ByRef S As FaceSizes)
    Dim b(0 To 25) As Long, p As LongLong, a As LongLong
    a = mFaces(F).At
    p = VarPtr(b(0))
    S.Units = MemInteger(a + FACE_UNITS) And 65535
    If S.Units = 0 Then S.Units = 1000
    S.Ascent = MemInteger(a + FACE_ASCENT): S.Descent = -MemInteger(a + FACE_ASCENT + 2)
    S.UnderAt = MemInteger(a + 148): S.UnderHigh = MemInteger(a + 150)
    S.UnderAt = S.UnderAt + S.UnderHigh \ 2             ' (FreeType has the middle of the line)
    S.StrikeAt = S.Units \ 4: S.StrikeHigh = S.UnderHigh
    S.Average = S.Units \ 2
    S.Most = MemLongLong(a + FACE_XMIN + 16) - MemLongLong(a + FACE_XMIN)
    S.Fixed = (MemLongLong(a + FACE_FLAGS) And IS_FIXED) <> 0
    If Table(F, &H4F532F32, p, 78) Then                  ' OS/2
        S.Average = Word(p + 2)
        S.StrikeHigh = Word(p + 26): S.StrikeAt = Word(p + 28)
        S.Serif = MemByte(p + 32) = 2 And MemByte(p + 33) > 1 And MemByte(p + 33) < 11
        S.Ascent = Word(p + 74) And 65535: S.Descent = Word(p + 76) And 65535
        If Table(F, &H68686561, p, 36) Then              ' hhea
            S.Gap = Word(p + 8) - (S.Ascent + S.Descent - (Word(p + 4) - Word(p + 6)))
            If S.Gap < 0 Then S.Gap = 0
            S.MinLeft = Word(p + 12): S.MinRight = Word(p + 14)
            S.MinAdvance = LeastAdvance(F, Word(p + 34) And 65535)
        End If
    End If
End Sub

' The smallest width in the table of N widths, without those that have none.
Private Function LeastAdvance(ByVal F As Long, ByVal N As Long) As Long
    Dim b() As Byte, i As Long, w As Long
    If N = 0 Then Exit Function
    ReDim b(0 To N * 4 - 1)
    If Not Table(F, &H686D7478, VarPtr(b(0)), N * 4^) Then Exit Function     ' hmtx
    LeastAdvance = 65535
    For i = 0 To N * 4 - 4 Step 4
        w = b(i) * 256& + b(i + 1)
        If w > 0 And w < LeastAdvance Then LeastAdvance = w
    Next
End Function

' Sets the size: the em in 1/64 pixels.
Private Sub Resize(ByRef F As Face, ByVal Wide As Long, ByVal High As Long)
    If F.Wide = Wide And F.High = High Then Exit Sub
    F.Wide = Wide: F.High = High
    FT_Set_Char_Size F.At, Wide, High, 72, 72
End Sub

' How far character Glyph goes at that size, in pixels.
Public Function AdvanceOf(ByVal F As Long, ByVal Glyph As Long, ByVal Wide As Long, ByVal High As Long) As Long
    Resize mFaces(F), Wide, High
    If FT_Load_Glyph(mFaces(F).At, Glyph, LOAD_PLAIN) <> 0 Then Exit Function
    AdvanceOf = (MemLongLong(MemLongLong(mFaces(F).At + FACE_SLOT) + SLOT_ADVANCE) + 32) \ 64
End Function

' Draws character Glyph. Bolder: pixels that its lines get wider; Leaning: it is made italic.
Public Sub Paint(ByVal F As Long, ByVal Glyph As Long, ByVal Wide As Long, ByVal High As Long, ByVal Bolder As Long, ByVal Leaning As Boolean, _
    ByRef G As GlyphPicture)
    Dim a As LongLong, s As LongLong, m(0 To 3) As LongLong
    a = mFaces(F).At
    s = MemLongLong(a + FACE_SLOT)
    If (MemLongLong(a + FACE_FLAGS) And IS_SCALABLE) = 0 Then
        FT_Select_Size a, 0
        If FT_Load_Glyph(a, Glyph, LOAD_COLOR) <> 0 Then Exit Sub
    Else
        Resize mFaces(F), Wide, High
        If FT_Load_Glyph(a, Glyph, LOAD_PLAIN) <> 0 Then Exit Sub
        If Bolder > 0 Then FT_Outline_EmboldenXY s + SLOT_OUTLINE, Bolder * 64&, 0
        If Leaning Then
            m(0) = 65536: m(1) = 22282: m(3) = 65536
            FT_Outline_Transform s + SLOT_OUTLINE, VarPtr(m(0))
        End If
    End If
    G.Advance = (MemLongLong(s + SLOT_ADVANCE) + 32) \ 64
    If MemLong(s + SLOT_FORMAT) = &H6F75746C Then         ' outl
        If FT_Render_Glyph(s, 0) <> 0 Then Exit Sub
    End If
    G.High = MemLong(s + SLOT_ROWS): G.Wide = MemLong(s + SLOT_ROWS + 4): G.Pitch = MemLong(s + SLOT_ROWS + 8)
    G.Bits = MemLongLong(s + SLOT_ROWS + 16)
    G.Dots = MemByte(s + SLOT_ROWS + 26) = 1: G.Colors = MemByte(s + SLOT_ROWS + 26) = 7
    G.Left = MemLong(s + SLOT_LEFT): G.Top = MemLong(s + SLOT_LEFT + 4)
    If (MemLongLong(a + FACE_FLAGS) And IS_SCALABLE) = 0 Then Exit Sub
    With G.From
        .Face = F: .Glyph = Glyph: .EmX = Wide: .EmY = High: .Bolder = Bolder: .Leaning = Leaning: .Left = G.Left: .Top = G.Top
    End With
End Sub
