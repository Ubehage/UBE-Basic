VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PdfFonts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The fonts in a PDF file: of each font file only the characters that the document has, as outlines (a CFF font), with what they mean, so that the text can
' be searched and copied. A character is known by its font there and its number in it.
Option Explicit

Private Declare Function FT_Load_Glyph Lib "libfreetype.so.6" (ByVal Face As LongPtr, ByVal Glyph As Long, ByVal Flags As Long) As Long
Private Declare Function FT_Outline_EmboldenXY Lib "libfreetype.so.6" (ByVal Outline As LongPtr, ByVal X As LongPtr, ByVal Y As LongPtr) As Long
Private Declare Sub FT_Outline_Transform Lib "libfreetype.so.6" (ByVal Outline As LongPtr, ByVal Matrix As LongPtr)
Private Declare Function FT_Get_Postscript_Name Lib "libfreetype.so.6" (ByVal Face As LongPtr) As LongPtr

Private Type PdfLetter
    Glyph As Long                 ' in the font file
    Code As Long                  ' the character
    Wide As Long                  ' thousandths of the em
    Ends As LongLong              ' where its outline ends in Shapes
    Same As Long                  ' the next letter with the same place in the table (PdfFonts.Find)
End Type

Private Type PdfFont
    Face As Long                  ' FreeType.bas
    Bolder As Long                ' how much wider its lines are made, thousandths of the em
    Leaning As Boolean
    Units As Long                 ' of the em
    Id As Long                    ' the object in the file
    Letters() As PdfLetter        ' from 0 (the empty box of every font) on
    Count As Long
    Shapes As ByteList
    First(0 To 255) As Long       ' where to look for a letter, by its number in the font file
End Type

Private mFonts() As PdfFont       ' from 1 on
Private mCount As Long
Private mAtX As Long              ' while an outline is written: where it is
Private mAtY As Long

Private Sub Class_Terminate()
    Dim i As Long
    For i = 1 To mCount: BytesFree mFonts(i).Shapes: Next
End Sub

' ---------------------------------------------------------------- the characters

' The number of a character in the font Font. Wide: how far it goes, in thousandths of the em. FontLock must be held.
Public Function LetterOf(G As GlyphSource, ByVal File As PdfFile, ByRef Font As Long, ByRef Wide As Long) As Long
    Dim f As Long, n As Long, bold As Long
    bold = Int(G.Bolder * 64000# / G.EmX + 0.5)
    For f = 1 To mCount
        If mFonts(f).Face = G.Face And mFonts(f).Bolder = bold And mFonts(f).Leaning = (G.Leaning <> 0) And mFonts(f).Count < 60000 Then Exit For
    Next
    If f > mCount Then AddFont G, bold, File.NewId()
    n = Find(mFonts(f), G)
    If n = 0 Then n = AddLetter(mFonts(f), G)
    Font = f
    Wide = mFonts(f).Letters(n).Wide
    LetterOf = n
End Function

Private Function Find(F As PdfFont, G As GlyphSource) As Long
    Dim n As Long
    n = F.First(G.Glyph And 255)
    Do While n <> 0
        If F.Letters(n).Glyph = G.Glyph And F.Letters(n).Code = G.Code Then Exit Do
        n = F.Letters(n).Same
    Loop
    Find = n
End Function

Private Sub AddFont(G As GlyphSource, ByVal Bolder As Long, ByVal Id As Long)
    Dim blank As GlyphSource
    mCount = mCount + 1
    ReDim Preserve mFonts(1 To mCount)
    With mFonts(mCount)
        .Face = G.Face: .Bolder = Bolder: .Leaning = G.Leaning <> 0: .Id = Id
        .Units = MemInteger(FaceAt(G.Face) + 136) And 65535
        If .Units = 0 Then .Units = 1000
        ReDim .Letters(0 To 63)
    End With
    blank = G: blank.Glyph = 0: blank.Code = 0
    AddLetter mFonts(mCount), blank
End Sub

Private Function AddLetter(F As PdfFont, G As GlyphSource) As Long
    Dim n As Long, slot As LongLong, m(0 To 3) As LongLong, wide As Long
    n = F.Count
    F.Count = n + 1
    If n > UBound(F.Letters) Then ReDim Preserve F.Letters(0 To n * 2)
    F.Letters(n).Glyph = G.Glyph: F.Letters(n).Code = G.Code
    F.Letters(n).Same = F.First(G.Glyph And 255)
    F.First(G.Glyph And 255) = n
    mAtX = 0: mAtY = 0
    If FT_Load_Glyph(FaceAt(F.Face), G.Glyph, 1) = 0 Then              ' FT_LOAD_NO_SCALE
        slot = MemLongLong(FaceAt(F.Face) + 152)
        wide = MemLongLong(slot + 80)
        F.Letters(n).Wide = Int(wide * 1000# / F.Units + 0.5)
        TypeNumber F.Shapes, wide
        If F.Bolder > 0 Then FT_Outline_EmboldenXY slot + 200, F.Bolder * CLngLng(F.Units) \ 1000, 0
        If F.Leaning Then
            m(0) = 65536: m(1) = 22282: m(3) = 65536
            FT_Outline_Transform slot + 200, VarPtr(m(0))
        End If
        If MemLong(slot + 144) = &H6F75746C Then Outline F.Shapes, slot + 200        ' outl
    End If
    BytesOne F.Shapes, 14                                                ' endchar
    F.Letters(n).Ends = F.Shapes.Count
    AddLetter = n
End Function

' ---------------------------------------------------------------- outlines as Type 2 charstrings

Private Sub TypeNumber(B As ByteList, ByVal V As Long)
    If V >= -107 And V <= 107 Then
        BytesOne B, V + 139
    ElseIf V >= 108 And V <= 1131 Then
        BytesOne B, 247 + (V - 108) \ 256
        BytesOne B, V - 108
    ElseIf V >= -1131 And V <= -108 Then
        BytesOne B, 251 + (-V - 108) \ 256
        BytesOne B, -V - 108
    Else
        BytesOne B, 28
        BytesTwo B, V
    End If
End Sub

Private Sub StepTo(B As ByteList, ByVal X As Long, ByVal Y As Long)
    TypeNumber B, X - mAtX
    TypeNumber B, Y - mAtY
    mAtX = X: mAtY = Y
End Sub

' A curve to X, Y. With one point between (Cubic False) it is a parabola, as TrueType has them.
Private Sub Curve(B As ByteList, ByVal Cubic As Boolean, ByVal X1 As Double, ByVal Y1 As Double, ByVal X2 As Double, ByVal Y2 As Double, ByVal X As Double, ByVal Y As Double)
    If Not Cubic Then
        X2 = X + (X1 - X) * 2 / 3: Y2 = Y + (Y1 - Y) * 2 / 3
        X1 = mAtX + (X1 - mAtX) * 2 / 3: Y1 = mAtY + (Y1 - mAtY) * 2 / 3
    End If
    StepTo B, Int(X1 + 0.5), Int(Y1 + 0.5)
    StepTo B, Int(X2 + 0.5), Int(Y2 + 0.5)
    StepTo B, Int(X + 0.5), Int(Y + 0.5)
    BytesOne B, 8                                                        ' rrcurveto
End Sub

' O: an FT_Outline: contours of points, each on the line, or beside it (the point of a parabola, or one of the two of a curve).
Private Sub Outline(B As ByteList, ByVal O As LongLong)
    Dim c As Long, first As Long, last As Long, i As Long, n As Long, k As Long, kind As Long, at As LongLong, tags As LongLong
    Dim x As Double, y As Double, x0 As Double, y0 As Double, x1 As Double, y1 As Double, x2 As Double, y2 As Double, held As Long
    at = MemLongLong(O + 8): tags = MemLongLong(O + 16)
    For c = 0 To MemInteger(O) - 1
        last = MemInteger(MemLongLong(O + 24) + c * 2)
        n = last - first + 1
        If n > 2 Then
            ' where it begins: on the first point of the line, or between two that are beside it
            k = first
            Do While k < last And (MemByte(tags + k) And 3) <> 1: k = k + 1: Loop
            x0 = MemLongLong(at + k * 16^): y0 = MemLongLong(at + k * 16^ + 8)
            If (MemByte(tags + k) And 3) <> 1 Then x0 = (x0 + MemLongLong(at + first * 16^)) / 2: y0 = (y0 + MemLongLong(at + first * 16^ + 8)) / 2
            StepTo B, Int(x0 + 0.5), Int(y0 + 0.5)
            BytesOne B, 21                                               ' rmoveto
            If (MemByte(tags + k) And 3) = 1 Then n = n - 1
            held = 0
            For i = 1 To n + 1
                If i > n Then
                    kind = 1: x = x0: y = y0
                Else
                    k = k + 1
                    If k > last Then k = first
                    kind = MemByte(tags + k) And 3
                    x = MemLongLong(at + k * 16^): y = MemLongLong(at + k * 16^ + 8)
                End If
                If kind = 1 Then
                    If held = 0 Then
                        If i <= n Then StepTo B, Int(x + 0.5), Int(y + 0.5): BytesOne B, 5          ' rlineto (the last one is made by the end)
                    Else
                        Curve B, held = 2, x1, y1, x2, y2, x, y
                    End If
                    held = 0
                ElseIf held = 0 Then
                    x1 = x: y1 = y: held = 1
                ElseIf kind = 2 Then
                    x2 = x: y2 = y: held = 2
                Else
                    Curve B, False, x1, y1, 0, 0, (x1 + x) / 2, (y1 + y) / 2
                    x1 = x: y1 = y
                End If
            Next
        End If
        first = last + 1
    Next
End Sub

' ---------------------------------------------------------------- into the file

' The entries for the pages' resources.
Public Function Names() As String
    Dim i As Long
    For i = 1 To mCount: Names = Names & "/F" & i & " " & mFonts(i).Id & " 0 R": Next
End Function

Public Sub WriteAll(ByVal File As PdfFile)
    Dim i As Long
    For i = 1 To mCount: WriteFont File, mFonts(i), i: Next
End Sub

Private Sub WriteFont(ByVal File As PdfFile, F As PdfFont, ByVal Nr As Long)
    Dim name As String, a As LongLong, i As Long, k As Double, part As Long, info As Long, stream As Long, words As Long
    Dim b As ByteList, n As LongLong, box As String
    a = FaceAt(F.Face)
    If FT_Get_Postscript_Name(a) <> 0 Then name = Utf16Of(FT_Get_Postscript_Name(a))
    For i = 1 To Len(name)                                               ' (only letters, digits and a line)
        If Not Mid$(name, i, 1) Like "[A-Za-z0-9-]" Then Mid$(name, i, 1) = "-"
    Next
    If name = "" Then name = "Font"
    name = "UB" & Chr$(65 + Nr \ 17576 Mod 26) & Chr$(65 + Nr \ 676 Mod 26) & Chr$(65 + Nr \ 26 Mod 26) & Chr$(65 + Nr Mod 26) & "+" & name
    part = File.NewId(): info = File.NewId(): stream = File.NewId(): words = File.NewId()
    File.Whole F.Id, "<</Type/Font/Subtype/Type0/BaseFont/" & name & "/Encoding/Identity-H/DescendantFonts[" & part & " 0 R]/ToUnicode " & words & " 0 R>>"
    File.Begin part
    File.Text "<</Type/Font/Subtype/CIDFontType0/BaseFont/" & name & "/CIDSystemInfo<</Registry(Adobe)/Ordering(Identity)/Supplement 0>>/FontDescriptor " & _
        info & " 0 R/DW 0/W[0["
    For i = 0 To F.Count - 1: File.Text F.Letters(i).Wide & " ": Next
    File.Text "]]>>"
    File.Finish
    k = 1000 / F.Units
    For i = 0 To 3: box = box & CLng(MemLongLong(a + 104 + i * 8) * k) & " ": Next
    File.Whole info, "<</Type/FontDescriptor/FontName/" & name & "/Flags 4/FontBBox[" & box & "]/ItalicAngle " & IIf(F.Leaning Or FaceItalic(F.Face), -12, 0) & _
        "/Ascent " & CLng(MemInteger(a + 138) * k) & "/Descent " & CLng(MemInteger(a + 140) * k) & "/CapHeight 700/StemV " & IIf(F.Bolder > 0 Or FaceBold(F.Face), 140, 80) & _
        "/FontFile3 " & stream & " 0 R>>"
    CffFont F, name, b
    File.StreamBegin stream, "/Subtype/CIDFontType0C"
    File.StreamBytes b.At, b.Count
    File.StreamEnd n
    b.Count = 0
    Meanings F, b
    File.StreamBegin words, ""
    File.StreamBytes b.At, b.Count
    File.StreamEnd n
    BytesFree b
End Sub

' Which character each number stands for (a CMap).
Private Sub Meanings(F As PdfFont, B As ByteList)
    Dim i As Long, c As Long, left As Long
    BytesText B, "/CIDInit/ProcSet findresource begin 12 dict begin begincmap/CIDSystemInfo<</Registry(Adobe)/Ordering(UCS)/Supplement 0>>def" & vbLf & _
        "/CMapName/Adobe-Identity-UCS def/CMapType 2 def" & vbLf & "1 begincodespacerange<0000><FFFF>endcodespacerange" & vbLf
    For i = 1 To F.Count - 1
        If left = 0 Then
            left = F.Count - i
            If left > 100 Then left = 100
            BytesText B, left & " beginbfchar" & vbLf
        End If
        c = F.Letters(i).Code
        BytesText B, "<" & Hex4(i) & "><"
        If c > 65535 Then BytesText B, Hex4(&HD7C0& + c \ 1024) & Hex4(&HDC00& + (c And 1023)) Else BytesText B, Hex4(c)
        BytesText B, ">" & vbLf
        left = left - 1
        If left = 0 Then BytesText B, "endbfchar" & vbLf
    Next
    BytesText B, "endcmap CMapName currentdict/CMap defineresource pop end end" & vbLf
End Sub

Private Function Hex4(ByVal V As Long) As String
    Hex4 = Right$("000" & Hex$(V), 4)
End Function

' ---------------------------------------------------------------- the CFF font

' The table at the head of a list of Count things: where each one ends.
Private Sub CffIndex(B As ByteList, ByVal Count As Long)
    BytesTwo B, Count
    BytesOne B, 4
    BytesFour B, 1
End Sub

' A number of always five bytes in a dictionary.
Private Sub CffLong(B As ByteList, ByVal V As Long)
    BytesOne B, 29
    BytesFour B, V
End Sub

' A number with decimals: half a byte for each sign.
Private Sub CffReal(B As ByteList, ByVal V As Double)
    Dim s As String, i As Long, n(0 To 31) As Long
    s = Replace(Replace(Format$(V, "0.############"), ",", "."), " ", "")
    For i = 1 To Len(s)
        n(i - 1) = IIf(Mid$(s, i, 1) = ".", 10, Val(Mid$(s, i, 1)))
    Next
    n(Len(s)) = 15: n(Len(s) + 1) = 15
    BytesOne B, 30
    For i = 0 To Len(s) Step 2: BytesOne B, n(i) * 16 + n(i + 1): Next
End Sub

Private Sub CffFont(F As PdfFont, ByVal Name As String, B As ByteList)
    Dim top As ByteList, i As Long, ends As Long, places As Long, k As Long
    BytesFour B, &H1000404                                               ' version 1.0, its own size, the size of places
    CffIndex B, 1
    BytesFour B, Len(Name) + 1
    BytesText B, Name
    ' the dictionary: its numbers all have five bytes, so what comes after it has its place already
    If F.Units <> 1000 Then
        CffReal top, 1 / F.Units
        BytesOne top, 139: BytesOne top, 139
        CffReal top, 1 / F.Units
        BytesOne top, 139: BytesOne top, 139
        BytesOne top, 12: BytesOne top, 7                                ' FontMatrix
    End If
    For i = 0 To 3: CffLong top, MemLongLong(FaceAt(F.Face) + 104 + i * 8): Next
    BytesOne top, 5                                                      ' FontBBox
    places = B.Count + 11 + top.Count + 23
    ' names for the characters: g1, g2 ...
    For i = 1 To F.Count - 1: ends = ends + Len("g" & i): Next
    ends = places + IIf(F.Count > 1, 3 + 4 * F.Count + ends, 2) + 2      ' (then no global subroutines)
    CffLong top, ends: BytesOne top, 15                                  ' charset
    CffLong top, ends + 5: BytesOne top, 17                              ' CharStrings
    CffLong top, 2: CffLong top, ends + 5 + 3 + 4 * (F.Count + 1) + F.Shapes.Count: BytesOne top, 18          ' Private
    CffIndex B, 1
    BytesFour B, top.Count + 1
    BytesCopy B, top.At, top.Count
    BytesFree top
    If F.Count > 1 Then
        CffIndex B, F.Count - 1
        k = 1
        For i = 1 To F.Count - 1
            k = k + Len("g" & i)
            BytesFour B, k
        Next
        For i = 1 To F.Count - 1: BytesText B, "g" & i: Next
    Else
        BytesTwo B, 0
    End If
    BytesTwo B, 0
    BytesOne B, 2                                                        ' the names from number 391 on
    BytesTwo B, 391
    BytesTwo B, IIf(F.Count > 1, F.Count - 2, 0)
    CffIndex B, F.Count
    For i = 0 To F.Count - 1: BytesFour B, F.Letters(i).Ends + 1: Next
    BytesCopy B, F.Shapes.At, F.Shapes.Count
    BytesOne B, 139                                                      ' widths are as they say: 0 before each
    BytesOne B, 21
End Sub
