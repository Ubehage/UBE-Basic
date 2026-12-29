Attribute VB_Name = "Transfers"
' Values for other programs and from them, as X11's programs pass them on (XSelection.cls): bytes, of a type with a name ("target"). The
' formats are in ClipFormats.bas; win-lib has a module with the same purpose.
'
' A value goes in two steps. Packed makes the program's own bytes of it, for which its thread is needed: a text as UTF-16, text formats
' with a name in the program's code page, a bitmap as a file with 24 bits a pixel, a metafile as its file. Converted makes of those what a
' target wants; it works with bytes only, so any thread may call it. Blocks of bytes come from MemAlloc.
Option Explicit

Private mNames() As String                ' the formats with a name: number 49152 is the first
Private mCount As Long
Private mLock As LongLong
Private mCrc(0 To 255) As Long

' ---------------------------------------------------------------- formats with a name

Public Function FormatNamed(ByVal Name As String) As Long
    Dim i As Long
    SysLockEnter mLock
    For i = 0 To mCount - 1
        If SameWord(mNames(i), Name) Then Exit For
    Next
    If i = mCount Then
        ReDim Preserve mNames(0 To i)
        mNames(i) = Name
        mCount = i + 1
    End If
    SysLockLeave mLock
    FormatNamed = 49152 + i
End Function

Public Function HasName(ByVal Code As Long) As Boolean
    HasName = Code >= 49152 And Code < 49152 + mCount
End Function

' ---------------------------------------------------------------- targets

' The targets a format is offered as, with a space between them; the best one for a reader first.
Public Function OfferedAs(ByVal Code As Long) As String
    Select Case Code
    Case 1, 13: OfferedAs = "UTF8_STRING text/plain;charset=utf-8 text/plain STRING TEXT"
    Case 2, 8: OfferedAs = "image/png image/bmp"
    Case 3: OfferedAs = "image/x-wmf image/wmf"
    Case 14: OfferedAs = "image/x-emf image/emf"
    Case 15: OfferedAs = "text/uri-list"
    Case FormatCode(vbCFRTF): OfferedAs = "text/rtf application/rtf text/richtext"
    Case FormatCode(vbCFLink): OfferedAs = "application/x-ube-link"
    Case Else: OfferedAs = "application/x-ube-format-" & Code
    End Select
End Function

' The targets a format is read from: some programs know only other names or kinds.
Public Function ReadAs(ByVal Code As Long) As String
    ReadAs = OfferedAs(Code)
    Select Case Code
    Case 1, 13: ReadAs = ReadAs & " text/plain;charset=UTF-8"
    Case 2, 8: ReadAs = ReadAs & " image/x-bmp image/x-MS-bmp image/gif image/jpeg"
    Case 3: ReadAs = ReadAs & " application/x-wmf"
    Case 14: ReadAs = ReadAs & " application/x-emf"
    Case 15: ReadAs = ReadAs & " x-special/gnome-copied-files"
    End Select
End Function

' ---------------------------------------------------------------- out

Public Function BlockOf(ByVal Source As LongLong, ByVal N As LongLong) As LongLong
    BlockOf = MemAlloc(N + 2)
    MemCopy BlockOf, Source, N
End Function

' The program's own bytes of Value (as Fitting gives it): a new block, N bytes.
Public Function Packed(ByVal Value As Variant, ByVal Code As Long, ByRef N As LongLong) As LongLong
    Dim b() As Byte, p As StdPicture, t As String
    If IsObject(Value) Then
        Set p = Value
        If Code = 2 Or Code = 8 Then p.SolidDib b: Packed = BitmapFile(VarPtr(b(0)), N): Exit Function
        p.FileBytes b
    ElseIf VarType(Value) = vbString Then
        t = Value
        If Code = 1 Or Code = 13 Then N = LenB(t): Packed = BlockOf(StrPtr(t), N): Exit Function
        If t = "" Then N = 0: Packed = MemAlloc(1): Exit Function
        b = StrConv(t, vbFromUnicode)
    Else
        b = Value
    End If
    N = UBound(b) - LBound(b) + 1^
    If N > 0 Then Packed = BlockOf(VarPtr(b(LBound(b))), N) Else Packed = MemAlloc(1)
End Function

' The names of files as a list of addresses, a line each.
Public Function PackedFiles(Names() As String, ByVal Count As Long, ByRef N As LongLong) As LongLong
    Dim i As Long, at As LongLong, size As LongLong, s As LongLong, k As LongLong, c As Long, name As String, all As String
    For i = 0 To Count - 1
        name = Names(i)
        If Strings.Left$(name, 1) <> "/" Then name = CurDir$() & "/" & name
        s = Utf8Of(name, size)
        name = Space$(size * 3)
        at = 0
        For k = 0 To size - 1
            c = MemByte(s + k)
            Select Case c
            Case 45 To 57, 65 To 90, 95, 97 To 122, 126                      ' - . / 0-9 A-Z _ a-z ~
                MemInteger(StrPtr(name) + at * 2) = c
                at = at + 1
            Case Else
                MemInteger(StrPtr(name) + at * 2) = 37                       ' %
                MemInteger(StrPtr(name) + at * 2 + 2) = Asc(Hex$(c \ 16))
                MemInteger(StrPtr(name) + at * 2 + 4) = Asc(Hex$(c And 15))
                at = at + 3
            End Select
        Next
        MemFree s
        all = all & "file://" & Strings.Left$(name, at) & vbCrLf
    Next
    PackedFiles = Utf8Of(all, N)
End Function

' SolidDib's picture (32 bits a pixel) as a bitmap file with 24.
Private Function BitmapFile(ByVal P As LongLong, ByRef N As LongLong) As LongLong
    Dim w As Long, h As Long, stride As LongLong, x As Long, y As Long, s As LongLong, d As LongLong
    w = MemLong(P + 4): h = MemLong(P + 8)
    stride = ((w * 24^ + 31) \ 32) * 4
    N = 54 + stride * h
    BitmapFile = MemAlloc(N)
    MemInteger(BitmapFile) = &H4D42
    MemLong(BitmapFile + 2) = N: MemLong(BitmapFile + 10) = 54
    MemLong(BitmapFile + 14) = 40: MemLong(BitmapFile + 18) = w: MemLong(BitmapFile + 22) = h
    MemInteger(BitmapFile + 26) = 1: MemInteger(BitmapFile + 28) = 24
    MemLong(BitmapFile + 34) = stride * h
    s = P + 40
    For y = 0 To h - 1
        d = BitmapFile + 54 + stride * y
        For x = 0 To w - 1
            MemInteger(d) = MemInteger(s): MemByte(d + 2) = MemByte(s + 2)
            d = d + 3: s = s + 4
        Next
    Next
End Function

' What the target Name of a format gets, made of the program's own bytes at P: a new block, Size bytes.
Public Function Converted(ByVal P As LongLong, ByVal N As LongLong, ByVal Code As Long, ByVal Name As String, ByRef Size As LongLong) As LongLong
    If Code = 1 Or Code = 13 Then
        Converted = TextFor(P, N \ 2, Name = "STRING", Size)
    ElseIf Name = "image/png" Then
        Converted = PngFile(P, Size)
    Else
        Size = N
        Converted = BlockOf(P, N)
    End If
End Function

' A text for others: a line ends with LF alone. Latin: ISO 8859-1, with ? for what that has not; else UTF-8.
Private Function TextFor(ByVal P As LongLong, ByVal Units As LongLong, ByVal Latin As Boolean, ByRef Size As LongLong) As LongLong
    Dim t As LongLong, i As LongLong, k As LongLong, c As Long
    t = MemAlloc(Units * 2 + 2)
    For i = 0 To Units - 1
        c = MemInteger(P + i * 2)
        If c <> 13 Or MemInteger(P + i * 2 + 2) <> 10 Then MemInteger(t + k * 2) = c: k = k + 1      ' (two zeros stand behind the text)
    Next
    If Latin Then
        For i = 0 To k - 1
            c = MemInteger(t + i * 2)
            If c < 0 Or c > 255 Then c = 63
            MemByte(t + i) = c
        Next
        Size = k
        TextFor = t
    Else
        Size = SysNarrowEncode(t, k, 0, 0)
        TextFor = MemAlloc(Size + 1)
        SysNarrowEncode t, k, TextFor, Size
        MemFree t
    End If
End Function

' ---------------------------------------------------------------- a PNG file, whose data is not compressed

Private Sub PutBig(ByVal At As LongLong, ByVal Value As LongLong)
    MemByte(At) = Value \ 16777216
    MemByte(At + 1) = (Value \ 65536) And 255
    MemByte(At + 2) = (Value \ 256) And 255
    MemByte(At + 3) = Value And 255
End Sub

' A part of the file: its length, its kind (4 letters), N bytes that stand at At + 8 already, their check sum. Gives where the next begins.
Private Function Part(ByVal At As LongLong, ByVal Kind As Long, ByVal N As LongLong) As LongLong
    Dim c As LongLong, i As LongLong, k As Long
    If mCrc(255) = 0 Then
        For i = 0 To 255
            c = i
            For k = 1 To 8: c = (c \ 2) Xor (&HEDB88320^ * (c And 1)): Next
            MemLong(VarPtr(mCrc(i))) = MemLong(VarPtr(c))
        Next
    End If
    PutBig At, N
    MemLong(At + 4) = Kind
    c = &HFFFFFFFF^
    For i = At + 4 To At + 7 + N
        c = (c \ 256) Xor (mCrc((c Xor MemByte(i)) And 255) And &HFFFFFFFF^)
    Next
    PutBig At + 8 + N, c Xor &HFFFFFFFF^
    Part = At + 12 + N
End Function

' Of the bitmap file that BitmapFile made. The rows (a zero and the pixels, from the top one on) are cut into pieces of at most 65535 bytes.
Private Function PngFile(ByVal Bmp As LongLong, ByRef Size As LongLong) As LongLong
    Dim w As LongLong, h As LongLong, stride As LongLong, row As LongLong, raw As LongLong, rows As LongLong, x As LongLong, y As LongLong, s As LongLong, d As LongLong
    Dim at As LongLong, k As LongLong, n As LongLong, a As LongLong, b As LongLong, i As LongLong
    w = MemLong(Bmp + 18): h = MemLong(Bmp + 22)
    stride = ((w * 24 + 31) \ 32) * 4
    row = w * 3 + 1
    rows = MemAlloc(row * h)
    For y = 0 To h - 1
        s = Bmp + 54 + (h - 1 - y) * stride
        d = rows + y * row + 1
        For x = 1 To w
            MemByte(d) = MemByte(s + 2): MemByte(d + 1) = MemByte(s + 1): MemByte(d + 2) = MemByte(s)
            d = d + 3: s = s + 3
        Next
    Next
    raw = row * h
    PngFile = MemAlloc(100 + raw + (raw \ 65535 + 1) * 5)
    MemLongLong(PngFile) = &HA1A0A0D474E5089^                                ' what every PNG file begins with
    PutBig PngFile + 16, w: PutBig PngFile + 20, h
    MemByte(PngFile + 24) = 8: MemByte(PngFile + 25) = 2                     ' 8 bits a color, red, green and blue
    at = Part(PngFile + 8, &H52444849, 13)                                   ' IHDR
    d = at + 8
    MemInteger(d) = &H178: d = d + 2
    a = 1
    Do While k < raw
        n = IIf(raw - k > 65535, 65535, raw - k)
        MemByte(d) = IIf(k + n = raw, 1, 0)
        MemByte(d + 1) = n And 255: MemByte(d + 2) = n \ 256
        MemByte(d + 3) = 255 - (n And 255): MemByte(d + 4) = 255 - n \ 256
        MemCopy d + 5, rows + k, n
        For i = rows + k To rows + k + n - 1                                 ' Adler's check sum
            a = a + MemByte(i): b = b + a
            If (i And 4095) = 0 Then a = a Mod 65521: b = b Mod 65521
        Next
        a = a Mod 65521: b = b Mod 65521
        d = d + 5 + n
        k = k + n
    Loop
    MemFree rows
    PutBig d, b * 65536 + a
    at = Part(at, &H54414449, d + 4 - at - 8)                                ' IDAT
    Size = Part(at, &H444E4549, 0) - PngFile                                 ' IEND
End Function

' ---------------------------------------------------------------- in

' The value that the N bytes at P are, as the program gets it. Name: the target they came as, or "" for the program's own bytes.
Public Function Unpacked(ByVal P As LongLong, ByVal N As LongLong, ByVal Code As Long, ByVal Name As String) As Variant
    Select Case Code
    Case 2, 8, 3, 14
        Set Unpacked = PictureFrom(P, N, Code)
    Case Else
        Unpacked = UnpackedData(P, N, Code, Name)
    End Select
End Function

' The same for what is no picture.
Public Function UnpackedData(ByVal P As LongLong, ByVal N As LongLong, ByVal Code As Long, ByVal Name As String) As Variant
    Dim b() As Byte, s As LongLong
    Select Case Code
    Case 1, 13
        If Name <> "" Then UnpackedData = TextFrom(P, N, Name = "STRING"): Exit Function
        If N = 0 Then UnpackedData = "": Exit Function
        s = StrAlloc(N)
        MemCopy s, P, N
        UnpackedData = StrTake(s)
    Case Else
        If N = 0 Then
            If IsTextFormat(Code) Then UnpackedData = "" Else UnpackedData = b
            Exit Function
        End If
        ReDim b(1 To N)
        MemCopy VarPtr(b(1)), P, N
        If IsTextFormat(Code) Then UnpackedData = UpToNul(StrConv(b, vbUnicode)) Else UnpackedData = b
    End Select
End Function

' A text of another program: every line ends with CR LF for this one, and the text at a zero.
Private Function TextFrom(ByVal P As LongLong, ByVal N As LongLong, ByVal Latin As Boolean) As String
    Dim t As LongLong, k As LongLong, i As LongLong, lines As LongLong, c As Long, before As Long, s As LongLong, d As LongLong
    t = MemAlloc(N * 2 + 2)
    If Latin Then
        For i = 0 To N - 1: MemInteger(t + i * 2) = MemByte(P + i): Next
        k = N
    Else
        k = SysNarrowDecode(P, N, t)
    End If
    For i = 0 To k - 1
        c = MemInteger(t + i * 2)
        If c = 0 Then k = i: Exit For
        If c = 10 And before <> 13 Then lines = lines + 1
        before = c
    Next
    If k > 0 Then
        s = StrAlloc((k + lines) * 2)
        d = s
        before = 0
        For i = 0 To k - 1
            c = MemInteger(t + i * 2)
            If c = 10 And before <> 13 Then MemInteger(d) = 13: d = d + 2
            MemInteger(d) = c: d = d + 2
            before = c
        Next
        TextFrom = StrTake(s)
    End If
    MemFree t
End Function

' Error 481 when it is no picture of that kind.
Private Function PictureFrom(ByVal P As LongLong, ByVal N As LongLong, ByVal Code As Long) As StdPicture
    Dim k As Long
    k = PictureKind(P, N)
    If Code = 3 And k = 0 And N > 18 Then
        If (MemLong(P) And &HFFFFFFFD) = &H90001 Then Set PictureFrom = MetaWithSize(P, N, 0, 0): Exit Function     ' it has no size
    End If
    If (Code = 2 Or Code = 8) And (k < 1 Or k > 4) Or Code = 3 And k <> 7 Or Code = 14 And k <> 8 Then FormError 481
    Set PictureFrom = PictureOf(P, N, 0, 0, 0)
End Function

' The names of the files in a list of addresses; how many. Addresses of other things are left out.
Public Function UnpackedFiles(ByVal P As LongLong, ByVal N As LongLong, Names() As String) As Long
    Dim i As LongLong, first As LongLong, t As LongLong, k As LongLong, c As Long
    t = MemAlloc(N + 1)
    ReDim Names(0 To 15)
    For i = 0 To N
        If i < N Then c = MemByte(P + i) Else c = 10
        If c = 10 Or c = 13 Or c = 0 Then
            k = PathIn(P + first, i - first, t)
            If k > 0 Then
                If UnpackedFiles > UBound(Names) Then ReDim Preserve Names(0 To UnpackedFiles * 2)
                MemByte(t + k) = 0
                Names(UnpackedFiles) = Utf16Of(t)
                UnpackedFiles = UnpackedFiles + 1
            End If
            first = i + 1
        End If
    Next
    MemFree t
End Function

' The path in a line that is the address of a file (file:///path, file://computer/path), written at Out; how long it is, 0 for none.
Private Function PathIn(ByVal P As LongLong, ByVal N As LongLong, ByVal Out As LongLong) As LongLong
    Dim i As LongLong, c As Long, h As Long
    If N < 6 Then Exit Function
    If MemLong(P) <> &H656C6966 Or MemByte(P + 4) <> 58 Then Exit Function   ' file:
    i = 5
    If N > 7 Then If MemInteger(P + 5) = &H2F2F Then i = 7                   ' //
    Do While i < N
        If MemByte(P + i) = 47 Then Exit Do
        i = i + 1
    Loop
    Do While i < N
        c = MemByte(P + i)
        If c = 37 And i + 2 < N Then
            h = HexAt(P + i + 1) * 16 + HexAt(P + i + 2)
            If h > 0 Then c = h: i = i + 2
        End If
        MemByte(Out + PathIn) = c
        PathIn = PathIn + 1
        i = i + 1
    Loop
End Function

' (-300: it is none, and what is made of it is less than zero)
Private Function HexAt(ByVal P As LongLong) As Long
    Select Case MemByte(P)
    Case 48 To 57: HexAt = MemByte(P) - 48
    Case 65 To 70: HexAt = MemByte(P) - 55
    Case 97 To 102: HexAt = MemByte(P) - 87
    Case Else: HexAt = -300
    End Select
End Function
