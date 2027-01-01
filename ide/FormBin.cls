VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FormBin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a form's file keeps beside it (.frx, .ctx, .pgx, .dox): pictures, lists, texts with several lines. The head names a piece by its file and
' its place there. New pieces go to the end, so an older head, that Undo brings back, still finds its pieces; only what is saved is put
' together anew, in the order of the head, as VB6 does (ide/DESIGN.md "The designer").
Option Explicit

Private mFile() As String           ' per piece: the name in the head, in small letters
Private mPlace() As Long            ' the place there
Private mBytes() As String          ' and its bytes, a letter for each
Private mCount As Long
Private mOnly As String
Private mGiven As String             ' Give: a file that is not read from the disk
Private mGift() As Byte
Private mGiftSize As Long
Private mEnd As Long                ' where the next new piece gets its place

Private Sub Class_Initialize()
    ReDim mFile(0 To 15): ReDim mPlace(0 To 15): ReDim mBytes(0 To 15)
End Sub

' "Form1.frx":000C in a value, also with $ before it.
Public Function IsRef(ByVal Value As String, ByRef File As String, ByRef Place As Long) As Boolean
    Dim p As Long, k As Long, s As String
    If Left$(Value, 1) = "$" Then Value = Mid$(Value, 2)
    If Left$(Value, 1) <> """" Then Exit Function
    p = InStrRev(Value, """:")
    If p < 6 Then Exit Function
    File = LCase$(Mid$(Value, 2, p - 2))
    If InStr("|.frx|.ctx|.pgx|.dox|", "|" & Right$(File, 4) & "|") = 0 Then Exit Function
    s = Trim$(Mid$(Value, p + 2))
    If s = "" Or Len(s) > 8 Then Exit Function
    For k = 1 To Len(s)
        If InStr("0123456789ABCDEFabcdef", Mid$(s, k, 1)) = 0 Then Exit Function
    Next
    Place = Val("&H" & s & "&")
    IsRef = True
End Function

' All pieces that Head names are in the file File, whatever name they have there.
Public Sub LoadFrom(ByVal Head As String, ByVal File As String)
    mOnly = File
    Load Head, ""
    mOnly = ""
End Sub

' The next Load has the file Name in Bytes, whatever the disk has.
Public Sub Give(ByVal Name As String, ByRef Bytes() As Byte, ByVal Size As Long)
    mGiven = LCase$(Name): mGift = Bytes: mGiftSize = Size
End Sub

' Reads the pieces that Head names from the files in Folder. "" or the file that is missing.
Public Function Load(ByVal Head As String, ByVal Folder As String) As String
    Dim lines() As String, k As Long, p As Long, f As String, at As Long, i As Long, name As String, b() As Byte, size As Long, last As Long, j As Long, s As String
    lines = Split(Head, vbLf)
    For k = 0 To UBound(lines)
        If InStr(lines(k), """:") > 0 Then
            p = InStr(lines(k), "=")
            If p > 0 Then
                If IsRef(Trim$(Replace(Mid$(lines(k), p + 1), vbCr, "")), f, at) Then If Find(f, at) < 0 Then Add1 f, at, ""
            End If
        End If
    Next
    ' (a piece goes on to where the next one begins)
    For i = 0 To mCount - 1
        If mFile(i) <> name Then
            name = mFile(i)
            If mOnly <> "" Then
                f = mOnly
            ElseIf FileExists(JoinPath(Folder, name)) Then
                f = JoinPath(Folder, name)
            Else
                f = Exact(Head, name)
                f = JoinPath(Folder, f)
            End If
            If mOnly = "" And name = mGiven Then
                b = mGift: size = mGiftSize
            ElseIf FileExists(f) Then
                size = ReadBytesFile(f, b)
            Else
                size = 0: Load = f
            End If
            If size > mEnd Then mEnd = size
        End If
        last = size
        For j = 0 To mCount - 1
            If mFile(j) = name And mPlace(j) > mPlace(i) And mPlace(j) < last Then last = mPlace(j)
        Next
        If last > mPlace(i) Then
            s = Space$(last - mPlace(i))
            For j = mPlace(i) To last - 1
                Mid$(s, j - mPlace(i) + 1, 1) = ChrW$(b(j))
            Next
            mBytes(i) = s
        End If
    Next
End Function

' The values in Head that name a piece of the file Name which is not there with all its bytes, a line each: the value, a tab, the property with what has it.
' Bytes, Size: that file. A piece tells its length, each kind in its own way (PackText to PackPicture); of a kind that is not known, or when even its first bytes
' are cut, the file as it was before tells (WasSize 0: there is none).
Public Function Lacking(ByVal Head As String, ByVal Name As String, ByRef Bytes() As Byte, ByVal Size As Long, ByVal WasHead As String, ByVal WasName As String, ByRef Was() As Byte, ByVal WasSize As Long) As String
    Dim lines() As String, k As Long, p As Long, f As String, at As Long, v As String, w() As String, item(0 To 63) As String, kind(0 To 63) As String, n As Long, key As String, e As Long
    lines = Split(Replace(Head, vbCr, ""), vbLf)
    For k = 0 To UBound(lines)
        v = Trim$(lines(k))
        p = InStr(v, "=")
        If Left$(v, 6) = "Begin " Then
            If n < 63 Then n = n + 1
            w = Split(v & "  ", " ")
            kind(n) = LCase$(w(1)): item(n) = w(2)
        ElseIf Left$(v, 14) = "BeginProperty " Then
            If n < 63 Then n = n + 1
            w = Split(v & " ", " ")
            kind(n) = "": item(n) = w(1)
        ElseIf v = "End" Or v = "EndProperty" Then
            If n > 0 Then n = n - 1
        ElseIf p > 0 And InStr(v, """:") > 0 Then
            key = Trim$(Left$(v, p - 1))
            v = Trim$(Mid$(v, p + 1))
            If IsRef(v, f, at) Then
                If f = LCase$(Name) Then
                    e = EndOf(kind(n), LCase$(key), Left$(v, 1) = "$", Bytes, Size, at)
                    If e < 0 Then If IsStump(Bytes, Size, at, WasHead, WasName, Was, WasSize) Then e = Size + 1
                    If e > Size Then Lacking = Lacking & v & vbTab & key & IIf(item(n) = "", "", " of " & item(n)) & vbLf
                End If
            End If
        End If
    Next
End Function

' Where the piece at At ends, behind its last byte, also when the file is shorter; -1: it cannot be told. Kind: what has the property, in small letters.
Private Function EndOf(ByVal Kind As String, ByVal Key As String, ByVal IsLong As Boolean, ByRef Bytes() As Byte, ByVal Size As Long, ByVal At As Long) As Long
    Dim n As Long, k As Long, p As Long
    If At >= Size Then EndOf = At + 1: Exit Function
    EndOf = -1
    If IsLong Then
        EndOf = Counted(Bytes, Size, At, 4, At + 4)
    ElseIf Key = "oleobjectblob" Then
        If Kind = "vb.ole" Then EndOf = Counted(Bytes, Size, At + 2, 4, At + 24) Else EndOf = Counted(Bytes, Size, At, 4, At + 4)
    ElseIf Left$(Kind, 3) = "vb." And (Key = "list" Or Key = "itemdata" Or Key = "propertypages") Then
        k = IIf(Key = "propertypages", 4, 2)
        n = NumberAt(Bytes, Size, At, k)
        If n <= 0 Then EndOf = IIf(n = -2, -1, At + k): Exit Function
        p = At + 4
        For k = 1 To n
            p = Counted(Bytes, Size, p, 2, p + 2)
            If p > Size Or p < 0 Then Exit For
        Next
        EndOf = p
    ElseIf Left$(Kind, 3) = "vb." And Key = "text" Then
        If Bytes(At) = 255 Then EndOf = Counted(Bytes, Size, At + 1, 2, At + 3) Else EndOf = At + 1 + Bytes(At)
    ElseIf NumberAt(Bytes, Size, At + 4, 4) = &H746C& Then
        n = NumberAt(Bytes, Size, At + 8, 4)
        If n = -1 Then
            EndOf = At + 12
        ElseIf n >= 0 And NumberAt(Bytes, Size, At, 4) = n + 8 Then
            EndOf = Counted(Bytes, Size, At + 8, 4, At + 12)
        End If
    ElseIf Size - At < 12 And Left$(Kind, 3) = "vb." And InStr("|picture|icon|mouseicon|dragicon|maskpicture|downpicture|disabledpicture|toolboxbitmap|palette|", "|" & Key & "|") > 0 Then
        EndOf = At + 12
    End If
End Function

' Start and as many bytes as the number at At, of Count bytes, says; past the end when that number is cut; -1: it is none.
Private Function Counted(ByRef Bytes() As Byte, ByVal Size As Long, ByVal At As Long, ByVal Count As Long, ByVal Start As Long) As Long
    Dim n As Long
    n = NumberAt(Bytes, Size, At, Count)
    If n = -1 Then
        Counted = Size + 1
    ElseIf n < 0 Or n > &H7FFFFFF0 - Start Then
        Counted = -1
    Else
        Counted = Start + n
    End If
End Function

' -1: it is not all there; -2: it is too big.
Private Function NumberAt(ByRef Bytes() As Byte, ByVal Size As Long, ByVal At As Long, ByVal Count As Long) As Long
    Dim k As Long
    If At + Count > Size Then NumberAt = -1: Exit Function
    If Count = 4 Then If Bytes(At + 3) > 127 Then NumberAt = -2: Exit Function
    For k = Count - 1 To 0 Step -1
        NumberAt = NumberAt * 256 + Bytes(At + k)
    Next
End Function

' What is at At up to the end of the file is the beginning of a piece that was longer.
Private Function IsStump(ByRef Bytes() As Byte, ByVal Size As Long, ByVal At As Long, ByVal WasHead As String, ByVal WasName As String, ByRef Was() As Byte, ByVal WasSize As Long) As Boolean
    Dim old As FormBin, k As Long, s As String
    If WasSize = 0 Then Exit Function
    s = Space$(Size - At)
    For k = At To Size - 1
        Mid$(s, k - At + 1, 1) = ChrW$(Bytes(k))
    Next
    Set old = New FormBin
    old.Give WasName, Was, WasSize
    k = Len(old.Load(WasHead, ""))
    IsStump = old.HasBeginning(s)
End Function

' One of the pieces begins with Bytes, and is longer.
Public Function HasBeginning(ByVal Bytes As String) As Boolean
    Dim k As Long
    For k = 0 To mCount - 1
        If Len(mBytes(k)) > Len(Bytes) Then If Left$(mBytes(k), Len(Bytes)) = Bytes Then HasBeginning = True: Exit Function
    Next
End Function

' The name as the head writes it (Linux tells the letters apart).
Private Function Exact(ByVal Head As String, ByVal Name As String) As String
    Dim p As Long
    p = InStr(1, Head, """" & Name & """:", vbTextCompare)
    Exact = Name
    If p > 0 Then Exact = Mid$(Head, p + 1, Len(Name))
    If PathSeparator() = "/" Then Exact = Replace(Exact, "\", "/")
End Function

Private Function Find(ByVal File As String, ByVal Place As Long) As Long
    Dim k As Long
    Find = -1
    For k = 0 To mCount - 1
        If mPlace(k) = Place Then If mFile(k) = File Then Find = k: Exit Function
    Next
End Function

Private Sub Add1(ByVal File As String, ByVal Place As Long, ByVal Bytes As String)
    If mCount > UBound(mFile) Then ReDim Preserve mFile(0 To mCount * 2): ReDim Preserve mPlace(0 To mCount * 2): ReDim Preserve mBytes(0 To mCount * 2)
    mFile(mCount) = LCase$(File): mPlace(mCount) = Place: mBytes(mCount) = Bytes
    mCount = mCount + 1
End Sub

' The bytes that Value names, a letter for each; "" when they are not there.
Public Function Piece(ByVal Value As String) As String
    Dim f As String, at As Long, k As Long
    If Not IsRef(Value, f, at) Then Exit Function
    k = Find(f, at)
    If k >= 0 Then Piece = mBytes(k)
End Function

' Keeps Bytes and returns the value that names them.
Public Function Keep(ByVal Bytes As String, ByVal File As String) As String
    Dim k As Long
    For k = 0 To mCount - 1
        If mFile(k) = LCase$(File) And mBytes(k) = Bytes Then Keep = RefOf(File, mPlace(k)): Exit Function
    Next
    Add1 File, mEnd, Bytes
    Keep = RefOf(File, mEnd)
    mEnd = mEnd + Len(Bytes)
End Function

Private Function RefOf(ByVal File As String, ByVal Place As Long) As String
    Dim s As String
    s = Hex$(Place)
    If Len(s) < 4 Then s = String$(4 - Len(s), "0") & s
    RefOf = """" & File & """:" & s
End Function

' The head as it goes into a file whose pieces are in the file NewName, and those pieces.
Public Function Compact(ByVal Head As String, ByVal NewName As String, ByRef Bytes() As Byte, ByRef Size As Long) As String
    Dim lines() As String, k As Long, p As Long, f As String, at As Long, v As String, i As Long, place() As Long, all As TextBuilder, r As String, s As String, front As String
    lines = Split(Head, vbLf)
    ReDim place(0 To mCount)
    For i = 0 To mCount: place(i) = -1: Next
    Set all = New TextBuilder
    Size = 0
    For k = 0 To UBound(lines)
        If InStr(lines(k), """:") > 0 Then
            p = InStr(lines(k), "=")
            If p > 0 Then
                r = IIf(Right$(lines(k), 1) = vbCr, vbCr, "")
                v = Trim$(Mid$(lines(k), p + 1, Len(lines(k)) - p - Len(r)))
                If IsRef(v, f, at) Then
                    i = Find(f, at)
                    ' (a piece whose file was not there keeps its name)
                    If i >= 0 Then If mBytes(i) = "" Then i = -1
                    If i >= 0 Then
                        If place(i) < 0 Then place(i) = Size: Size = Size + Len(mBytes(i)): all.Append mBytes(i)
                        front = Left$(lines(k), InStr(p, lines(k), """") - 1)
                        lines(k) = front & RefOf(NewName, place(i)) & r
                    End If
                End If
            End If
        End If
    Next
    Compact = Join(lines, vbLf)
    ReDim Bytes(0 To Size)
    s = all.ToText()
    For k = 1 To Size
        Bytes(k - 1) = AscW(Mid$(s, k, 1))
    Next
End Function

' ---------------------------------------------------------------- the kinds of pieces

Private Function Le(ByVal Number As Long, ByVal Count As Long) As String
    Dim k As Long
    For k = 1 To Count
        Le = Le & ChrW$(Number And 255)
        Number = (Number \ 256) And &HFFFFFF
    Next
End Function

Private Function Num(ByVal Bytes As String, ByVal At As Long, ByVal Count As Long) As Long
    Dim k As Long, d As Double
    If At + Count - 1 > Len(Bytes) Then Exit Function
    For k = Count - 1 To 0 Step -1
        d = d * 256 + AscW(Mid$(Bytes, At + k, 1))
    Next
    If d < 2147483648# Then Num = d
End Function

Private Function AnsiOf(ByVal Text As String) As String
    Dim b() As Byte, enc As Long, n As Long, k As Long
    enc = ENC_ANSI
    n = EncodeText(Text, enc, b)
    AnsiOf = Space$(n)
    For k = 1 To n
        Mid$(AnsiOf, k, 1) = ChrW$(b(k - 1))
    Next
End Function

Private Function TextOf(ByVal Bytes As String) As String
    Dim b() As Byte, enc As Long, k As Long
    If Bytes = "" Then Exit Function
    ReDim b(0 To Len(Bytes) - 1)
    For k = 1 To Len(Bytes): b(k - 1) = AscW(Mid$(Bytes, k, 1)): Next
    TextOf = DecodeText(b, Len(Bytes), enc)
End Function

' A text of a property such as Text: its length in a byte, from 255 on a byte 255 and two bytes.
Public Function PackText(ByVal Text As String) As String
    Dim s As String
    s = AnsiOf(Text)
    If Len(s) < 255 Then PackText = ChrW$(Len(s)) & s Else PackText = ChrW$(255) & Le(Len(s), 2) & s
End Function

' One that VB6 marks with $: its length in four bytes.
Public Function PackLong(ByVal Text As String) As String
    Dim s As String
    s = AnsiOf(Text)
    PackLong = Le(Len(s), 4) & s
End Function

Public Function TextIn(ByVal Value As String) As String
    Dim s As String, n As Long, p As Long
    s = Piece(Value)
    If s = "" Then Exit Function
    If Left$(Value, 1) = "$" Then
        n = Num(s, 1, 4): p = 5
    ElseIf AscW(s) = 255 Then
        n = Num(s, 2, 2): p = 4
    Else
        n = AscW(s): p = 2
    End If
    s = Mid$(s, p, n)
    If Left$(Value, 1) = "$" Then If InStr(s, vbNullChar) > 0 Then s = Left$(s, InStr(s, vbNullChar) - 1)
    TextIn = TextOf(s)
End Function

' The lines of a list, with vbLf between them: how many, the length of the longest, each with its length (two bytes each).
Public Function PackList(ByVal Lines As String) As String
    Dim w() As String, k As Long, most As Long, s As String
    If Lines = "" Then PackList = Le(0, 2): Exit Function
    w = Split(Lines, vbLf)
    For k = 0 To UBound(w)
        w(k) = AnsiOf(w(k))
        If Len(w(k)) > most Then most = Len(w(k))
        s = s & Le(Len(w(k)), 2) & w(k)
    Next
    PackList = Le(UBound(w) + 1, 2) & Le(most, 2) & s
End Function

Public Function ListIn(ByVal Value As String) As String
    Dim s As String, n As Long, k As Long, p As Long
    s = Piece(Value)
    n = Num(s, 1, 2)
    p = 5
    For k = 1 To n
        ListIn = ListIn & IIf(k > 1, vbLf, "") & TextOf(Mid$(s, p + 2, Num(s, p, 2)))
        p = p + 2 + Num(s, p, 2)
    Next
End Function

' The names of a UserControl's property pages, with | between them: how many (four bytes), each with its length (two bytes) and a zero at its end.
Public Function PackPages(ByVal Names As String) As String
    Dim w() As String, k As Long, s As String
    w = Split(Names, "|")
    PackPages = Le(UBound(w) + 1, 4)
    For k = 0 To UBound(w)
        s = AnsiOf(w(k)) & vbNullChar
        PackPages = PackPages & Le(Len(s), 2) & s
    Next
End Function

Public Function PagesIn(ByVal Value As String) As String
    Dim s As String, n As Long, k As Long, p As Long, size As Long
    s = Piece(Value)
    n = Num(s, 1, 4)
    p = 5
    For k = 1 To n
        size = Num(s, p, 2)
        If size < 1 Then Exit For
        PagesIn = PagesIn & IIf(PagesIn = "", "", "|") & TextOf(Replace(Mid$(s, p + 2, size), vbNullChar, ""))
        p = p + 2 + size
    Next
End Function

' A picture: the bytes of its file; "" for none.
Public Function PackPicture(ByVal File As String) As String
    PackPicture = Le(Len(File) + 8, 4) & "lt" & vbNullChar & vbNullChar & Le(Len(File), 4) & File
End Function

' Any other bytes: their number in four bytes.
Public Function PackBytes(ByVal Bytes As String) As String
    PackBytes = Le(Len(Bytes), 4) & Bytes
End Function

Public Function PictureIn(ByVal Value As String) As String
    Dim s As String, p As Long
    s = Piece(Value)
    p = InStr(s, "lt" & vbNullChar & vbNullChar)
    If p = 0 Or p > 32 Then Exit Function
    PictureIn = Mid$(s, p + 8, Num(s, p + 4, 4))
End Function
