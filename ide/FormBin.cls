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
' together anew, in the order of the head, as VB6 does (ide/DESIGN.md "The designer"). A piece that is lost (its file is missing, or was cut) has no bytes; what is
' saved does not name it any more (WithoutLost).
Option Explicit

Private mFile() As String           ' per piece: the name in the head, in small letters
Private mPlace() As Long            ' the place there
Private mBytes() As String          ' and its bytes, a letter for each
Private mLost() As Boolean          ' it was not there, or only its beginning was
Private mCount As Long
Private mOnly As String
Private mWatched() As String        ' the files that lacked something, and what they were when the IDE looked at them last
Private mWatch() As DiskFile
Private mWatchNo() As Long          ' OwnWrites then
Private mWatchCount As Long
Public LostSays As String           ' Load: what is lost, a line for each: the property with what has it
Public LostIn As String             ' and in which file
Public Replaced As String           ' "|name": the IDE has written that file anew since Load, so what was lost is not in it
Public Unread As String             ' IsBack: a file that cannot be read now
Private mGiven As String             ' Give: a file that is not read from the disk
Private mGift() As Byte
Private mGiftSize As Long
Private mEnd As Long                ' where the next new piece gets its place

Private Type PieceRow               ' a line of the head that names a piece
    Value As String
    Place As Long
    IsLong As Boolean               ' with $ before it
    Kind As String
    Key As String
    Says As String                  ' the property with what has it
End Type

Private Const KEPT As String = "~"  ' before the file's name: see Compact
Private Const GONE As String = "-"

Private Sub Class_Initialize()
    ReDim mFile(0 To 15): ReDim mPlace(0 To 15): ReDim mBytes(0 To 15): ReDim mLost(0 To 15)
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

' Compact has made Head, and its pieces are in the file File. What was lost then stays lost, whatever is in Folder by now.
Public Function LoadFrom(ByVal Head As String, ByVal Folder As String, ByVal File As String) As String
    mOnly = File
    LoadFrom = Load(Head, Folder)
    mOnly = ""
End Function

' The next Load has the file Name in Bytes, whatever the disk has. Size 0: there is none.
Public Sub Give(ByVal Name As String, ByRef Bytes() As Byte, ByVal Size As Long)
    mGiven = LCase$(Name): mGift = Bytes: mGiftSize = Size
End Sub

' Reads the pieces that Head names from the files in Folder. "" or the file that is missing.
Public Function Load(ByVal Head As String, ByVal Folder As String) As String
    Dim lines() As String, k As Long, p As Long, f As String, at As Long, i As Long, name As String, own As String, b() As Byte, size As Long, last As Long, j As Long, rows() As PieceRow, n As Long, ends() As Long, hasKept As Boolean, missing As Boolean
    lines = Split(Head, vbLf)
    For k = 0 To UBound(lines)
        If InStr(lines(k), """:") > 0 Then
            p = InStr(lines(k), "=")
            If p > 0 Then
                If IsRef(Trim$(Replace(Mid$(lines(k), p + 1), vbCr, "")), f, at) Then
                    If Find(f, at) < 0 Then Add1 f, at, ""
                    If mOnly <> "" And Left$(f, 1) = KEPT Then hasKept = True
                End If
            End If
        End If
    Next
    For i = 0 To mCount - 1
        name = mFile(i)
        For j = 0 To i
            If mFile(j) = name Then Exit For
        Next
        If j = i Then
            own = JoinPath(Folder, Exact(Head, name))
            If Not FileExists(own) Then If FileExists(JoinPath(Folder, name)) Then own = JoinPath(Folder, name)
            f = own
            If mOnly <> "" And (Left$(name, 1) = KEPT Or Not hasKept) Then f = mOnly
            size = 0: ReDim b(0 To 0)
            If mOnly = "" And name = mGiven Then
                If mGiftSize > 0 Then b = mGift: size = mGiftSize
            ElseIf FileExists(f) And (mOnly = "" Or f = mOnly) Then
                size = ReadBytesFile(f, b)
            End If
            missing = (size = 0 And Not FileExists(own))
            If missing And Left$(name, 1) <> KEPT Then Load = own
            If size > mEnd Then mEnd = size
            ReadRows Head, name, rows, n
            ReDim ends(0 To n)
            For k = 0 To n - 1
                ends(k) = EndOf(rows(k).Kind, rows(k).Key, rows(k).IsLong, b, size, rows(k).Place)
                If ends(k) > size Then
                    mLost(Find(name, rows(k).Place)) = True
                    If LostIn = "" Then LostIn = own
                    LostSays = LostSays & rows(k).Says & IIf(own = LostIn, "", " (" & FilePart(own) & ")") & vbLf
                    Watch own, b, IIf(mOnly = "" And Not missing, size, -1)
                End If
                ' (a new piece never gets the name of a lost one)
                If rows(k).Place >= mEnd And rows(k).Place < &H7FFFFFF0 Then mEnd = rows(k).Place + 1
            Next
            ' a piece goes on to where the next one begins, and never ends before its own length
            For k = 0 To n - 1
                j = Find(name, rows(k).Place)
                If Not mLost(j) And mBytes(j) = "" Then
                    last = size
                    For p = 0 To n - 1
                        If rows(p).Place > rows(k).Place And rows(p).Place < last Then last = rows(p).Place
                    Next
                    If ends(k) > last Then last = ends(k)
                    mBytes(j) = BytesAt(b, rows(k).Place, last - rows(k).Place)
                End If
            Next
        End If
    Next
End Function

' (Size -1: it was not there, or what is there is not what the form was read from, so one that is there is another one)
Private Sub Watch(ByVal Path As String, ByRef Bytes() As Byte, ByVal Size As Long)
    Dim k As Long
    For k = 0 To mWatchCount - 1
        If mWatched(k) = Path Then Exit Sub
    Next
    ReDim Preserve mWatched(0 To mWatchCount): ReDim Preserve mWatch(0 To mWatchCount): ReDim Preserve mWatchNo(0 To mWatchCount)
    mWatched(mWatchCount) = Path: mWatchNo(mWatchCount) = OwnWrites
    Set mWatch(mWatchCount) = New DiskFile
    If Size < 0 Then mWatch(mWatchCount).Print1 = "-" Else mWatch(mWatchCount).Has Bytes, Size
    mWatchCount = mWatchCount + 1
End Sub

' A file with parts that Head names and that are lost is there again, or is another one than it was: its path. Not Beside, the file beside the form (ModuleDoc knows that
' one), and not when this IDE has written it. Fully: see DiskFile.
Public Function IsBack(ByVal Head As String, ByVal Beside As String, ByVal Fully As Boolean) As String
    Dim k As Long, own As String
    Unread = ""
    For k = 0 To mWatchCount - 1
        If FileKey(mWatched(k)) <> FileKey(Beside) And LacksFrom(Head, FilePart(mWatched(k))) Then
            own = OwnPrint(mWatched(k), mWatchNo(k))
            If own <> "" Then mWatch(k).Print1 = own: mWatchNo(k) = OwnWrites
            If Not FileExists(mWatched(k)) Then
                mWatch(k).Print1 = "-"
            ElseIf mWatch(k).IsOther(mWatched(k), Fully) Then
                IsBack = mWatched(k)
            ElseIf mWatch(k).IsUnread Then
                Unread = mWatched(k)
            End If
        End If
    Next
End Function

' The user has been asked about them: what they are now is known.
Public Sub SeeThem()
    Dim k As Long
    For k = 0 To mWatchCount - 1
        mWatch(k).See mWatched(k): mWatchNo(k) = OwnWrites
    Next
End Sub

' Parts that Head names in the file Name are lost.
Public Function LacksFrom(ByVal Head As String, ByVal Name As String) As Boolean
    Dim rows() As PieceRow, n As Long, k As Long, i As Long
    ReadRows Head, Name, rows, n
    For k = 0 To n - 1
        i = Find(LCase$(Name), rows(k).Place)
        If i >= 0 Then If mLost(i) Then LacksFrom = True
    Next
End Function

' As a text, a letter for each.
Private Function BytesAt(ByRef Bytes() As Byte, ByVal At As Long, ByVal Count As Long) As String
    Dim k As Long
    If Count <= 0 Then Exit Function
    BytesAt = Space$(Count)
    For k = 0 To Count - 1
        Mid$(BytesAt, k + 1, 1) = ChrW$(Bytes(At + k))
    Next
End Function

' A line of Head names a piece that is lost.
Public Function HasLost(ByVal Head As String) As Boolean
    ' (asked for each check and compilation)
    If LostSays <> "" Then HasLost = (WithoutLost(Head) <> Head)
End Function

' Head without the lines that name a lost piece.
Public Function WithoutLost(ByVal Head As String) As String
    Dim lines() As String, k As Long, p As Long, f As String, at As Long, i As Long, n As Long, isOut As Boolean
    lines = Split(Head, vbLf)
    For k = 0 To UBound(lines)
        isOut = False
        If InStr(lines(k), """:") > 0 Then
            p = InStr(lines(k), "=")
            If p > 0 Then If IsRef(Trim$(Replace(Mid$(lines(k), p + 1), vbCr, "")), f, at) Then i = Find(f, at): If i >= 0 Then isOut = mLost(i)
        End If
        If Not isOut Then lines(n) = lines(k): n = n + 1
    Next
    If n > UBound(lines) Then WithoutLost = Head: Exit Function
    ReDim Preserve lines(0 To n - 1)
    WithoutLost = Join(lines, vbLf)
End Function

' The lines of Head that name a piece of the file Name.
Private Sub ReadRows(ByVal Head As String, ByVal Name As String, ByRef Rows() As PieceRow, ByRef Count As Long)
    Dim lines() As String, k As Long, p As Long, f As String, at As Long, v As String, w() As String, item(0 To 63) As String, kind(0 To 63) As String, n As Long, key As String
    Count = 0
    ReDim Rows(0 To 15)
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
                    If Count > UBound(Rows) Then ReDim Preserve Rows(0 To Count * 2)
                    With Rows(Count)
                        .Value = v: .Place = at: .IsLong = (Left$(v, 1) = "$")
                        .Kind = kind(n): .Key = LCase$(key)
                        .Says = key & IIf(item(n) = "", "", " of " & item(n))
                    End With
                    Count = Count + 1
                End If
            End If
        End If
    Next
End Sub

' The values in Head that name a piece of the file Name which is not there with all its bytes, a line each: the value, a tab, the property with what has it.
' Bytes, Size: that file. A piece tells its length, each kind in its own way (PackText to PackPicture); of a kind that is not known, or when even its first bytes
' are cut, the file as it was before tells (WasSize 0: there is none).
Public Function Lacking(ByVal Head As String, ByVal Name As String, ByRef Bytes() As Byte, ByVal Size As Long, ByVal WasHead As String, ByVal WasName As String, ByRef Was() As Byte, ByVal WasSize As Long) As String
    Dim rows() As PieceRow, n As Long, k As Long, e As Long
    ReadRows Head, Name, rows, n
    For k = 0 To n - 1
        e = EndOf(rows(k).Kind, rows(k).Key, rows(k).IsLong, Bytes, Size, rows(k).Place)
        If e < 0 Then If IsStump(Bytes, Size, rows(k).Place, WasHead, WasName, Was, WasSize) Then e = Size + 1
        If e > Size Then Lacking = Lacking & rows(k).Value & vbTab & rows(k).Says & vbLf
    Next
End Function

' Where the piece at At ends, behind its last byte, also when the file is shorter; -1: it cannot be told. Kind: what has the property, in small letters.
Private Function EndOf(ByVal Kind As String, ByVal Key As String, ByVal IsLong As Boolean, ByRef Bytes() As Byte, ByVal Size As Long, ByVal At As Long) As Long
    Dim n As Long, k As Long, p As Long
    If At >= Size Or At < 0 Then EndOf = Size + 1: Exit Function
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
    If mCount > UBound(mFile) Then ReDim Preserve mFile(0 To mCount * 2): ReDim Preserve mPlace(0 To mCount * 2): ReDim Preserve mBytes(0 To mCount * 2): ReDim Preserve mLost(0 To mCount * 2)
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

' The head as it goes into a file whose pieces are in the file NewName, and those pieces. While Head names a lost one (the compiler and a recovery get the form as it
' is, a saved form does not: WithoutLost), that line stays as it is, and the others name KeptName instead: so no piece takes the place of the lost one.
Public Function Compact(ByVal Head As String, ByVal NewName As String, ByRef Bytes() As Byte, ByRef Size As Long) As String
    Dim lines() As String, k As Long, p As Long, f As String, at As Long, v As String, i As Long, place() As Long, all As TextBuilder, r As String, s As String, front As String
    lines = Split(Head, vbLf)
    If HasLost(Head) Then NewName = KeptName(NewName)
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
                    If i >= 0 Then
                        If mBytes(i) = "" Then
                            ' (a lost piece keeps its name; but when its file has been written anew, that name is another piece)
                            If mLost(i) And InStr(Replaced & "|", "|" & f & "|") > 0 Then lines(k) = Left$(lines(k), InStr(p, lines(k), """")) & GONE & Mid$(lines(k), InStr(p, lines(k), """") + 1)
                            i = -1
                        End If
                    End If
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

' What is lost was lost before the last save (Compact): no file can bring it back.
Public Function IsGone() As Boolean
    IsGone = (Left$(Mid$(LostIn, InStrRev(Replace(LostIn, "\", "/"), "/") + 1), 1) = GONE)
End Function

Public Function KeptName(ByVal Name As String) As String
    KeptName = KEPT & Name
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
