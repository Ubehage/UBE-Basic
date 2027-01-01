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
' together anew, in the order of the head, as VB6 does. A piece that is lost (its file is gone or was cut) keeps its place, also in what is
' saved, for the day when its file comes back (ide/DESIGN.md "The designer").
Option Explicit

Private mFile() As String           ' per piece: the name in the head, in small letters
Private mPlace() As Long            ' the place there
Private mBytes() As String          ' and its bytes, a letter for each
Private mLost() As Boolean          ' it is not there, or only its beginning is
Private mTwice() As Boolean         ' two lines named it when it was read
Private mKind() As String           ' of one that was read: what has it, and the property, in small letters
Private mKey() As String
Private mCount As Long
Public LostIn As String             ' Load: a file that is there but does not have all pieces, and which (as Lacking says it)
Public LostRows As String
Private mGiven As String             ' Give: a file that is not read from the disk
Private mGift() As Byte
Private mGiftSize As Long
Private mIsGone As Boolean
Private mEnd As Long                ' where the next new piece gets its place
Private mFloor As Long              ' where the first one got it

Private Type PieceRow               ' a line of the head that names a piece
    Value As String
    Place As Long
    IsLong As Boolean               ' with $ before it
    Kind As String
    Key As String
    Says As String                  ' the property with what has it
    Lost As Boolean
    Ends As Long                    ' behind its last byte; -1: it cannot be told
End Type

Private Type PieceTable             ' what Compact writes behind the pieces when one is lost, as text: <UBE pieces 0+5A;5A-3>: place, + whole or - lost, bytes
    Count As Long
    Place() As Long
    Size() As Long
    Lost() As Boolean
    Body As Long                    ' the size of the file without it
End Type

Private Const TABLE_START As String = "<UBE pieces "
Private Const LOST_ROOM As Long = 16    ' so many bytes at least belong to a lost piece: enough to see that it is none
Private Const LOST_STEP As Long = 65536 ' new pieces beside lost ones begin at such a place: mostly behind the end of the right file, which then does not have them

Private Sub Class_Initialize()
    ReDim mFile(0 To 15): ReDim mPlace(0 To 15): ReDim mBytes(0 To 15): ReDim mLost(0 To 15): ReDim mTwice(0 To 15): ReDim mKind(0 To 15): ReDim mKey(0 To 15)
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

' The next Load has the file Name in Bytes, whatever the disk has. IsGone: there was none.
Public Sub Give(ByVal Name As String, ByRef Bytes() As Byte, ByVal Size As Long, ByVal IsGone As Boolean)
    mGiven = LCase$(Name): mGiftSize = Size: mIsGone = IsGone
    If Size > 0 Then mGift = Bytes Else ReDim mGift(0 To 0)
End Sub

' Reads the pieces that Head names from the files in Folder. "" or the file that is missing.
Public Function Load(ByVal Head As String, ByVal Folder As String) As String
    Dim lines() As String, k As Long, p As Long, f As String, at As Long, i As Long, name As String, b() As Byte, size As Long, j As Long, rows() As PieceRow, n As Long, t As PieceTable, isThere As Boolean, isLess As Boolean, last As Long
    lines = Split(Head, vbLf)
    For k = 0 To UBound(lines)
        If InStr(lines(k), """:") > 0 Then
            p = InStr(lines(k), "=")
            If p > 0 Then
                If IsRef(Trim$(Replace(Mid$(lines(k), p + 1), vbCr, "")), f, at) Then
                    i = Find(f, at)
                    If i < 0 Then Add1 f, at, "", True Else mTwice(i) = True
                End If
            End If
        End If
    Next
    name = vbNullChar
    For i = 0 To mCount - 1
        If mFile(i) <> name Then
            name = mFile(i)
            isThere = True: isLess = False: last = 0
            If name = mGiven Then
                b = mGift: size = mGiftSize
                isThere = Not mIsGone
                If Not isThere Then If Load = "" Then Load = JoinPath(Folder, Exact(Head, name))
            Else
                f = JoinPath(Folder, name)
                If Not FileExists(f) Then f = JoinPath(Folder, Exact(Head, name))
                isThere = FileExists(f)
                If isThere Then size = ReadBytesFile(f, b) Else ReDim b(0 To 0): size = 0: If Load = "" Then Load = f
            End If
            ReadRows Head, name, rows, n
            ReadTable b, size, t
            Judge rows, n, b, t, "", "", b, 0
            For k = 0 To n - 1
                j = Find(name, rows(k).Place)
                If mKey(j) = "" Or (mLost(j) And Not rows(k).Lost) Then mKind(j) = rows(k).Kind: mKey(j) = IIf(rows(k).IsLong, "$", "") & rows(k).Key
                If Not rows(k).Lost Then mLost(j) = False
            Next
            If isThere And LostIn = "" Then LostRows = RowsLost(rows, n): If LostRows <> "" Then LostIn = IIf(name = mGiven, name, f)
            For j = 0 To mCount - 1
                If mFile(j) = name Then
                    mBytes(j) = BytesAt(b, mPlace(j), LengthAt(t, mPlace(j), NextPlace(name, mPlace(j), t.Body)))
                    If mPlace(j) + LOST_ROOM > last Then last = mPlace(j) + LOST_ROOM
                    If mLost(j) And t.Count = 0 Then isLess = True
                End If
            Next
            If t.Body > last Then last = t.Body
            If isLess Then last = ((last + LOST_STEP - 1) \ LOST_STEP) * LOST_STEP
            If last > mEnd Then mEnd = last
            ' (the place of a lost one lies within another piece: nothing there is its own)
            For k = 0 To n - 1
                If rows(k).Lost And rows(k).Ends = 0 Then j = Find(name, rows(k).Place): If mLost(j) Then mBytes(j) = ""
            Next
        End If
    Next
    mFloor = mEnd
End Function

' Where the next piece of this file begins, or Last. (A piece goes on to there, unless a table says it better.)
Private Function NextPlace(ByVal Name As String, ByVal Place As Long, ByVal Last As Long) As Long
    Dim j As Long
    NextPlace = Last
    For j = 0 To mCount - 1
        If mPlace(j) > Place And mPlace(j) < NextPlace Then If mFile(j) = Name Then NextPlace = mPlace(j)
    Next
End Function

Private Function LengthAt(ByRef Table As PieceTable, ByVal Place As Long, ByVal NextOne As Long) As Long
    Dim k As Long
    If Table.Count = 0 Then LengthAt = NextOne - Place: Exit Function
    k = EntryOf(Table, Place)
    If k >= 0 Then LengthAt = Table.Size(k)
End Function

Private Function EntryOf(ByRef Table As PieceTable, ByVal Place As Long) As Long
    Dim k As Long
    EntryOf = -1
    For k = 0 To Table.Count - 1
        If Table.Place(k) = Place Then EntryOf = k: Exit Function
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

' The table at the end of a file of this IDE (Compact); Count 0: there is none.
Private Sub ReadTable(ByRef Bytes() As Byte, ByVal Size As Long, ByRef Table As PieceTable)
    Dim p As Long, w() As String, k As Long, q As Long, n As Long
    Table.Count = 0: Table.Body = Size
    If Size < Len(TABLE_START) + 2 Then Exit Sub
    If Bytes(Size - 1) <> 62 Then Exit Sub
    p = Size - 2
    Do While p > 0
        If InStr("0123456789ABCDEF+-;", ChrW$(Bytes(p))) = 0 Then Exit Do
        p = p - 1
    Loop
    p = p + 1 - Len(TABLE_START)
    If p < 0 Then Exit Sub
    If BytesAt(Bytes, p, Len(TABLE_START)) <> TABLE_START Then Exit Sub
    w = Split(BytesAt(Bytes, p + Len(TABLE_START), Size - 1 - p - Len(TABLE_START)), ";")
    n = UBound(w) + 1
    If n = 0 Then Exit Sub
    ReDim Table.Place(0 To n): ReDim Table.Size(0 To n): ReDim Table.Lost(0 To n)
    For k = 0 To n - 1
        q = InStr(w(k), "+"): If q = 0 Then q = InStr(w(k), "-"): Table.Lost(k) = True
        If q < 2 Or q > 9 Or Len(w(k)) - q > 8 Or q = Len(w(k)) Then Exit Sub
        Table.Place(k) = Val("&H" & Left$(w(k), q - 1) & "&"): Table.Size(k) = Val("&H" & Mid$(w(k), q + 1) & "&")
        If Table.Place(k) < 0 Or Table.Size(k) < 0 Or Table.Place(k) > p - Table.Size(k) Then Exit Sub
    Next
    Table.Count = n: Table.Body = p
End Sub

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

' Which of them the file has with all their bytes. Was...: see Lacking.
Private Sub Judge(ByRef Rows() As PieceRow, ByVal Count As Long, ByRef Bytes() As Byte, ByRef Table As PieceTable, ByVal WasHead As String, ByVal WasName As String, ByRef Was() As Byte, ByVal WasSize As Long)
    Dim k As Long, i As Long, e As Long
    For k = 0 To Count - 1
        With Rows(k)
            If Table.Count > 0 Then
                i = EntryOf(Table, .Place)
                .Lost = True
                If i >= 0 Then .Lost = Table.Lost(i)
                .Ends = -1
            Else
                e = EndOf(.Kind, .Key, .IsLong, Bytes, Table.Body, .Place)
                If .Place + 4 <= Table.Body Then
                    ' (no piece begins like that, but the room that Compact keeps for a lost one)
                    If Bytes(.Place) = 255 And Bytes(.Place + 1) = 255 And Bytes(.Place + 2) = 255 And Bytes(.Place + 3) = 255 Then e = Table.Body + 1
                End If
                If e < 0 Then If IsStump(Bytes, Table.Body, .Place, WasHead, WasName, Was, WasSize) Then e = Table.Body + 1
                .Ends = e
                .Lost = (e > Table.Body)
            End If
        End With
    Next
    ' (pieces do not lie in each other: what a place within another one names was in another file)
    For k = 0 To Count - 1
        If Not Rows(k).Lost And Rows(k).Ends > 0 Then
            For i = 0 To Count - 1
                If Rows(i).Place > Rows(k).Place And Rows(i).Place < Rows(k).Ends Then Rows(i).Lost = True: Rows(i).Ends = 0
            Next
        End If
    Next
End Sub

Private Function RowsLost(ByRef Rows() As PieceRow, ByVal Count As Long) As String
    Dim k As Long
    For k = 0 To Count - 1
        If Rows(k).Lost Then RowsLost = RowsLost & Rows(k).Value & vbTab & Rows(k).Says & vbLf
    Next
End Function

' The values in Head that name a piece of the file Name which is not there with all its bytes, a line each: the value, a tab, the property with what has it.
' Bytes, Size: that file. A piece tells its length, each kind in its own way (PackText to PackPicture); of a kind that is not known, or when even its first bytes
' are cut, the file as it was before tells (WasSize 0: there is none).
Public Function Lacking(ByVal Head As String, ByVal Name As String, ByRef Bytes() As Byte, ByVal Size As Long, ByVal WasHead As String, ByVal WasName As String, ByRef Was() As Byte, ByVal WasSize As Long) As String
    Dim rows() As PieceRow, n As Long, t As PieceTable
    ReadRows Head, Name, rows, n
    If n = 0 Then Exit Function
    ReadTable Bytes, Size, t
    Judge rows, n, Bytes, t, WasHead, WasName, Was, WasSize
    Lacking = RowsLost(rows, n)
End Function

' The file Name is on the disk again, with these bytes. It has pieces that were lost, and none of those that are here is another one there: the lost ones are taken,
' and all the rest stays. False: it is not that file, nothing was taken.
Public Function Fill(ByVal Name As String, ByRef Bytes() As Byte, ByVal Size As Long) As Boolean
    Dim i As Long, high As Long, t As PieceTable, e As Long, nextOne As Long, got() As String, k As Long
    Name = LCase$(Name): high = -1
    For i = 0 To mCount - 1
        If mLost(i) And mFile(i) = Name And mPlace(i) > high Then high = mPlace(i)
    Next
    If high < 0 Then Exit Function
    ReadTable Bytes, Size, t
    ReDim got(0 To mCount)
    ' (one behind the last lost one came later, and the file cannot have it)
    For i = 0 To mCount - 1
        If mFile(i) = Name And mPlace(i) <= high Then
            nextOne = t.Body
            For k = 0 To mCount - 1
                If mPlace(k) > mPlace(i) And mPlace(k) <= high And mPlace(k) < nextOne Then If mFile(k) = Name Then nextOne = mPlace(k)
            Next
            If mPlace(i) + Len(mBytes(i)) > t.Body Then Exit Function
            If BytesAt(Bytes, mPlace(i), Len(mBytes(i))) <> mBytes(i) Then Exit Function
            If mLost(i) Then
                If t.Count > 0 Then
                    k = EntryOf(t, mPlace(i))
                    If k >= 0 Then If Not t.Lost(k) Then got(i) = BytesAt(Bytes, mPlace(i), t.Size(k))
                Else
                    e = EndOf(mKind(i), Replace(mKey(i), "$", ""), Left$(mKey(i), 1) = "$", Bytes, t.Body, mPlace(i))
                    If e <= t.Body Then
                        If e > nextOne Then Exit Function
                        If e < 0 Then e = nextOne
                        got(i) = BytesAt(Bytes, mPlace(i), e - mPlace(i))
                        If Left$(got(i), 4) = String$(4, ChrW$(255)) Then got(i) = ""
                    End If
                End If
            End If
        End If
    Next
    For i = 0 To mCount - 1
        If got(i) <> "" Then mBytes(i) = got(i): mLost(i) = False: Fill = True
    Next
End Function

' Value names a piece that is not there with all its bytes.
Public Function Lacks(ByVal Value As String) As Boolean
    Dim f As String, at As Long, k As Long
    If Not IsRef(Value, f, at) Then Exit Function
    k = Find(f, at)
    If k < 0 Then Lacks = True Else Lacks = mLost(k)
End Function

Public Function HasLost() As Boolean
    Dim k As Long
    For k = 0 To mCount - 1
        If mLost(k) Then HasLost = True: Exit Function
    Next
End Function

' A line of Head names the piece that Value names.
Public Function IsNamed(ByVal Head As String, ByVal Value As String) As Boolean
    Dim lines() As String, k As Long, f As String, at As Long, g As String, place As Long
    If Not IsRef(Value, f, at) Then Exit Function
    lines = Split(Replace(Head, vbCr, ""), vbLf)
    For k = 0 To UBound(lines)
        If InStr(lines(k), """:") > 0 Then If IsRef(Trim$(Mid$(lines(k), InStr(lines(k), "=") + 1)), g, place) Then If place = at And g = f Then IsNamed = True: Exit Function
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
    old.Give WasName, Was, WasSize, False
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

Private Sub Add1(ByVal File As String, ByVal Place As Long, ByVal Bytes As String, ByVal Lost As Boolean)
    If mCount > UBound(mFile) Then
        ReDim Preserve mFile(0 To mCount * 2): ReDim Preserve mPlace(0 To mCount * 2): ReDim Preserve mBytes(0 To mCount * 2)
        ReDim Preserve mLost(0 To mCount * 2): ReDim Preserve mTwice(0 To mCount * 2): ReDim Preserve mKind(0 To mCount * 2): ReDim Preserve mKey(0 To mCount * 2)
    End If
    mFile(mCount) = LCase$(File): mPlace(mCount) = Place: mBytes(mCount) = Bytes: mLost(mCount) = Lost
    mCount = mCount + 1
End Sub

' The bytes that Value names, a letter for each; "" when they are not there.
Public Function Piece(ByVal Value As String) As String
    Dim f As String, at As Long, k As Long
    If Not IsRef(Value, f, at) Then Exit Function
    k = Find(f, at)
    If k >= 0 Then Piece = mBytes(k)
End Function

' Keeps Bytes and returns the value that names them. (While a piece is lost, those that were read belong to their lines alone: these must keep their names.)
Public Function Keep(ByVal Bytes As String, ByVal File As String) As String
    Dim k As Long, isApart As Boolean
    isApart = HasLost()
    For k = 0 To mCount - 1
        If mBytes(k) = Bytes And mFile(k) = LCase$(File) And Not mLost(k) Then If Not isApart Or mKey(k) = "" Then Keep = RefOf(File, mPlace(k)): Exit Function
    Next
    Add1 File, mEnd, Bytes, False
    Keep = RefOf(File, mEnd)
    mEnd = mEnd + Len(Bytes)
End Function

Private Function RefOf(ByVal File As String, ByVal Place As Long) As String
    Dim s As String
    s = Hex$(Place)
    If Len(s) < 4 Then s = String$(4 - Len(s), "0") & s
    RefOf = """" & File & """:" & s
End Function

' The head as it goes into a file whose pieces are in the file NewName, and those pieces. Each line gets a piece of its own, in the order of the head, unless two
' named one when it was read.
' When a piece of that file is lost, its name stays as it is, and all that was read keeps its place: the right file, put back later, gives all of it again. New pieces
' begin at mFloor. The room between them is filled with 255, and a table behind the pieces tells which are there.
Public Function Compact(ByVal Head As String, ByVal NewName As String, ByRef Bytes() As Byte, ByRef Size As Long) As String
    Dim lines() As String, k As Long, p As Long, f As String, at As Long, v As String, i As Long, place() As Long, r As String, own As String, high As Long, all As TextBuilder, isBehind As Boolean
    Dim of1() As Long, chunk() As Long, start() As Long, n As Long, j As Long
    lines = Split(Head, vbLf)
    own = LCase$(NewName): high = -1: Size = 0
    ReDim of1(0 To UBound(lines) + 1)
    For k = 0 To UBound(lines)
        of1(k) = -1
        p = InStr(lines(k), "=")
        If p > 0 And InStr(lines(k), """:") > 0 Then
            If IsRef(Trim$(Replace(Mid$(lines(k), p + 1), vbCr, "")), f, at) Then
                i = Find(f, at)
                If i < 0 Then Add1 f, at, "", True: i = mCount - 1
                of1(k) = i
                If mLost(i) And f = own Then
                    high = at
                    If at + LOST_ROOM > Size Then Size = at + LOST_ROOM
                End If
            End If
        End If
    Next
    ReDim place(0 To mCount)
    For i = 0 To mCount: place(i) = -1: Next
    ReDim chunk(0 To UBound(lines) + 1): ReDim start(0 To UBound(lines) + 1)
    ' what keeps its place
    If high >= 0 Then
        If mFloor > Size Then Size = mFloor
        For k = 0 To UBound(lines)
            i = of1(k)
            If i >= 0 Then
                If place(i) < 0 And mFile(i) = own And (mLost(i) Or mKey(i) <> "") Then
                    place(i) = mPlace(i): chunk(n) = i: start(n) = place(i): n = n + 1
                    If place(i) + Len(mBytes(i)) > Size Then Size = place(i) + Len(mBytes(i))
                    If Not mTwice(i) Then of1(k) = -1
                End If
            End If
        Next
    End If
    ' the rest behind it
    For k = 0 To UBound(lines)
        i = of1(k)
        If i >= 0 Then
            If Not mLost(i) Then
                If place(i) < 0 Or Not mTwice(i) Then place(i) = Size: chunk(n) = i: start(n) = Size: n = n + 1: Size = Size + Len(mBytes(i)): isBehind = True
                p = InStr(lines(k), "=")
                r = IIf(Right$(lines(k), 1) = vbCr, vbCr, "")
                lines(k) = Left$(lines(k), InStr(p, lines(k), """") - 1) & RefOf(NewName, place(i)) & r
            End If
        End If
    Next
    Compact = Join(lines, vbLf)
    If Not isBehind Then
        ' (the room of a lost one at the end is not needed)
        Size = 0
        For j = 0 To n - 1
            If mBytes(chunk(j)) <> "" And start(j) + Len(mBytes(chunk(j))) > Size Then Size = start(j) + Len(mBytes(chunk(j)))
        Next
    End If
    ReDim Bytes(0 To Size)
    If high >= 0 Then For k = 0 To Size - 1: Bytes(k) = 255: Next
    isBehind = False
    Set all = New TextBuilder
    For j = 0 To n - 1
        i = chunk(j)
        For k = 1 To Len(mBytes(i))
            Bytes(start(j) + k - 1) = AscW(Mid$(mBytes(i), k, 1))
        Next
        If mLost(i) And start(j) + Len(mBytes(i)) < Size Then isBehind = True
        all.Append IIf(j > 0, ";", "") & Hex$(start(j)) & IIf(mLost(i), "-", "+") & Hex$(Len(mBytes(i)))
    Next
    If Not isBehind Then Exit Function
    v = TABLE_START & all.ToText() & ">"
    ReDim Preserve Bytes(0 To Size + Len(v))
    For k = 1 To Len(v): Bytes(Size + k - 1) = Asc(Mid$(v, k, 1)): Next
    Size = Size + Len(v)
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
