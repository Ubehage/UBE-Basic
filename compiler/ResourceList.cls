VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ResourceList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The resources of a program: those of the project's .res file (ResFile32=) and what the compiler makes itself (ResFile.bas).
' They are written as one .res file for lld-link, or as a constant for a Linux program (vb6-lang/24-app-and-globals.md
' "How a UBE executable carries its resources").
Option Explicit

' Of each resource: its key, and its bytes in mBytes. The key is type, name and language, with a zero character between them: the type
' and the name are "0" and the name in upper case, or "1" and a number of four hexadecimal digits; the language is four digits.
' In the order of the keys names come before numbers, as Windows wants it.
Private mKey() As String
Private mStart() As Long
Private mSize() As Long
Private mCount As Long
Private mFromFile As Long         ' so many of them are from the .res file
Private mBytes() As Byte
Private mEnd As Long

Private Sub Class_Initialize()
    ReDim mKey(0 To 15): ReDim mStart(0 To 15): ReDim mSize(0 To 15)
    ReDim mBytes(0 To 1023)
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

' ---------------------------------------------------------------- filling

' Adds a resource whose type and name are numbers.
Public Sub Add(ByVal Kind As Long, ByVal Number As Long, ByVal Language As Long, ByRef Bytes() As Byte, ByVal Size As Long)
    AddKey "1" & Hex4(Kind) & Chr$(0) & "1" & Hex4(Number) & Chr$(0) & Hex4(Language), Bytes, 0, Size
End Sub

' Adds a resource whose type is a name (in capitals).
Public Sub AddNamed(ByVal Kind As String, ByVal Number As Long, ByVal Language As Long, ByRef Bytes() As Byte, ByVal Size As Long)
    AddKey "0" & Kind & Chr$(0) & "1" & Hex4(Number) & Chr$(0) & Hex4(Language), Bytes, 0, Size
End Sub

Private Sub AddKey(ByVal Key As String, ByRef Bytes() As Byte, ByVal Start As Long, ByVal Size As Long)
    Dim k As Long
    If mCount > UBound(mKey) Then
        k = mCount * 2
        ReDim Preserve mKey(0 To k): ReDim Preserve mStart(0 To k): ReDim Preserve mSize(0 To k)
    End If
    If mEnd + Size > UBound(mBytes) Then ReDim Preserve mBytes(0 To (mEnd + Size) * 2)
    For k = 0 To Size - 1
        mBytes(mEnd + k) = Bytes(Start + k)
    Next
    mKey(mCount) = Key
    mStart(mCount) = mEnd
    mSize(mCount) = Size
    mEnd = mEnd + Size
    mCount = mCount + 1
End Sub

' Reads the 32-bit .res file Path. Gives "" or what is wrong with it.
Public Function Load(ByVal Path As String) As String
    Dim b() As Byte, n As Long, at As Long, size As Long, head As Long, p As Long, kind As String, name As String
    If Not FileExists(Path) Then Load = "the resource file " & Path & " was not found": Exit Function
    n = ReadBytesFile(Path, b)
    If n > 0 Then
        If b(0) = 255 Then Load = Path & " is a 16-bit resource file; ResFile32 takes a 32-bit one": Exit Function
    End If
    Load = Path & " is not a valid resource file"
    ' the file starts with an empty resource of 32 bytes
    If n < 32 Then Exit Function
    If LongAt(b, 0) <> 0 Or LongAt(b, 4) <> 32 Or LongAt(b, 8) <> &HFFFF& Or LongAt(b, 12) <> &HFFFF& Then Exit Function
    at = 32
    Do While at < n
        If n - at < 32 Then Exit Function
        size = LongAt(b, at)
        head = LongAt(b, at + 4)
        If size < 0 Or head < 32 Or (head And 3) <> 0 Or head > n - at Then Exit Function
        If size > n - at - head Then Exit Function
        p = at + 8
        kind = KeyAt(b, p, at + head - 16)
        If kind = "" Then Exit Function
        name = KeyAt(b, p, at + head - 16)
        If name = "" Then Exit Function
        ' (joined files have an empty resource in front of each part)
        If size > 0 Or kind <> "10000" Then
            AddKey kind & Chr$(0) & name & Chr$(0) & Hex4(WordAt(b, at + head - 10)), b, at + head, size
        End If
        at = at + head
        If n - at - size < 4 Then Exit Do
        at = at + ((size + 3) And &HFFFFFFFC)
    Loop
    mFromFile = mCount
    Load = ""
End Function

' The type or name at P, as in a key; P goes to what follows. "" when it does not end before Last.
Private Function KeyAt(ByRef B() As Byte, ByRef P As Long, ByVal Last As Long) As String
    Dim u As Long, s As String
    If P + 2 > Last Then Exit Function
    If WordAt(B, P) = 65535 Then
        If P + 4 > Last Then Exit Function
        KeyAt = "1" & Hex4(WordAt(B, P + 2))
        P = P + 4
        Exit Function
    End If
    Do
        If P + 2 > Last Then Exit Function
        u = WordAt(B, P)
        P = P + 2
        If u = 0 Then Exit Do
        s = s & ChrW$(u)
    Loop
    KeyAt = "0" & UCase$(s)
End Function

Private Function WordAt(ByRef B() As Byte, ByVal At As Long) As Long
    WordAt = B(At) + B(At + 1) * 256&
End Function

' (a number of 2^31 or more is -1)
Private Function LongAt(ByRef B() As Byte, ByVal At As Long) As Long
    If B(At + 3) > 127 Then LongAt = -1 Else LongAt = WordAt(B, At) + B(At + 2) * 65536 + B(At + 3) * 16777216
End Function

Private Function Hex4(ByVal Value As Long) As String
    Hex4 = Right$("000" & Hex$(Value), 4)
End Function

' Whether one of the resources is an icon.
Public Property Get HasIcon() As Boolean
    Dim k As Long
    For k = 0 To mCount - 1
        If Left$(mKey(k), 5) = "1000E" Then HasIcon = True
    Next
End Property

' It has a manifest (type 24); Styled: one that asks for Windows' controls of today.
Public Function HasManifest(ByRef Styled As Boolean) As Boolean
    Dim k As Long, i As Long, s As String
    For k = 0 To mCount - 1
        If Left$(mKey(k), 5) = "10018" Then
            HasManifest = True
            s = Space$(mSize(k))
            For i = 0 To mSize(k) - 1
                Mid$(s, i + 1, 1) = Chr$(mBytes(mStart(k) + i))
            Next
            Styled = Styled Or StyledText(s)
        End If
    Next
End Function

' A manifest with the text Text asks for Windows' controls of today.
Public Function StyledText(ByVal Text As String) As Boolean
    ' (the file may have two bytes for each letter)
    StyledText = InStr(1, Replace(Text, Chr$(0), ""), "Microsoft.Windows.Common-Controls", vbTextCompare) > 0
End Function

' ---------------------------------------------------------------- order

' Puts the resources in the order of their keys. Gives "" or a message about two that are the same.
Public Function Sort() As String
    Dim gap As Long, i As Long, k As Long, key As String, start As Long, size As Long, made As Boolean, own() As String
    ReDim own(0 To mCount)
    For i = mFromFile To mCount - 1
        own(i - mFromFile) = mKey(i)
    Next
    gap = mCount \ 2
    Do While gap > 0
        For i = gap To mCount - 1
            key = mKey(i): start = mStart(i): size = mSize(i)
            k = i
            Do While k >= gap
                If StrComp(mKey(k - gap), key, vbBinaryCompare) <= 0 Then Exit Do
                mKey(k) = mKey(k - gap): mStart(k) = mStart(k - gap): mSize(k) = mSize(k - gap)
                k = k - gap
            Loop
            mKey(k) = key: mStart(k) = start: mSize(k) = size
        Next
        gap = gap \ 2
    Loop
    For i = 1 To mCount - 1
        If mKey(i) = mKey(i - 1) Then
            made = False
            For k = 0 To mCount - mFromFile - 1
                If own(k) = mKey(i) Then made = True
            Next
            Sort = Clash(mKey(i), made)
            Exit Function
        End If
    Next
End Function

' Made: one of the two is the compiler's own.
Private Function Clash(ByVal Key As String, ByVal Made As Boolean) As String
    Dim p() As String
    p = Split(Key, Chr$(0))
    If Not Made Then
        Clash = "the resource file has two resources of type " & Shown(p(0)) & ", name " & Shown(p(1)) & " and language " & NumberOf("1" & p(2))
    ElseIf p(0) = "10010" Then
        Clash = "the resource file has version information, and the lines about the version in the project make it too"
    ElseIf p(0) = "1000E" Then
        Clash = "the resource file has an icon with number " & Shown(p(1)) & ", which is the number of the program's own icon (IconForm)"
    Else
        Clash = "the resource file has an icon image with number " & Shown(p(1)) & ", which an image of the program's own icon (IconForm) has"
    End If
End Function

Private Function Shown(ByVal Part As String) As String
    If Left$(Part, 1) = "0" Then Shown = """" & Mid$(Part, 2) & """" Else Shown = CStr(NumberOf(Part))
End Function

Private Function NumberOf(ByVal Part As String) As Long
    NumberOf = Val("&H" & Mid$(Part, 2) & "&")
End Function

' ---------------------------------------------------------------- a .res file

Public Sub WriteRes(ByVal Path As String)
    Dim b() As Byte, n As Long, i As Long, k As Long, p() As String, head As Long
    n = 32
    For i = 0 To mCount - 1
        n = n + 40 + Len(mKey(i)) * 2 + mSize(i)          ' (more than it needs)
    Next
    ReDim b(0 To n)
    PutLong b, 4, 32
    PutLong b, 8, &HFFFF&
    PutLong b, 12, &HFFFF&
    n = 32
    For i = 0 To mCount - 1
        p = Split(mKey(i), Chr$(0))
        head = n
        n = n + 8
        PutKey b, n, p(0)
        PutKey b, n, p(1)
        n = ((n + 3) And &HFFFFFFFC) + 4
        PutWord b, n, &H30
        PutWord b, n + 2, NumberOf("1" & p(2))
        n = n + 12
        PutLong b, head, mSize(i)
        PutLong b, head + 4, n - head
        For k = 0 To mSize(i) - 1
            b(n + k) = mBytes(mStart(i) + k)
        Next
        n = (n + mSize(i) + 3) And &HFFFFFFFC
    Next
    WriteBytesFile Path, b, n
End Sub

Private Sub PutKey(ByRef B() As Byte, ByRef At As Long, ByVal Part As String)
    Dim k As Long
    If Left$(Part, 1) = "1" Then
        PutWord B, At, &HFFFF&
        PutWord B, At + 2, NumberOf(Part)
        At = At + 4
    Else
        For k = 2 To Len(Part)
            PutWord B, At, AscW(Mid$(Part, k, 1)) And &HFFFF&
            At = At + 2
        Next
        At = At + 2
    End If
End Sub

Private Sub PutWord(ByRef B() As Byte, ByVal At As Long, ByVal Value As Long)
    B(At) = Value And 255
    B(At + 1) = (Value \ 256) And 255
End Sub

Private Sub PutLong(ByRef B() As Byte, ByVal At As Long, ByVal Value As Long)
    PutWord B, At, Value And &HFFFF&
    PutWord B, At + 2, (Value \ 65536) And &HFFFF&
End Sub

' ---------------------------------------------------------------- a constant of a Linux program

' The module of LLVM with the tree of the resources, @ube.resources. It is the tree of a Windows program: a folder of types, in each
' type one of names, in each name one of languages; then their places and sizes, the names, and the bytes. Places count from its start.
Public Function TreeText() As String
    Dim b() As Byte, t As TextBuilder, n As Long, k As Long, i As Long
    MakeTree b, n
    Set t = New TextBuilder
    t.AppendLine "target triple = ""x86_64-pc-linux-gnu"""
    t.Append "@ube.resources = constant [" & n & " x i8] c"""
    For i = 0 To n - 1
        k = b(i)
        If k >= 32 And k < 127 And k <> 34 And k <> 92 Then t.Append Chr$(k) Else t.Append "\" & Right$("0" & Hex$(k), 2)
    Next
    t.AppendLine """, section "".ube.rsrc"", align 8"
    TreeText = t.ToText()
End Function

Private Sub MakeTree(ByRef B() As Byte, ByRef Size As Long)
    Dim p() As String, i As Long, k As Long, n As Long, kinds As Long, names As Long, texts As Long
    Dim kindDir As Long, nameDir As Long, kindAt As Long, nameAt As Long, langAt As Long, nextDir As Long, lastKind As String, lastName As String
    Dim dataAt As Long, entryAt As Long, textAt As Long
    ' how many folders there are, and how long the names
    lastKind = "": lastName = ""
    For i = 0 To mCount - 1
        p = Split(mKey(i), Chr$(0))
        If p(0) <> lastKind Then
            kinds = kinds + 1
            If Left$(p(0), 1) = "0" Then texts = texts + Len(p(0)) * 2
        End If
        If p(0) <> lastKind Or p(1) <> lastName Then
            names = names + 1
            If Left$(p(1), 1) = "0" Then texts = texts + Len(p(1)) * 2
        End If
        lastKind = p(0): lastName = p(1)
        n = n + mSize(i) + 7
    Next
    entryAt = 16 * (1 + kinds + names) + 8 * (kinds + names + mCount)
    textAt = entryAt + 16 * mCount
    dataAt = (textAt + texts + 7) And &HFFFFFFF8
    ReDim B(0 To dataAt + n)
    nextDir = 16 + kinds * 8
    kindAt = 16
    lastKind = "": lastName = ""
    For i = 0 To mCount - 1
        p = Split(mKey(i), Chr$(0))
        If p(0) <> lastKind Then
            ' a folder with the names of this type
            kindDir = nextDir
            AddEntry B, 0, kindAt, p(0), textAt
            PutLong B, kindAt + 4, kindDir
            B(kindAt + 7) = 128
            kindAt = kindAt + 8
            nameAt = kindDir + 16
            n = 0
            For k = i To mCount - 1
                If Left$(mKey(k), Len(p(0)) + 1) <> p(0) & Chr$(0) Then Exit For
                If k = i Then
                    n = 1
                ElseIf Left$(mKey(k), Len(mKey(k)) - 5) <> Left$(mKey(k - 1), Len(mKey(k - 1)) - 5) Then
                    n = n + 1
                End If
            Next
            nextDir = kindDir + 16 + n * 8
        End If
        If p(0) <> lastKind Or p(1) <> lastName Then
            ' a folder with the languages of this name
            nameDir = nextDir
            AddEntry B, kindDir, nameAt, p(1), textAt
            PutLong B, nameAt + 4, nameDir
            B(nameAt + 7) = 128
            nameAt = nameAt + 8
            langAt = nameDir + 16
            For k = i To mCount - 1
                If Left$(mKey(k), Len(mKey(k)) - 4) <> Left$(mKey(i), Len(mKey(i)) - 4) Then Exit For
            Next
            nextDir = langAt + (k - i) * 8
        End If
        lastKind = p(0): lastName = p(1)
        AddEntry B, nameDir, langAt, "1" & p(2), textAt
        PutLong B, langAt + 4, entryAt
        langAt = langAt + 8
        PutLong B, entryAt, dataAt
        PutLong B, entryAt + 4, mSize(i)
        entryAt = entryAt + 16
        For k = 0 To mSize(i) - 1
            B(dataAt + k) = mBytes(mStart(i) + k)
        Next
        dataAt = (dataAt + mSize(i) + 7) And &HFFFFFFF8
    Next
    Size = dataAt
End Sub

' Writes the name or number of an entry at At and counts it in its folder; a name goes to TextAt.
Private Sub AddEntry(ByRef B() As Byte, ByVal Folder As Long, ByVal At As Long, ByVal Part As String, ByRef TextAt As Long)
    Dim k As Long
    If Left$(Part, 1) = "1" Then
        PutWord B, At, NumberOf(Part)
        PutWord B, Folder + 14, B(Folder + 14) + B(Folder + 15) * 256& + 1
        Exit Sub
    End If
    PutLong B, At, TextAt
    B(At + 3) = 128
    PutWord B, Folder + 12, B(Folder + 12) + B(Folder + 13) * 256& + 1
    PutWord B, TextAt, Len(Part) - 1
    TextAt = TextAt + 2
    For k = 2 To Len(Part)
        PutWord B, TextAt, AscW(Mid$(Part, k, 1)) And &HFFFF&
        TextAt = TextAt + 2
    Next
End Sub
