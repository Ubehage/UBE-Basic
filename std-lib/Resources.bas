Attribute VB_Name = "Resources"
' The resources in the program itself (vb6-lang/24-app-and-globals.md "Resources"): found in the tree of types, names and languages that a
' Windows program has in its .rsrc section, and that the compiler puts into a Linux program in the same form. Nothing is changed or kept
' here, so any number of threads can read at once.
Option Explicit

' A type or a name of a resource as a program gives it.
Public Type ResourceKey
    Number As Long                ' 0 to 65535; -1 when it is a name, -2 for what no resource can have
    Name As String                ' in upper case
    Given As String               ' as the message of error 326 shows it
End Type

Public Const RES_STRINGS As Long = 6

' A number, "#" and a number in a text, or a name.
Public Sub ReadKey(Value As Variant, Key As ResourceKey)
    Dim i As LongLong, n As Long, minus As Boolean
    If VarType(Value) = vbString Then
        Key.Given = Value
        Key.Name = UCase$(Key.Given)
        Key.Number = -1
        If Key.Name = "" Then Key.Number = -2
        If Left$(Key.Name, 1) <> "#" Then Exit Sub
        ' as Windows reads it: spaces, a sign, and digits as far as they go
        i = 2
        Do While Mid$(Key.Name, i, 1) = " ": i = i + 1: Loop
        If Mid$(Key.Name, i, 1) = "+" Or Mid$(Key.Name, i, 1) = "-" Then minus = (Mid$(Key.Name, i, 1) = "-"): i = i + 1
        Do While Mid$(Key.Name, i, 1) Like "[0-9]" And n < 65536
            n = n * 10 + AscW(Mid$(Key.Name, i, 1)) - 48
            i = i + 1
        Loop
        If minus Or n = 0 Or n > 65535 Then n = -2
        Key.Number = n
    Else
        If IsNull(Value) Or IsObject(Value) Then RaiseNumber 13
        n = Value
        If n < -32768 Or n > 65535 Then RaiseNumber 5
        Key.Number = n And 65535
        Key.Given = CStr(Key.Number)
    End If
End Sub

Public Sub NumberKey(ByVal Number As Long, Key As ResourceKey)
    Key.Number = Number
End Sub

Public Sub NotFound(Key As ResourceKey)
    Err.Raise 326, , "Resource with identifier '" & Key.Given & "' not found"
End Sub

' Where the bytes of a resource are, and how many, or 0.
Public Function ResourceAt(Kind As ResourceKey, Id As ResourceKey, ByRef Size As LongLong) As LongLong
    Dim tree As LongLong, base As LongLong, e As LongLong
    tree = SysResources(base)
    If tree = 0 Then Exit Function
    e = EntryOf(tree, tree, Kind)
    If e = 0 Then Exit Function
    e = EntryOf(tree, e, Id)
    If e = 0 Then Exit Function
    e = LanguageOf(tree, e)
    If e = 0 Then Exit Function
    Size = MemLong(e + 4) And &HFFFFFFFF^
    ResourceAt = base + (MemLong(e) And &HFFFFFFFF^)
End Function

' What the entry with this key in a folder of the tree leads to, or 0. The names come first in a folder,
' in upper case (the compiler sees to that), then the numbers.
Private Function EntryOf(ByVal Tree As LongLong, ByVal Folder As LongLong, Key As ResourceKey) As LongLong
    Dim e As LongLong, last As LongLong, names As Long, p As LongLong
    If Key.Number = -2 Then Exit Function
    e = Folder + 16
    names = MemInteger(Folder + 12) And 65535
    If Key.Number = -1 Then
        last = e + names * 8
        Do While e < last
            p = Tree + (MemLong(e) And &H7FFFFFFF)
            If (MemInteger(p) And 65535) = Len(Key.Name) Then
                If TextAt(p + 2, Len(Key.Name)) = Key.Name Then Exit Do
            End If
            e = e + 8
        Loop
    Else
        e = e + names * 8
        last = e + (MemInteger(Folder + 14) And 65535) * 8
        Do While e < last
            If MemLong(e) = Key.Number Then Exit Do
            e = e + 8
        Loop
    End If
    If e < last Then EntryOf = Tree + (MemLong(e + 4) And &H7FFFFFFF)
End Function

' Of the languages in a folder that of the user, else the same language of another country, none, English, or the first.
Private Function LanguageOf(ByVal Tree As LongLong, ByVal Folder As LongLong) As LongLong
    Dim e As LongLong, i As Long, want As Long, have As Long, rank As Long, best As Long
    want = SysUiLanguage()
    best = 6
    e = Folder + 16 + (MemInteger(Folder + 12) And 65535) * 8
    For i = 1 To MemInteger(Folder + 14) And 65535
        have = MemLong(e)
        If have = want Then
            rank = 1
        ElseIf have <> 0 And (have And 1023) = (want And 1023) Then
            rank = 2
        ElseIf have = 0 Then
            rank = 3
        ElseIf have = 1033 Then
            rank = 4
        Else
            rank = 5
        End If
        If rank < best Then best = rank: LanguageOf = Tree + (MemLong(e + 4) And &H7FFFFFFF)
        e = e + 8
    Next
End Function

' Count characters at P.
Private Function TextAt(ByVal P As LongLong, ByVal Count As Long) As String
    If Count = 0 Then Exit Function
    TextAt = StrRepeatUnit(Count, 32)
    MemCopy StrPtr(TextAt), P, Count * 2^
End Function

' String Id of the string tables: each has 16 of them, a length and the characters. One without characters is not there.
Public Function StringOf(ByVal Id As Long) As String
    Dim kind As ResourceKey, block As ResourceKey, p As LongLong, last As LongLong, size As LongLong, i As Long
    NumberKey RES_STRINGS, kind
    NumberKey Id \ 16 + 1, block
    p = ResourceAt(kind, block, size)
    If p <> 0 Then
        last = p + size
        For i = 1 To Id And 15
            If p + 2 <= last Then p = p + 2 + (MemInteger(p) And 65535) * 2
        Next
        If p + 2 <= last Then
            i = MemInteger(p) And 65535
            If i > 0 And p + 2 + i * 2^ <= last Then StringOf = TextAt(p + 2, i): Exit Function
        End If
    End If
    block.Given = CStr(Id)
    NotFound block
End Function

' The bitmap file for a bitmap resource, which has all of the file but its first 14 bytes.
Public Sub BitmapFile(ByVal P As LongLong, ByVal Size As LongLong, File() As Byte)
    Dim f As LongLong, off As LongLong, bits As Long, colors As LongLong
    If Size < 16 Then FormError 481
    off = MemLong(P) And &HFFFFFFFF^
    If off = 12 Then
        bits = MemInteger(P + 10)
        If bits >= 1 And bits <= 8 Then off = off + 3 * 2 ^ bits
    ElseIf off >= 40 And off <= Size Then
        bits = MemInteger(P + 14)
        colors = MemLong(P + 32) And &HFFFFFFFF^
        If bits >= 1 And bits <= 8 And (colors = 0 Or colors > 256) Then colors = 2 ^ bits
        If off = 40 And MemLong(P + 16) = 3 Then off = off + 12
        off = off + colors * 4
    Else
        FormError 481
    End If
    If off >= Size Then FormError 481
    ReDim File(0 To Size + 13)
    f = VarPtr(File(0))
    MemInteger(f) = &H4D42
    MemLong(f + 2) = Size + 14
    MemLong(f + 10) = off + 14
    MemCopy f + 14, P, Size
End Sub

' The icon or cursor file for a group of images (Size bytes at P): each image is a resource of its own.
Public Sub IconFile(ByVal P As LongLong, ByVal Size As LongLong, ByVal Cursor As Boolean, File() As Byte)
    Dim count As Long, i As Long, k As Long, kind As ResourceKey, image As ResourceKey, at() As LongLong, n() As LongLong, total As LongLong
    Dim f As LongLong, e As LongLong, d As LongLong, hot As Long, found As Long
    If Size < 6 Then FormError 481
    count = MemInteger(P + 4) And 65535
    If count = 0 Or 6 + count * 14^ > Size Then FormError 481
    If Cursor Then hot = 4
    NumberKey IIf(Cursor, 1, 3), kind
    ReDim at(1 To count): ReDim n(1 To count)
    For i = 1 To count
        NumberKey MemInteger(P + 6 + (i - 1) * 14 + 12) And 65535, image
        at(i) = ResourceAt(kind, image, n(i))
        If n(i) <= hot Then at(i) = 0
        If at(i) <> 0 Then found = found + 1: total = total + n(i) - hot
    Next
    If found = 0 Then FormError 481
    ReDim File(0 To 5 + found * 16^ + total)
    f = VarPtr(File(0))
    MemInteger(f + 2) = IIf(Cursor, 2, 1)
    MemInteger(f + 4) = found
    d = 6 + found * 16^
    f = f + 6
    For i = 1 To count
        If at(i) <> 0 Then
            e = P + 6 + (i - 1) * 14
            If Cursor Then
                MemByte(f) = MemInteger(e) And 255                     ' its height counts the mask too
                MemByte(f + 1) = (MemInteger(e + 2) \ 2) And 255
                MemLong(f + 4) = MemLong(at(i))                        ' the place that points
            Else
                MemLongLong(f) = MemLongLong(e)
            End If
            MemLong(f + 8) = n(i) - hot
            MemLong(f + 12) = d
            MemCopy VarPtr(File(0)) + d, at(i) + hot, n(i) - hot
            d = d + n(i) - hot
            f = f + 16
        End If
    Next
End Sub
