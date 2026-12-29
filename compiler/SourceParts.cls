VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SourceParts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The text of a module file, split into its parts: every procedure and every declaration, with the comment right above it. For the
' project's copies of procedures of the library (LibraryCopies.bas), so it needs no more of the language than where a part starts and ends.
Option Explicit

Public HeadEnd As Long             ' the first line after the file's head (VERSION, BEGIN ... END, the attributes)
Private mLines() As String
Private mCount As Long
Private mKind() As String          ' "sub" (Sub, Function), "get", "let", "set", "declare", "const", "type", "enum", "var", "event", "other" (Option ...)
Private mName() As String
Private mNames() As String         ' "|a|b|": all names a declaration gives, small letters; of an Enum its members too
Private mFirst() As Long           ' its lines, from 0: the comment above it, the part itself, and the last
Private mStart() As Long
Private mLast() As Long
Private mHeadLast() As Long         ' and of a procedure the last line of its heading
Private mWords() As String         ' what it says, without comments, layout and attributes
Private mCopied() As String        ' its UBE_CopyOf
Private mHeading() As String       ' of a procedure: the words of its first line

Private Sub Class_Initialize()
    ReDim mLines(0 To 0)
    Room 15
End Sub

Private Sub Room(ByVal N As Long)
    ReDim Preserve mKind(0 To N): ReDim Preserve mName(0 To N): ReDim Preserve mNames(0 To N): ReDim Preserve mFirst(0 To N)
    ReDim Preserve mStart(0 To N): ReDim Preserve mLast(0 To N): ReDim Preserve mWords(0 To N): ReDim Preserve mCopied(0 To N): ReDim Preserve mHeading(0 To N)
    ReDim Preserve mHeadLast(0 To N)
End Sub

Public Sub Read(ByVal Text As String)
    Dim i As Long, last As Long, w As String, k As Long, depth As Long, comment As Long
    mCount = 0
    mLines = Split(Replace(Replace(Text, vbCrLf, vbLf), vbCr, vbLf), vbLf)
    If UBound(mLines) < 0 Then ReDim mLines(0 To 0)
    ' the head of the file
    Do While i <= UBound(mLines)
        w = Words(mLines(i))
        If depth > 0 Then
            If w = "end" Then depth = depth - 1 Else If w = "begin" Then depth = depth + 1
        ElseIf w = "begin" Then
            depth = 1
        ElseIf Left$(w, 8) <> "version " And Left$(w, 10) <> "attribute " Then
            Exit Do
        End If
        i = i + 1
    Loop
    HeadEnd = i
    comment = -1
    Do While i <= UBound(mLines)
        w = Joined(i, last)
        If w = "" Then
            ' a comment stays with what follows it at once
            If Trim$(Replace(mLines(i), vbTab, " ")) = "" Then comment = -1 Else If comment < 0 Then comment = i
        ElseIf Left$(w, 1) = "#" Then
            comment = -1
        ElseIf Left$(w, 10) = "attribute " Then
            If mCount > 0 Then mLast(mCount - 1) = last: TakeAttribute mCount - 1, w, mLines(i)
            comment = -1
        Else
            If comment < 0 Then comment = i
            AddPart w, comment, i, last
            comment = -1
        End If
        i = last + 1
    Loop
End Sub

' The words of the statement that starts at line I; Last: its last line (after _).
Private Function Joined(ByVal I As Long, ByRef Last As Long) As String
    Dim t As String, s As String
    Last = I
    Do
        t = mLines(Last)
        s = RTrim$(Replace(t, vbTab, " "))
        If Right$(s, 2) <> " _" Or Last >= UBound(mLines) Then Exit Do
        If Words(Left$(s, Len(s) - 2)) = "" Then Exit Do
        Joined = Joined & " " & Left$(s, Len(s) - 2)
        Last = Last + 1
    Loop
    Joined = Words(Joined & " " & t)
End Function

' A part starts at line Start with the words W, which end at line Last.
Private Sub AddPart(ByVal W As String, ByVal Comment As Long, ByVal Start As Long, ByRef Last As Long)
    Dim k As Long, rest As String, word As String, ends As String, p As Long, line As String, e As Long
    If mCount > UBound(mKind) Then Room mCount * 2 + 1
    k = mCount
    mCount = mCount + 1
    mFirst(k) = Comment: mStart(k) = Start: mHeadLast(k) = Last
    mCopied(k) = "": mHeading(k) = "": mNames(k) = "|"
    rest = W
    Do
        word = FirstWord(rest)
        If InStr(" public private friend global dim static ", " " & word & " ") = 0 Then Exit Do
        ' (Static Sub, but not a variable of that name)
        rest = AfterWord(rest)
    Loop
    mKind(k) = "other"
    Select Case word
    Case "sub", "function"
        mKind(k) = "sub": ends = "end " & word: rest = AfterWord(rest)
    Case "property"
        rest = AfterWord(rest)
        mKind(k) = FirstWord(rest): ends = "end property": rest = AfterWord(rest)
    Case "declare"
        mKind(k) = "declare": rest = AfterWord(rest)
        Do While InStr(" unicode ptrsafe sub function ", " " & FirstWord(rest) & " ") > 0
            rest = AfterWord(rest)
        Loop
    Case "const": mKind(k) = "const": rest = AfterWord(rest)
    Case "type", "enum": mKind(k) = word: ends = "end " & word: rest = AfterWord(rest)
    Case "event": mKind(k) = "event": rest = AfterWord(rest)
    Case "withevents": mKind(k) = "var": rest = AfterWord(rest)
    Case Else: If rest <> W Then mKind(k) = "var"
    End Select
    If mKind(k) = "other" Then
        mName(k) = W
    ElseIf mKind(k) = "const" Or mKind(k) = "var" Then
        TakeNames k, rest
        mName(k) = Mid$(mNames(k), 2, InStr(2, mNames(k), "|") - 2)
    Else
        mName(k) = FirstWord(rest)
        mNames(k) = "|" & mName(k) & "|"
    End If
    mWords(k) = W
    If ends <> "" Then
        If ends <> "end type" And ends <> "end enum" Then mHeading(k) = W
        p = Last + 1
        Do While p <= UBound(mLines)
            line = Joined(p, e)
            Last = e
            If Left$(line, 10) = "attribute " Then
                TakeAttribute k, line, mLines(p)
            ElseIf line <> "" Then
                mWords(k) = mWords(k) & vbLf & line
                If line = ends Or Left$(line, Len(ends) + 1) = ends & ":" Then Exit Do
                If ends = "end enum" Then mNames(k) = mNames(k) & FirstWord(line) & "|"
            End If
            p = e + 1
        Loop
    End If
    mLast(k) = Last
End Sub

' The names of a, b(1 to 3) As Long, c = 5.
Private Sub TakeNames(ByVal K As Long, ByVal Text As String)
    Dim i As Long, depth As Long, ch As String, quoted As Boolean, start As Boolean
    start = True
    For i = 1 To Len(Text)
        ch = Mid$(Text, i, 1)
        If quoted Then
            If ch = """" Then quoted = False
        ElseIf ch = """" Then
            quoted = True
        ElseIf ch = "(" Then
            depth = depth + 1
        ElseIf ch = ")" Then
            depth = depth - 1
        ElseIf ch = "," And depth = 0 Then
            start = True
        ElseIf start And ch <> " " Then
            If FirstWord(Mid$(Text, i)) = "withevents" Then i = i + 10 Else mNames(K) = mNames(K) & FirstWord(Mid$(Text, i)) & "|": start = False
        End If
    Next
End Sub

Private Sub TakeAttribute(ByVal K As Long, ByVal W As String, ByVal Line As String)
    If InStr(W, ".ube_copyof=") = 0 Then Exit Sub
    W = Mid$(Line, InStr(Line, """") + 1)
    If InStr(W, """") > 0 Then mCopied(K) = LCase$(Left$(W, InStr(W, """") - 1))
End Sub

' The name or word that Text (words) starts with, without a type character; [a name] in brackets as a whole.
Private Function FirstWord(ByVal Text As String) As String
    Dim i As Long
    If Left$(Text, 1) = "[" And InStr(Text, "]") > 0 Then FirstWord = Mid$(Text, 2, InStr(Text, "]") - 2): Exit Function
    For i = 1 To Len(Text)
        If Not InName(Mid$(Text, i, 1)) Then Exit For
    Next
    FirstWord = Left$(Text, i - 1)
End Function

Private Function AfterWord(ByVal Text As String) As String
    Dim i As Long
    For i = 1 To Len(Text)
        If Not InName(Mid$(Text, i, 1)) Then Exit For
    Next
    AfterWord = LTrim$(Mid$(Text, i))
End Function

Private Function InName(ByVal Ch As String) As Boolean
    InName = (Ch Like "[A-Za-z0-9_]") Or AscW(Ch) > 127 Or AscW(Ch) < 0
End Function

' A line without its comment and its layout, in small letters but for what is in quotes: spaces stay only between two names or words.
Private Function Words(ByVal Line As String) As String
    Dim i As Long, ch As String, quoted As Boolean, n As Long, gap As Boolean, out As String, before As String
    out = Space$(Len(Line))
    For i = 1 To Len(Line)
        ch = Mid$(Line, i, 1)
        If quoted Then
            If ch = """" Then quoted = False
        ElseIf ch = "'" Then
            Exit For
        ElseIf ch = " " Or ch = vbTab Then
            gap = True
            ch = ""
        Else
            If ch = """" Then quoted = True Else ch = LCase$(ch)
            If gap And n > 0 Then If InName(before) And InName(ch) Then n = n + 1
            gap = False
            If (ch = "r" Or ch = "e") And n >= 0 Then
                If LCase$(Mid$(Line, i, 4)) = "rem " Or LCase$(Trim$(Mid$(Line, i))) = "rem" Then If n = 0 Or before = ":" Then Exit For
            End If
        End If
        If ch <> "" Then
            n = n + 1
            Mid$(out, n, 1) = ch
            before = ch
        End If
    Next
    Words = Left$(out, n)
End Function

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Get Kind(ByVal I As Long) As String
    Kind = mKind(I)
End Property

Public Property Get Name(ByVal I As Long) As String
    Name = mName(I)
End Property

Public Property Get Names(ByVal I As Long) As String
    Names = mNames(I)
End Property

Public Property Get FirstLine(ByVal I As Long) As Long
    FirstLine = mFirst(I)
End Property

Public Property Get StartLine(ByVal I As Long) As Long
    StartLine = mStart(I)
End Property

Public Property Get LastLine(ByVal I As Long) As Long
    LastLine = mLast(I)
End Property

Public Property Get HeadingEnd(ByVal I As Long) As Long
    HeadingEnd = mHeadLast(I)
End Property

Public Property Get Says(ByVal I As Long) As String
    Says = mWords(I)
End Property

Public Property Get Heading(ByVal I As Long) As String
    Heading = mHeading(I)
End Property

Public Property Get CopyOf(ByVal I As Long) As String
    CopyOf = mCopied(I)
End Property

Public Property Get LineCount() As Long
    LineCount = UBound(mLines) + 1
End Property

Public Property Get Line(ByVal I As Long) As String
    Line = mLines(I)
End Property

Public Function IsProc(ByVal I As Long) As Boolean
    IsProc = (mHeading(I) <> "")
End Function

' The part of kind Kind that gives Name (small letters), or -1.
Public Function Find(ByVal Name As String, ByVal Kind As String) As Long
    Dim i As Long
    For i = 0 To mCount - 1
        If mKind(i) = Kind Then If InStr(mNames(i), "|" & Name & "|") > 0 Then Find = i: Exit Function
    Next
    Find = -1
End Function

' The part of any kind but Option and its like that gives Name, or -1.
Public Function FindAny(ByVal Name As String) As Long
    Dim i As Long
    For i = 0 To mCount - 1
        If mKind(i) <> "other" Then If InStr(mNames(i), "|" & Name & "|") > 0 Then FindAny = i: Exit Function
    Next
    FindAny = -1
End Function

' 16 hexadecimal digits that stand for what part I says.
Public Function Fingerprint(ByVal I As Long) As String
    Dim a As Double, b As Double, k As Long, c As Long
    a = 17: b = 29
    For k = 1 To Len(mWords(I))
        c = AscW(Mid$(mWords(I), k, 1)) And &HFFFF&
        a = a * 257 + c: a = a - Int(a / 2147483647#) * 2147483647#
        b = b * 263 + c: b = b - Int(b / 2147483629#) * 2147483629#
    Next
    Fingerprint = LCase$(Right$("0000000" & Hex$(CLng(a)), 8) & Right$("0000000" & Hex$(CLng(b)), 8))
End Function

' "|a|b|": the parameters of procedure I and what its Dim lines give.
Private Function Locals(ByVal I As Long) As String
    Dim lines() As String, k As Long, w As String, keep As String
    Locals = "|"
    If mHeading(I) = "" Then Exit Function
    lines = Split(mWords(I), vbLf)
    keep = mNames(I)
    mNames(I) = "|"
    w = Mid$(lines(0), InStr(lines(0) & "(", "(") + 1)
    w = Replace(Replace(Replace(Replace("," & w, ",optional ", ","), ",byval ", ","), ",byref ", ","), ",paramarray ", ",")
    TakeNames I, Mid$(w, 2)
    For k = 1 To UBound(lines)
        If Left$(lines(k), 4) = "dim " Then TakeNames I, Mid$(lines(k), 5)
    Next
    Locals = mNames(I)
    mNames(I) = keep
End Function

' "|a|b|": every name that part I says, but those after a dot (of Me and of the module Own they count).
Public Function Mentions(ByVal I As Long, ByVal Own As String) As String
    Dim t As String, k As Long, w As String, before As String, owner As String, ch As String, last As String, own2 As String
    t = mWords(I)
    Mentions = "|"
    own2 = Locals(I)
    k = 1
    Do While k <= Len(t)
        ch = Mid$(t, k, 1)
        If ch = """" Then
            k = InStr(k + 1, t, """")
            If k = 0 Then Exit Do
            before = ch: k = k + 1
        ElseIf InName(ch) Then
            w = FirstWord(Mid$(t, k, 300))
            k = k + Len(w)
            If last = "as" And (w = "string" Or w = "date") Then
                ' (the types, not the functions)
            ElseIf before <> "." And InStr(own2, "|" & w & "|") > 0 Then
            ElseIf before <> "." Or owner = "me" Or owner = Own Then
                If InStr(Mentions, "|" & w & "|") = 0 Then Mentions = Mentions & w & "|"
            End If
            If before = "." Then owner = "" Else owner = w
            last = w
            before = "a"
        Else
            If ch <> "." Then owner = ""
            If ch <> " " Then last = ""
            before = ch
            k = k + 1
        End If
    Loop
End Function
