VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TextBuffer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The text of a file in lines, with unlimited undo (ide/DESIGN.md "Texts"). Lines count from 0, columns from 0 (before the first letter).
Option Explicit

' Lines First to First + Removed - 1 became Added lines.
Public Event Changed(ByVal First As Long, ByVal Removed As Long, ByVal Added As Long)
Public Event MarksChanged()

Public Head As String              ' what comes before the first line that is seen, with its line ends
Public HeadLines As Long
Public Encoding As Long            ' ENC_ (IdeFiles)
' The lines "Attribute Name.VB_... = " are no lines here, as in VB6's editor: they hang on the line before them. Before Take.
Public HidesNotes As Boolean
Public KeepsCopyMarks As Boolean   ' the text may have Attribute Name.UBE_CopyOf (compiler/LibraryCopies.bas); such a line that comes into another text is dropped

Private mPool() As String          ' the lines, in no order
Private mEnds() As String          ' their line ends
Private mMarks() As Long
Private mNotes() As String         ' the Attribute lines that hang on it, with their line ends
Private mTaken As Long             ' mVersion when the text was taken
Private mPlaced As Long            ' the version that mPlaceAt is for
Private mPlaceAt() As Long         ' after which lines the file has hidden ones, and how many
Private mPlaceOf() As Long
Private mPlaces As Long
Private mFree() As Long
Private mFreeCount As Long
Private mAt() As Long              ' line k is mPool(mAt(k))
Private mCount As Long
Private mUsed As Long
Private mEnd As String             ' the line end of new lines
Private mVersion As Long           ' another one after every change

Private Type Step
    L1 As Long
    C1 As Long
    Gone As String
    Came As String
    Group As Long
    Link As Long                   ' the same number in several texts: undone and repeated together (Spelling.RepeatOthers); 0: alone
    CaretL As Long
    CaretC As Long
    GoneNotes As String            ' what hung on its lines before and what after, with NextLine() between; "": nothing
    CameNotes As String
End Type
Private mSteps() As Step
Private mStepCount As Long
Private mNow As Long               ' the steps before it are done
Private mSavedAt As Long           ' mNow when it was saved; -1: that state cannot be reached any more
Private mGroup As Long
Private mDepth As Long
Private mTyping As Boolean         ' the last step was typing: the next letter joins it
' The text as the program that runs has it (ide/DESIGN.md "Changing code in break mode"). Keep takes it.
Private mWas() As Long             ' of each of mPool: the line that it was there, from 1; 0: it is new
Private mKeeps As Boolean
Private mKeptHead As String
Private mKept() As String          ' its lines, what hangs on them, and where the file had them
Private mKeptNotes() As String
Private mKeptAt() As Long
Private mKeptCount As Long
Private mKeptVersion As Long
Private mNowAt() As Long           ' Match: where each of its lines is now, -1: nowhere; as of the version
Private mMatched As Long

Private Function NextLine() As String
    NextLine = ChrW$(&HFDD0)       ' (no letter of any text)
End Function

Private Sub Class_Initialize()
    ReDim mNotes(0 To 63): ReDim mPlaceAt(0 To 7): ReDim mPlaceOf(0 To 7): mPlaced = -1
    ReDim mPool(0 To 63): ReDim mEnds(0 To 63): ReDim mMarks(0 To 63): ReDim mWas(0 To 63): ReDim mFree(0 To 63): ReDim mAt(0 To 63)
    ReDim mSteps(0 To 63)
    mEnd = vbCrLf
    mCount = 1
    mUsed = 1
End Sub

' ---------------------------------------------------------------- the lines

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Get Item(ByVal Index As Long) As String
    If Index >= 0 And Index < mCount Then Item = mPool(mAt(Index))
End Property

Public Property Get Version() As Long
    Version = mVersion
End Property

Public Property Get Mark(ByVal Index As Long) As Long
    If Index >= 0 And Index < mCount Then Mark = mMarks(mAt(Index))
End Property

Public Property Let Mark(ByVal Index As Long, ByVal Bits As Long)
    If Index < 0 Or Index >= mCount Then Exit Property
    If mMarks(mAt(Index)) = Bits Then Exit Property
    mMarks(mAt(Index)) = Bits
    RaiseEvent MarksChanged
End Property

Private Function NewLine(ByVal Text As String, ByVal Ending As String) As Long
    If mFreeCount > 0 Then
        mFreeCount = mFreeCount - 1
        NewLine = mFree(mFreeCount)
    Else
        If mUsed > UBound(mPool) Then ReDim Preserve mPool(0 To 2 * mUsed): ReDim Preserve mEnds(0 To 2 * mUsed): ReDim Preserve mMarks(0 To 2 * mUsed): ReDim Preserve mNotes(0 To 2 * mUsed): ReDim Preserve mWas(0 To 2 * mUsed)
        NewLine = mUsed
        mUsed = mUsed + 1
    End If
    mPool(NewLine) = Text
    mEnds(NewLine) = Ending
    mMarks(NewLine) = 0
    mWas(NewLine) = 0
    mNotes(NewLine) = ""
End Function

Private Sub DropLine(ByVal P As Long)
    If mFreeCount > UBound(mFree) Then ReDim Preserve mFree(0 To 2 * mFreeCount)
    mFree(mFreeCount) = P
    mFreeCount = mFreeCount + 1
    mPool(P) = "": mNotes(P) = ""
End Sub

' Takes a whole text: all lines, nothing to undo.
Public Sub Take(ByVal Text As String)
    Dim a As Long, p As Long, q As Long, n As Long, ending As String, crs As Long, lfs As Long, s As String, hidden As Boolean
    mUsed = 0: mCount = 0: mFreeCount = 0
    mKeeps = False
    mStepCount = 0: mNow = 0: mSavedAt = 0: mTyping = False
    a = 1
    n = Len(Text)
    Do
        ' the next line end: CR LF, LF or CR
        p = InStr(a, Text, vbLf)
        If q < a And q >= 0 Then q = InStr(a, Text, vbCr): If q = 0 Then q = -1
        If q > 0 And (q < p Or p = 0) Then
            If p = q + 1 Then ending = vbCrLf Else ending = vbCr
            p = q
        ElseIf p > 0 Then
            ending = vbLf
        Else
            ending = "": p = n + 1
        End If
        s = Mid$(Text, a, p - a)
        If HidesNotes And mCount > 0 Then hidden = (NoteName(s) <> "")
        If hidden Then
            mNotes(mAt(mCount - 1)) = mNotes(mAt(mCount - 1)) & s & ending
        Else
            If mCount > UBound(mAt) Then ReDim Preserve mAt(0 To 2 * mCount)
            mAt(mCount) = NewLine(s, ending)
            mCount = mCount + 1
        End If
        If ending = "" Then Exit Do
        If ending = vbCrLf Then crs = crs + 1 Else If ending = vbLf Then lfs = lfs + 1
        a = p + Len(ending)
    Loop
    If lfs > crs Then mEnd = vbLf Else mEnd = vbCrLf
    mVersion = mVersion + 1
    mTaken = mVersion
    RaiseEvent Changed(0, 1, mCount)
End Sub

Public Property Let LineEnd(ByVal Text As String)
    mEnd = Text
End Property

Public Property Get LineEnd() As String
    LineEnd = mEnd
End Property

' The whole text, without the head.
Public Function Whole() As String
    Dim sb As TextBuilder, k As Long, n As Long, s As String
    Set sb = New TextBuilder
    Place
    For k = 0 To mCount - 1
        sb.Append mPool(mAt(k))
        sb.Append mEnds(mAt(k))
        If n < mPlaces Then
            If mPlaceAt(n) = k Then
                n = n + 1
                s = Notes(k)
                If mEnds(mAt(k)) = "" Then sb.Append mEnd
                sb.Append s
                If k < mCount - 1 And Right$(s, 1) <> vbLf And Right$(s, 1) <> vbCr Then sb.Append mEnd
            End If
        End If
    Next
    Whole = sb.ToText()
End Function

Public Function Part(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal C2 As Long) As String
    Dim sb As TextBuilder, k As Long
    If L1 = L2 Then Part = Mid$(Item(L1), C1 + 1, C2 - C1): Exit Function
    Set sb = New TextBuilder
    sb.Append Mid$(Item(L1), C1 + 1)
    For k = L1 + 1 To L2
        sb.Append vbCrLf
        If k < L2 Then sb.Append Item(k) Else sb.Append Left$(Item(k), C2)
    Next
    Part = sb.ToText()
End Function

' ---------------------------------------------------------------- the hidden lines

' The first line of the statement that line L belongs to.
Private Function TopOf(ByVal L As Long) As Long
    Do While L > 0
        If Not GoesOn(mPool(mAt(L - 1))) Then Exit Do
        L = L - 1
    Loop
    TopOf = L
End Function

' Finds where the file has hidden lines: after the last line of the statement that they hang on, wherever the user has broken it.
Private Sub Place()
    Dim k As Long, n As Long, s As String, marks As Boolean
    If mPlaced = mVersion Then Exit Sub
    mPlaced = mVersion
    mPlaces = 0
    If Not HidesNotes Then Exit Sub
    For k = 0 To mCount - 1
        s = mNotes(mAt(k))
        If s <> "" Then n = n + LinesIn(s): If KeepsCopyMarks And mVersion <> mTaken Then marks = True
        If n > 0 Then
            If k = mCount - 1 Or Not GoesOn(mPool(mAt(k))) Then
                If marks Then n = LinesIn(Notes(k)): marks = False: If n = 0 Then GoTo Skip
                If mPlaces > UBound(mPlaceAt) Then ReDim Preserve mPlaceAt(0 To 2 * mPlaces): ReDim Preserve mPlaceOf(0 To 2 * mPlaces)
                mPlaceAt(mPlaces) = k: mPlaceOf(mPlaces) = n
                mPlaces = mPlaces + 1
                n = 0
            End If
        End If
Skip:
    Next
End Sub

Private Function LinesIn(ByVal Text As String) As Long
    If Text <> "" Then LinesIn = Len(Text) - Len(Replace(Text, vbLf, "")) + IIf(Right$(Text, 1) = vbLf, 0, 1)
End Function

' The hidden lines of the statement that ends in line L, with their line ends. After a change they have the name that the member has now.
Public Property Get Notes(ByVal L As Long) As String
    Dim k As Long, w() As String, s As String, nm As String, member As String, p As Long, top As Long
    top = TopOf(L)
    For k = top To L
        s = s & mNotes(mAt(k))
    Next
    If s <> "" And mVersion <> mTaken Then member = MemberIn(mPool(mAt(top)))
    If member <> "" Then
        w = Split(s, vbLf)
        For k = 0 To UBound(w)
            nm = NoteName(w(k), p)
            If nm <> "" And StrComp(Bare(nm), Bare(member), vbTextCompare) <> 0 Then
                ' (a copy of a procedure of the library that gets another name is one of its own)
                If IsCopyMark(w(k)) Then w(k) = NextLine() Else w(k) = Left$(w(k), p - 1) & member & Mid$(w(k), p + Len(nm))
            End If
        Next
        s = Replace(Replace(Join(w, vbLf), NextLine() & vbLf, ""), NextLine(), "")
    End If
    Notes = s
End Property

Private Function IsCopyMark(ByVal Text As String) As Boolean
    IsCopyMark = InStr(1, Text, ".UBE_CopyOf", vbTextCompare) > 0
End Function

Private Function Bare(ByVal Name As String) As String
    If Left$(Name, 1) = "[" Then Bare = Mid$(Name, 2, Len(Name) - 2) Else Bare = Name
End Function

' Other hidden lines for the statement that ends in line L; a step for Undo.
Public Property Let Notes(ByVal L As Long, ByVal Text As String)
    Dim top As Long, n As Long, s As String, after As String
    If Text = Notes(L) Then Exit Property
    top = TopOf(L): n = L - top
    s = Part(top, 0, L, 0)
    If Text <> "" Then after = String$(n, NextLine()) & Text
    NewStep top, 0, s, s, NotesAt(top, L), after, L, 0
    mTyping = False
    PutNotes top, n, after
    mVersion = mVersion + 1
    RaiseEvent Changed(top, n + 1, n + 1)
End Property

Private Function NotesAt(ByVal L1 As Long, ByVal L2 As Long) As String
    Dim k As Long, s As String, found As Boolean
    For k = L1 To L2
        If mNotes(mAt(k)) <> "" Then found = True: Exit For
    Next
    If Not found Then Exit Function
    For k = L1 To L2
        If k > L1 Then s = s & NextLine()
        s = s & mNotes(mAt(k))
    Next
    NotesAt = s
End Function

Private Sub PutNotes(ByVal L As Long, ByVal More As Long, ByVal Text As String)
    Dim k As Long, w() As String
    If Text <> "" Then w = Split(Text, NextLine())
    For k = 0 To More
        If Text = "" Then mNotes(mAt(L + k)) = "" Else mNotes(mAt(L + k)) = w(k)
    Next
End Sub

' Takes the hidden lines out of a text that comes in; List: what hangs on each line that stays. False: there were none.
Private Function Splits(ByRef Text As String, List() As String) As Boolean
    Dim w() As String, k As Long, n As Long, last As Long
    If InStr(1, Text, "attribute ", vbTextCompare) = 0 Then Exit Function
    w = Split(Text, vbCrLf)
    last = UBound(w)
    ReDim List(0 To last)
    For k = 1 To last
        If k < last And NoteName(w(k)) <> "" Then
            If KeepsCopyMarks Or Not IsCopyMark(w(k)) Then List(n) = List(n) & w(k) & mEnd
        Else
            n = n + 1
            w(n) = w(k)
        End If
    Next
    If n = last Then Exit Function
    ReDim Preserve w(0 To n)
    Text = Join(w, vbCrLf)
    Splits = True
End Function

' What hangs on the lines L1 to L1 + N after a change (List: what comes with the new text). What the first line had stays where its
' beginning is, what the last one had goes with its end.
Private Function NotesAfter(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal N As Long, List() As String) As String
    Dim first As String, front As String, stays As Boolean
    first = mNotes(mAt(L1))
    If L2 > L1 Then List(N) = List(N) & mNotes(mAt(L2))
    If first <> "" Then
        If L1 = L2 And N = 0 Then
            stays = True
        Else
            front = Left$(mPool(mAt(L1)), C1)
            If Trim$(front) <> "" Then
                stays = (Trim$(Mid$(mPool(mAt(L1)), C1 + 1)) = "")
                If Not stays Then stays = InStr(1, front, NoteName(Split(first, vbLf)(0)), vbTextCompare) > 0
            End If
        End If
        If stays Then
            List(0) = first & List(0)
        ElseIf L1 = L2 Then
            List(N) = List(N) & first
        End If
    End If
    NotesAfter = Join(List, NextLine())
    If Len(NotesAfter) = N Then NotesAfter = ""
End Function

' Line L as the file counts it, from 1.
Public Function FileLine(ByVal L As Long) As Long
    Dim k As Long, n As Long
    Place
    n = HeadLines + L + 1
    For k = 0 To mPlaces - 1
        If mPlaceAt(k) >= L Then Exit For
        n = n + mPlaceOf(k)
    Next
    FileLine = n
End Function

' And back: a hidden line counts as the one that it hangs on. It may be out of the text.
Public Function LineAt(ByVal InFile As Long) As Long
    Dim k As Long, n As Long
    Place
    n = InFile - HeadLines - 1
    For k = 0 To mPlaces - 1
        If n <= mPlaceAt(k) Then Exit For
        n = n - mPlaceOf(k)
        If n < mPlaceAt(k) Then n = mPlaceAt(k)
    Next
    LineAt = n
End Function

' As Part, with the hidden lines: for a copy that is put in elsewhere.
Public Function FullPart(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal C2 As Long) As String
    Dim sb As TextBuilder, k As Long, n As Long, s As String
    Place
    If L1 = L2 Or mPlaces = 0 Then FullPart = Part(L1, C1, L2, C2): Exit Function
    Set sb = New TextBuilder
    For k = L1 To L2 - 1
        sb.Append Mid$(Item(k), IIf(k = L1, C1, 0) + 1)
        sb.Append vbCrLf
        For n = 0 To mPlaces - 1
            If mPlaceAt(n) = k Then
                s = Notes(k)
                sb.Append s
                If Right$(s, 1) <> vbLf Then sb.Append vbCrLf
            End If
        Next
    Next
    sb.Append Left$(Item(L2), C2)
    FullPart = sb.ToText()
End Function

' ---------------------------------------------------------------- changes

' Replaces the text from (L1, C1) to (L2, C2) by Text; EndL, EndC: where the new text ends. Typing: it may join the step before.
Public Sub Change(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal C2 As Long, ByVal Text As String, _
    Optional ByRef EndL As Long, Optional ByRef EndC As Long, Optional ByVal Typing As Boolean)
    Dim gone As String, k As Long, n As Long, list() As String, brings As Boolean, before As String, after As String
    If InStr(Text, vbCr) > 0 Or InStr(Text, vbLf) > 0 Then Text = Replace(Replace(Replace(Text, vbCrLf, vbLf), vbCr, vbLf), vbLf, vbCrLf)
    If HidesNotes Then brings = Splits(Text, list)
    gone = Part(L1, C1, L2, C2)
    If gone = Text And Not brings Then EndL = L2: EndC = C2: Exit Sub
    If HidesNotes Then
        before = NotesAt(L1, L2)
        If brings Or before <> "" Then
            n = (Len(Text) - Len(Replace(Text, vbCrLf, ""))) \ 2
            If brings Then ReDim Preserve list(0 To n) Else ReDim list(0 To n)
            after = NotesAfter(L1, C1, L2, n, list)
        End If
        If gone = Text And after = before Then EndL = L2: EndC = C2: Exit Sub
    End If
    If mNow < mStepCount And mSavedAt > mNow Then mSavedAt = -1
    mStepCount = mNow
    If Typing And mTyping And gone = "" And mStepCount > 0 And mSavedAt <> mNow Then
        k = mStepCount - 1
        If mSteps(k).L1 = L1 And (mSteps(k).Gone = "" Or mSteps(k).Came <> "") And mSteps(k).C1 + Len(mSteps(k).Came) = C1 And InStr(mSteps(k).Came, vbLf) = 0 And Text <> " " Then
            mSteps(k).Came = mSteps(k).Came & Text
            DoChange L1, C1, L2, C2, Text, after, EndL, EndC
            Exit Sub
        End If
    End If
    NewStep L1, C1, gone, Text, before, after, L2, C2
    mTyping = Typing And InStr(Text, vbLf) = 0
    DoChange L1, C1, L2, C2, Text, after, EndL, EndC
End Sub

Private Sub NewStep(ByVal L1 As Long, ByVal C1 As Long, ByVal Gone As String, ByVal Came As String, ByVal GoneNotes As String, ByVal CameNotes As String, _
    ByVal CaretL As Long, ByVal CaretC As Long)
    If mNow < mStepCount And mSavedAt > mNow Then mSavedAt = -1
    mStepCount = mNow
    If mStepCount > UBound(mSteps) Then ReDim Preserve mSteps(0 To 2 * mStepCount)
    If mDepth = 0 Then mGroup = mGroup + 1
    With mSteps(mStepCount)
        .L1 = L1: .C1 = C1
        .Gone = Gone: .GoneNotes = GoneNotes
        .Came = Came: .CameNotes = CameNotes
        .Group = mGroup
        .Link = 0
        If mStepCount > 0 Then If mSteps(mStepCount - 1).Group = mGroup Then .Link = mSteps(mStepCount - 1).Link
        .CaretL = CaretL: .CaretC = CaretC
    End With
    mStepCount = mStepCount + 1
    mNow = mStepCount
End Sub

' What is changed until EndGroup is one step for the user. WithLast: it belongs to the last step.
Public Sub BeginGroup(Optional ByVal WithLast As Boolean)
    If mDepth = 0 Then
        If WithLast And mNow > 0 And mNow = mStepCount And mSavedAt <> mNow Then mGroup = mSteps(mNow - 1).Group Else mGroup = mGroup + 1
    End If
    mDepth = mDepth + 1
End Sub

Public Sub EndGroup()
    If mDepth > 0 Then mDepth = mDepth - 1
    mTyping = False
End Sub

' The last step belongs to those of other texts that get the same number.
Public Sub LinkLast(ByVal Number As Long)
    Dim k As Long
    For k = mNow - 1 To 0 Step -1
        If mSteps(k).Group <> mSteps(mNow - 1).Group Then Exit For
        mSteps(k).Link = Number
    Next
End Sub

' The number of the step that Undo (Back) or Redo does next.
Public Property Get NextLink(ByVal Back As Boolean) As Long
    If Back Then
        If mNow > 0 Then NextLink = mSteps(mNow - 1).Link
    ElseIf mNow < mStepCount Then
        NextLink = mSteps(mNow).Link
    End If
End Property

Public Sub StopTyping()
    mTyping = False
End Sub

' NotesText: what hangs on its lines then.
Private Sub DoChange(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal C2 As Long, ByVal Text As String, ByVal NotesText As String, ByRef EndL As Long, ByRef EndC As Long)
    Dim rows() As String, n As Long, old As Long, k As Long, front As String, rear As String, lastEnd As String, shift As Long
    front = Left$(Item(L1), C1)
    rear = Mid$(Item(L2), C2 + 1)
    lastEnd = mEnds(mAt(L2))
    If Text = "" Then ReDim rows(0 To 0) Else rows = Split(Text, vbCrLf)
    n = UBound(rows)
    old = L2 - L1
    shift = n - old
    If old > 0 And n = 0 And Trim$(front & Text) = "" Then
        ' (only the lines before the last one go: that one stays what it was)
        mMarks(mAt(L1)) = mMarks(mAt(L2)): mWas(mAt(L1)) = mWas(mAt(L2))
    End If
    If mCount + shift > UBound(mAt) Then ReDim Preserve mAt(0 To 2 * (mCount + shift))
    For k = L1 + 1 To L2
        DropLine mAt(k)
    Next
    If shift > 0 Then
        For k = mCount - 1 To L2 + 1 Step -1
            mAt(k + shift) = mAt(k)
        Next
    ElseIf shift < 0 Then
        For k = L2 + 1 To mCount - 1
            mAt(k + shift) = mAt(k)
        Next
    End If
    mCount = mCount + shift
    EndL = L1 + n
    EndC = Len(rows(n))
    If n = 0 Then EndC = EndC + C1
    For k = 1 To n
        mAt(L1 + k) = NewLine(rows(k), mEnd)
    Next
    If n > 0 Then
        ' whole lines put in before it push the line down, with its marks
        If Trim$(front) = "" And old = 0 And Trim$(rows(n)) = "" And Trim$(rear) <> "" Then
            mMarks(mAt(L1 + n)) = mMarks(mAt(L1)): mMarks(mAt(L1)) = 0
            mWas(mAt(L1 + n)) = mWas(mAt(L1)): mWas(mAt(L1)) = 0
        End If
    End If
    mPool(mAt(L1)) = front & rows(0)
    If n > 0 Or old > 0 Then mEnds(mAt(L1)) = mEnd
    mPool(mAt(L1 + n)) = mPool(mAt(L1 + n)) & rear
    mEnds(mAt(L1 + n)) = lastEnd
    If HidesNotes Then PutNotes L1, n, NotesText
    mVersion = mVersion + 1
    RaiseEvent Changed(L1, old + 1, n + 1)
End Sub

' ---------------------------------------------------------------- the text that the running program has

Private Function Most(ByVal A As Long, ByVal B As Long) As Long
    If A > B Then Most = A Else Most = B
End Function

' The program has the text as it is now.
Public Sub Keep()
    Dim k As Long, n As Long, inFile As Long
    Place
    mKeeps = True
    mKeptHead = Head: mKeptCount = mCount: mKeptVersion = mVersion: mMatched = -1
    ReDim mKept(0 To mCount): ReDim mKeptNotes(0 To mCount): ReDim mKeptAt(0 To mCount)
    inFile = HeadLines
    For k = 0 To mCount - 1
        inFile = inFile + 1
        mWas(mAt(k)) = k + 1
        mKept(k) = mPool(mAt(k))
        mKeptAt(k) = inFile
        If n < mPlaces Then If mPlaceAt(n) = k Then mKeptNotes(k) = Notes(k): inFile = inFile + mPlaceOf(n): n = n + 1
    Next
End Sub

' It is another text than the program has. (Only capitals: the program is the same.)
Public Property Get IsOther() As Boolean
    Dim k As Long
    If Not mKeeps Then Exit Property
    If mVersion = mKeptVersion And Head = mKeptHead Then Exit Property
    IsOther = True
    If mCount <> mKeptCount Or Head <> mKeptHead Then Exit Property
    Place
    For k = 0 To mCount - 1
        If mPool(mAt(k)) <> mKept(k) Then If Not IsSameCode(mPool(mAt(k)), mKept(k)) Then Exit Property
        If mNotes(mAt(k)) <> "" Or mKeptNotes(k) <> "" Then If NotesHere(k) <> mKeptNotes(k) Then Exit Property
    Next
    IsOther = False
End Property

Private Function NotesHere(ByVal L As Long) As String
    Dim n As Long
    For n = 0 To mPlaces - 1
        If mPlaceAt(n) = L Then NotesHere = Notes(L): Exit Function
    Next
End Function

' Finds where each line of that text is now. A line that was edited is the same line; one that went and came back (Undo, or cut and pasted) is
' found by its text.
Private Sub Match()
    Dim k As Long, a As Long, b As Long, isTaken() As Boolean
    If mMatched = mVersion Then Exit Sub
    mMatched = mVersion
    ReDim mNowAt(0 To mKeptCount): ReDim isTaken(0 To mCount)
    For k = 0 To mKeptCount - 1
        mNowAt(k) = -1
    Next
    For k = 0 To mCount - 1
        If mWas(mAt(k)) > 0 Then mNowAt(mWas(mAt(k)) - 1) = k: isTaken(k) = True
    Next
    ' between two lines that are known
    a = -1: b = -1
    For k = 0 To mKeptCount
        If k = mKeptCount Then
            MatchGap a + 1, k - 1, b + 1, mCount - 1, isTaken
        ElseIf mNowAt(k) > b Then
            ' (what MatchGap found lies before k)
            If k > a + 1 And mNowAt(k) > b + 1 Then MatchGap a + 1, k - 1, b + 1, mNowAt(k) - 1, isTaken
            a = k: b = mNowAt(k)
        End If
    Next
    MatchMoved isTaken
End Sub

' The lines A1 to A2 that were there, and B1 to B2 that are new: the most of them with the same text, in the same order.
Private Sub MatchGap(ByVal A1 As Long, ByVal A2 As Long, ByVal B1 As Long, ByVal B2 As Long, IsTaken() As Boolean)
    Dim n As Long, m As Long, i As Long, j As Long, t() As Long
    n = A2 - A1 + 1: m = B2 - B1 + 1
    If n <= 0 Or m <= 0 Then Exit Sub
    If CDbl(n) * m > 1000000 Then
        ' (too many to compare each with each)
        j = B1
        For i = A1 To A2
            If j <= B2 Then If SameLine(i, j) Then mNowAt(i) = j: IsTaken(j) = True: j = j + 1
        Next
        Exit Sub
    End If
    ReDim t(0 To n, 0 To m)
    For i = n - 1 To 0 Step -1
        For j = m - 1 To 0 Step -1
            If SameLine(A1 + i, B1 + j) Then
                t(i, j) = t(i + 1, j + 1) + 1
            Else
                t(i, j) = Most(t(i + 1, j), t(i, j + 1))
            End If
        Next
    Next
    i = 0: j = 0
    Do While i < n And j < m
        If SameLine(A1 + i, B1 + j) Then
            mNowAt(A1 + i) = B1 + j: IsTaken(B1 + j) = True
            i = i + 1: j = j + 1
        ElseIf t(i + 1, j) >= t(i, j + 1) Then
            i = i + 1
        Else
            j = j + 1
        End If
    Loop
End Sub

Private Function SameLine(ByVal Was As Long, ByVal Now As Long) As Boolean
    Dim s As String
    s = Trim$(mKept(Was))
    If s <> "" Then SameLine = (s = Trim$(mPool(mAt(Now))))
End Function

' Lines that were moved to another place: from each that is nowhere, the longest row of the same lines among the new ones, two at least.
Private Sub MatchMoved(IsTaken() As Boolean)
    Dim i As Long, j As Long, n As Long, best As Long, at As Long, tries As Long
    Do While i < mKeptCount
        best = 1
        If mNowAt(i) < 0 And Trim$(mKept(i)) <> "" And tries < 3000 Then
            tries = tries + 1
            at = -1
            For j = 0 To mCount - 1
                If Not IsTaken(j) Then
                    If SameLine(i, j) Then
                        n = 1
                        Do While i + n < mKeptCount And j + n < mCount
                            If mNowAt(i + n) >= 0 Or IsTaken(j + n) Then Exit Do
                            If Trim$(mKept(i + n)) <> Trim$(mPool(mAt(j + n))) Then Exit Do
                            n = n + 1
                        Loop
                        If n > best Then best = n: at = j
                    End If
                End If
            Next
            If at >= 0 Then
                For n = 0 To best - 1
                    mNowAt(i + n) = at + n: IsTaken(at + n) = True
                Next
            End If
        End If
        i = i + best
    Loop
End Sub

' For the compiler's -moved: "from-to>new ...", as the file counts. "": every line is where it was.
Public Function Moves() As String
    Dim k As Long, first As Long, n As Long, inFile As Long, j As Long, at() As Long, isSame As Boolean
    If Not mKeeps Then Exit Function
    Match
    Place
    ReDim at(0 To mCount)
    inFile = HeadLines
    For k = 0 To mCount - 1
        inFile = inFile + 1
        at(k) = inFile
        If n < mPlaces Then If mPlaceAt(n) = k Then inFile = inFile + mPlaceOf(n): n = n + 1
    Next
    isSame = True
    k = 0
    Do While k < mKeptCount
        If mNowAt(k) < 0 Then
            isSame = False
            k = k + 1
        Else
            first = k
            If at(mNowAt(k)) <> mKeptAt(k) Then isSame = False
            Do
                k = k + 1
                If k >= mKeptCount Then Exit Do
                If mNowAt(k) <> mNowAt(first) + k - first Then Exit Do
                j = mKeptAt(k) - mKeptAt(first)
                If j <> at(mNowAt(k)) - at(mNowAt(first)) Then Exit Do
            Loop
            Moves = Moves & mKeptAt(first) & "-" & mKeptAt(k - 1) & ">" & at(mNowAt(first)) & " "
        End If
    Loop
    If isSame Then Moves = "" Else If Moves = "" Then Moves = "1-1>0 "
End Function

' The line that was line InFile of the file that the program has; when it is gone, the one after it.
Public Function LineShown(ByVal InFile As Long) As Long
    Dim k As Long
    If Not mKeeps Then LineShown = LineAt(InFile): Exit Function
    If mVersion = mKeptVersion Then LineShown = LineAt(InFile): Exit Function
    Match
    For k = 0 To mKeptCount - 1
        If k = mKeptCount - 1 Then Exit For
        If mKeptAt(k + 1) > InFile Then Exit For
    Next
    Do While k < mKeptCount - 1
        If mNowAt(k) >= 0 Then Exit Do
        k = k + 1
    Loop
    LineShown = mNowAt(k)
    If LineShown < 0 Then LineShown = mCount - 1
End Function

' And back: the line of that file; 0: it is new.
Public Function LineThere(ByVal L As Long) As Long
    Dim k As Long
    If Not mKeeps Then LineThere = FileLine(L): Exit Function
    Match
    For k = 0 To mKeptCount - 1
        If mNowAt(k) = L Then LineThere = mKeptAt(k): Exit Function
    Next
End Function

' The lines of the text that the program has, L from 0, and which of them line L of now was (-1: it is new).
Public Property Get KeptCount() As Long
    If mKeeps Then KeptCount = mKeptCount
End Property

Public Property Get KeptItem(ByVal L As Long) As String
    KeptItem = mKept(L)
End Property

' The text that the program has is here again; one step for Undo, which brings the changes back. Only what differs is touched: the lines that stay keep
' their bookmarks and breakpoints, also when it is undone.
Public Sub PutKeptBack()
    Dim ks() As Long, nows() As Long, n As Long, j As Long, k As Long, a As Long, nextNow As Long, nextKept As Long, marks() As Long, isLast As Boolean
    If Not IsOther Then Exit Sub
    Match
    ReDim marks(0 To mKeptCount)
    For k = 0 To mKeptCount - 1
        If mNowAt(k) >= 0 Then marks(k) = mMarks(mAt(mNowAt(k)))
    Next
    n = Steady(ks, nows)
    mTyping = False
    BeginGroup
    nextNow = mCount: nextKept = mKeptCount: isLast = True
    For j = n - 1 To -1 Step -1
        If n = 0 Then Exit For
        a = -1: k = -1
        If j >= 0 Then a = nows(j): k = ks(j)
        ' what is between this line that stays and the next one: first the new lines go, then those that were there come (each by itself, or the next
        ' line would lose its marks)
        If isLast Then
            If nextNow > a + 1 Then Change a, Len(Item(a)), nextNow - 1, Len(Item(nextNow - 1)), ""
            If nextKept > k + 1 Then Change a, Len(Item(a)), a, Len(Item(a)), vbCrLf & KeptRows(k + 1, nextKept - 1)
        Else
            If nextNow > a + 1 Then Change a + 1, 0, nextNow, 0, ""
            If nextKept > k + 1 Then Change a + 1, 0, a + 1, 0, KeptRows(k + 1, nextKept - 1) & RowEnd(nextKept - 1)
        End If
        If a >= 0 Then If Item(a) <> mKept(k) Then Change a, 0, a, Len(Item(a)), mKept(k)
        nextNow = a: nextKept = k: isLast = False
    Next
    If Not IsKept() Then Change 0, 0, mCount - 1, Len(Item(mCount - 1)), KeptRows(0, mKeptCount - 1)
    EndGroup
    For k = 0 To mKeptCount - 1
        If k < mCount Then mMarks(mAt(k)) = marks(k)
    Next
    RaiseEvent MarksChanged
    If Not IsOther Then Keep
End Sub

' The most lines of that text (Ks, from 0) that are still here in the same order with the same hidden lines, and where (Nows). How many.
Private Function Steady(ByRef Ks() As Long, ByRef Nows() As Long) As Long
    Dim ends() As Long, before() As Long, n As Long, k As Long, low As Long, high As Long, half As Long
    ReDim ends(0 To mKeptCount): ReDim before(0 To mKeptCount): ReDim Ks(0 To mKeptCount): ReDim Nows(0 To mKeptCount)
    For k = 0 To mKeptCount - 1
        If mNowAt(k) >= 0 Then
            If NotesHere(mNowAt(k)) = mKeptNotes(k) Then
                ' (ends(i): the line that ends a row of i + 1 lines and is the first in the text now)
                low = 0: high = n
                Do While low < high
                    half = (low + high) \ 2
                    If mNowAt(ends(half)) < mNowAt(k) Then low = half + 1 Else high = half
                Loop
                before(k) = -1
                If low > 0 Then before(k) = ends(low - 1)
                ends(low) = k
                If low = n Then n = n + 1
            End If
        End If
    Next
    If n > 0 Then k = ends(n - 1)
    For low = n - 1 To 0 Step -1
        Ks(low) = k: Nows(low) = mNowAt(k)
        k = before(k)
    Next
    Steady = n
End Function

' The lines L1 to L2 of that text with their hidden lines, but what hangs on the last one.
Private Function KeptRows(ByVal L1 As Long, ByVal L2 As Long) As String
    Dim sb As TextBuilder, k As Long
    Set sb = New TextBuilder
    For k = L1 To L2
        sb.Append mKept(k)
        If k < L2 Then sb.Append RowEnd(k)
    Next
    KeptRows = sb.ToText()
End Function

' What follows line L of that text, up to the next line.
Private Function RowEnd(ByVal L As Long) As String
    RowEnd = vbCrLf & mKeptNotes(L)
    If mKeptNotes(L) <> "" And Right$(mKeptNotes(L), 1) <> vbLf Then RowEnd = RowEnd & vbCrLf
End Function

' It is that text, letter by letter.
Private Function IsKept() As Boolean
    Dim k As Long
    If mCount <> mKeptCount Then Exit Function
    Place
    For k = 0 To mCount - 1
        If mPool(mAt(k)) <> mKept(k) Then Exit Function
        If mNotes(mAt(k)) <> "" Or mKeptNotes(k) <> "" Then If NotesHere(k) <> mKeptNotes(k) Then Exit Function
    Next
    IsKept = True
End Function

' For taking one edit back: Undo until as many steps are left.
Public Property Get StepsDone() As Long
    StepsDone = mNow
End Property

Public Sub UndoTo(ByVal Steps As Long, ByRef L As Long, ByRef C As Long)
    Do While mNow > Steps
        If Not Undo(L, C) Then Exit Do
    Loop
End Sub

Public Property Get CanUndo() As Boolean
    CanUndo = mNow > 0
End Property

Public Property Get CanRedo() As Boolean
    CanRedo = mNow < mStepCount
End Property

' Takes back the last step; L, C: where the cursor goes.
Public Function Undo(ByRef L As Long, ByRef C As Long) As Boolean
    Dim g As Long, el As Long, ec As Long
    If mNow = 0 Then Exit Function
    mTyping = False
    g = mSteps(mNow - 1).Group
    Do While mNow > 0
        With mSteps(mNow - 1)
            If .Group <> g Then Exit Do
            Reach .L1, .C1, .Came, el, ec
            DoChange .L1, .C1, el, ec, .Gone, .GoneNotes, L, C
            L = .CaretL: C = .CaretC
        End With
        mNow = mNow - 1
    Loop
    Undo = True
End Function

Public Function Redo(ByRef L As Long, ByRef C As Long) As Boolean
    Dim g As Long, el As Long, ec As Long
    If mNow = mStepCount Then Exit Function
    mTyping = False
    g = mSteps(mNow).Group
    Do While mNow < mStepCount
        With mSteps(mNow)
            If .Group <> g Then Exit Do
            Reach .L1, .C1, .Gone, el, ec
            DoChange .L1, .C1, el, ec, .Came, .CameNotes, L, C
        End With
        mNow = mNow + 1
    Loop
    Redo = True
End Function

' Where a text ends that begins at (L, C).
Private Sub Reach(ByVal L As Long, ByVal C As Long, ByVal Text As String, ByRef EndL As Long, ByRef EndC As Long)
    Dim n As Long, p As Long, last As Long
    p = InStr(Text, vbCrLf)
    Do While p > 0
        n = n + 1
        last = p + 1
        p = InStr(p + 2, Text, vbCrLf)
    Loop
    EndL = L + n
    If n = 0 Then EndC = C + Len(Text) Else EndC = Len(Text) - last
End Sub

' ---------------------------------------------------------------- saved or not

Public Property Get Dirty() As Boolean
    Dirty = (mSavedAt <> mNow)
End Property

Public Sub Saved()
    mSavedAt = mNow
    mTyping = False
End Sub

' The state on the disk is another one, whatever is undone (a text from the recovery).
Public Sub NeverSaved()
    mSavedAt = -1
End Sub
