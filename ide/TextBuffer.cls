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
' Undo or Redo goes over a TakeAgain: what is not in this text (the state Number of ModuleDoc) changes places with what is there now.
Public Event WholeAsked(ByVal Number As Long)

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
    HasIds As Boolean              ' more than one line before or after: the numbers of both
    GoneIds() As Long
    CameIds() As Long
    Whole As Long                  ' the first step of a TakeAgain: its place in mWholes; 0: another step
End Type
Private Type WholeText             ' what a TakeAgain changes besides the lines; on the other side of it, as Undo and Redo go over it
    Ends() As String
    NewEnd As String
    State As Long
End Type
Private mWholes() As WholeText
Private mWholeCount As Long
Private mWasWhole As Boolean       ' the last Undo or Redo went over one
Private mSteps() As Step
Private mStepCount As Long
Private mNow As Long               ' the steps before it are done
Private mSavedAt As Long           ' mNow when it was saved; -1: that state cannot be reached any more
Private mGroup As Long
Private mDepth As Long
Private mTyping As Boolean         ' the last step was typing: the next letter joins it

' Every line has a number of its own, which it keeps: when it is edited, pushed about, taken away and brought back by Undo, or cut and pasted
' (ide/DESIGN.md "Texts"). Whatever is about a line asks where its number is now.
Private mIds() As Long             ' of each of mPool
Private mLastId As Long
Private mWhere() As Long           ' by number: the line, from 1; 0: it is not in the text. As of the version
Private mWhereFor As Long
Private mHeir() As Long            ' by number: the line that was at the place of one that is gone, when it went
Private mStamp() As Long           ' DropIds: the last change that the number was in
Private mStampNow As Long
Private mPlaceBook As LinePlaces   ' Places, for the version mBookFor and as many lines of the head
Private mBookFor As Long
Private mBookHead As Long
Private mLostId() As Long          ' lines that left with marks: these come back with them
Private mLostMarks() As Long
Private mLostCount As Long
Private mForced As Boolean         ' the rows mForceFirst to mForceLast of what Change brings are new lines, the others those that were there
Private mForceIds As Boolean       ' ... or are those of mGoal from line mForceLine on
Private mForceLine As Long
Private mForceFirst As Long
Private mForceLast As Long

' A text at one moment.
Private Type Picture1
    Head As String
    Count As Long
    Version As Long
    Row() As String                ' its lines, what hangs on them, where the file had them, and their numbers
    Notes() As String
    At() As Long
    Id() As Long
End Type
Private mKeeps As Boolean          ' mKept is the text as the program that is on has it (ide/DESIGN.md "Changing code in break mode")
Private mKept As Picture1
Private mHolds As Boolean          ' Hold: the text that a compiler works on
Private mHeld As Picture1
Private mGoal As Picture1          ' what Become makes of the text

Private Function NextLine() As String
    NextLine = ChrW$(&HFDD0)       ' (no letter of any text)
End Function

Private Sub Class_Initialize()
    ReDim mNotes(0 To 63): ReDim mPlaceAt(0 To 7): ReDim mPlaceOf(0 To 7): mPlaced = -1
    ReDim mPool(0 To 63): ReDim mEnds(0 To 63): ReDim mMarks(0 To 63): ReDim mIds(0 To 63): ReDim mFree(0 To 63): ReDim mAt(0 To 63)
    ReDim mSteps(0 To 63): ReDim mLostId(0 To 7): ReDim mLostMarks(0 To 7): ReDim mWhere(0 To 63)
    mEnd = vbCrLf
    mCount = 1
    mUsed = 1
    mLastId = 1
    mIds(0) = 1
    mWhereFor = -1
    ReDim mHeir(0 To 63): ReDim mStamp(0 To 63)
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

' The number of a line, and where the line with a number is: -1 nowhere.
Public Property Get LineId(ByVal Index As Long) As Long
    If Index >= 0 And Index < mCount Then LineId = mIds(mAt(Index))
End Property

Public Function LineOf(ByVal Id As Long) As Long
    Dim k As Long
    If mWhereFor <> mVersion Then
        mWhereFor = mVersion
        ReDim mWhere(0 To mLastId)
        For k = 0 To mCount - 1
            mWhere(mIds(mAt(k))) = k + 1
        Next
    End If
    LineOf = -1
    If Id > 0 And Id <= UBound(mWhere) Then LineOf = mWhere(Id) - 1
End Function

' Where the line is, or, when it is gone, the one at its place.
Public Function LineNear(ByVal Id As Long) As Long
    LineNear = LineOf(Id)
    Do While LineNear < 0 And Id > 0
        If Id > UBound(mHeir) Then Exit Do
        Id = mHeir(Id)
        LineNear = LineOf(Id)
    Loop
    If LineNear < 0 Then LineNear = 0
End Function

' The lines with the numbers Were gave way to those with Ids: what is not among these has the one at its place as heir.
' (That one is there; if it goes too, it gets an heir of its own, later. So the way from heir to heir always ends.)
Private Sub DropIds(ByRef Were() As Long, ByRef Ids() As Long)
    Dim k As Long, n As Long
    If mLastId > UBound(mHeir) Then ReDim Preserve mHeir(0 To 2 * mLastId): ReDim Preserve mStamp(0 To 2 * mLastId)
    mStampNow = mStampNow + 1
    For k = 0 To UBound(Ids): mStamp(Ids(k)) = mStampNow: Next
    For k = 0 To UBound(Were)
        If mStamp(Were(k)) <> mStampNow Then
            n = k
            If n > UBound(Ids) Then n = UBound(Ids)
            mHeir(Were(k)) = Ids(n)
        End If
    Next
End Sub

' The places of the lines as they are now, for the messages that will come about this text.
Public Function Places() As LinePlaces
    Dim at() As Long, k As Long, n As Long, inFile As Long
    If Not mPlaceBook Is Nothing Then If mBookFor = mVersion And mBookHead = HeadLines Then Set Places = mPlaceBook: Exit Function
    Place
    ReDim at(0 To mCount - 1)
    inFile = HeadLines
    For k = 0 To mCount - 1
        inFile = inFile + 1
        at(k) = inFile
        If n < mPlaces Then If mPlaceAt(n) = k Then inFile = inFile + mPlaceOf(n): n = n + 1
    Next
    Set mPlaceBook = New LinePlaces
    mPlaceBook.Take at, IdsAt(0, mCount - 1), mCount
    mBookFor = mVersion: mBookHead = HeadLines
    Set Places = mPlaceBook
End Function

' Lines that were cut or deleted come back without these marks.
Public Sub ForgetLost(ByVal Bits As Long)
    Dim k As Long
    For k = 0 To mLostCount - 1
        mLostMarks(k) = mLostMarks(k) And Not Bits
    Next
End Sub

Private Sub KeepMarks(ByVal P As Long)
    Dim k As Long
    If mMarks(P) = 0 Then Exit Sub
    For k = 0 To mLostCount - 1
        If mLostId(k) = mIds(P) Then Exit For
    Next
    If k = mLostCount Then
        If k > UBound(mLostId) Then ReDim Preserve mLostId(0 To 2 * k): ReDim Preserve mLostMarks(0 To 2 * k)
        mLostCount = k + 1
        mLostId(k) = mIds(P)
    End If
    mLostMarks(k) = mMarks(P)
    mMarks(P) = 0
End Sub

Private Sub TakeMarks(ByVal P As Long)
    Dim k As Long
    For k = 0 To mLostCount - 1
        If mLostId(k) = mIds(P) Then
            mMarks(P) = mLostMarks(k)
            mLostCount = mLostCount - 1
            mLostId(k) = mLostId(mLostCount): mLostMarks(k) = mLostMarks(mLostCount)
            Exit Sub
        End If
    Next
End Sub

Private Function NewId() As Long
    mLastId = mLastId + 1
    NewId = mLastId
End Function

Private Function NewLine(ByVal Text As String, ByVal Ending As String) As Long
    If mFreeCount > 0 Then
        mFreeCount = mFreeCount - 1
        NewLine = mFree(mFreeCount)
    Else
        If mUsed > UBound(mPool) Then ReDim Preserve mPool(0 To 2 * mUsed): ReDim Preserve mEnds(0 To 2 * mUsed): ReDim Preserve mMarks(0 To 2 * mUsed): ReDim Preserve mNotes(0 To 2 * mUsed): ReDim Preserve mIds(0 To 2 * mUsed)
        NewLine = mUsed
        mUsed = mUsed + 1
    End If
    mPool(NewLine) = Text
    mEnds(NewLine) = Ending
    mMarks(NewLine) = 0
    mIds(NewLine) = 0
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
    Dim a As Long, p As Long, q As Long, n As Long, ending As String, crs As Long, lfs As Long, s As String, hidden As Boolean, were() As Long
    were = IdsAt(0, mCount - 1)
    mUsed = 0: mCount = 0: mFreeCount = 0
    mLostCount = 0: mWhereFor = -1
    mKeeps = False: mHolds = False
    mStepCount = 0: mNow = 0: mSavedAt = 0: mTyping = False: mWholeCount = 0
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
            mIds(mAt(mCount)) = NewId()
            mCount = mCount + 1
        End If
        If ending = "" Then Exit Do
        If ending = vbCrLf Then crs = crs + 1 Else If ending = vbLf Then lfs = lfs + 1
        a = p + Len(ending)
    Loop
    If lfs > crs Then mEnd = vbLf Else mEnd = vbCrLf
    mVersion = mVersion + 1
    mTaken = mVersion
    DropIds were, IdsAt(0, mCount - 1)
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
    If n > 0 Then mSteps(mNow - 1).HasIds = True: mSteps(mNow - 1).GoneIds = IdsAt(top, L): mSteps(mNow - 1).CameIds = IdsAt(top, L)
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
    Dim gone As String, k As Long, n As Long, list() As String, brings As Boolean, before As String, after As String, ids() As Long, hasIds As Boolean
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
    hasIds = (L2 > L1 Or InStr(Text, vbLf) > 0)
    If hasIds Then ids = IdsAfter(L1, C1, L2, C2, Text)
    If Typing And mTyping And gone = "" And mStepCount > 0 And mSavedAt <> mNow Then
        k = mStepCount - 1
        If mSteps(k).L1 = L1 And (mSteps(k).Gone = "" Or mSteps(k).Came <> "") And mSteps(k).C1 + Len(mSteps(k).Came) = C1 And InStr(mSteps(k).Came, vbLf) = 0 And Text <> " " Then
            mSteps(k).Came = mSteps(k).Came & Text
            If hasIds Then mSteps(k).HasIds = True: mSteps(k).GoneIds = IdsAt(L1, L1): mSteps(k).CameIds = ids
            DoChange L1, C1, L2, C2, Text, after, EndL, EndC, hasIds, ids
            Exit Sub
        End If
    End If
    NewStep L1, C1, gone, Text, before, after, L2, C2
    If hasIds Then mSteps(mNow - 1).HasIds = True: mSteps(mNow - 1).GoneIds = IdsAt(L1, L2): mSteps(mNow - 1).CameIds = ids
    mTyping = Typing And InStr(Text, vbLf) = 0
    DoChange L1, C1, L2, C2, Text, after, EndL, EndC, hasIds, ids
End Sub

Private Function IdsAt(ByVal L1 As Long, ByVal L2 As Long) As Long()
    Dim r() As Long, k As Long
    ReDim r(0 To L2 - L1)
    For k = L1 To L2
        r(k - L1) = mIds(mAt(k))
    Next
    IdsAt = r
End Function

' Which lines the rows of Text will be, when it replaces what is from (L1, C1) to (L2, C2): a line goes on where something of it stays, or the same text
' stands again; one that was cut is itself where it is pasted.
Private Function IdsAfter(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal C2 As Long, ByVal Text As String) As Long()
    Dim r() As Long, rows() As String, a As Long, b As Long, p As Long, q As Long, k As Long
    If Text = "" Then ReDim rows(0 To 0) Else rows = Split(Text, vbCrLf)
    b = UBound(rows): p = L1: q = L2
    ReDim r(0 To b)
    If mForced Then
        For k = 0 To b
            If k < mForceFirst Then
                r(k) = mIds(mAt(L1))
            ElseIf k > mForceLast Then
                r(k) = mIds(mAt(L2))
            ElseIf mForceIds Then
                r(k) = mGoal.Id(mForceLine + k - mForceFirst)
            Else
                r(k) = NewId()
            End If
        Next
        IdsAfter = r
        Exit Function
    End If
    If Trim$(Left$(Item(L1), C1)) <> "" Then r(0) = mIds(mAt(L1)): a = 1: p = p + 1
    If b >= a And q >= p And Trim$(Mid$(Item(L2), C2 + 1)) <> "" Then r(b) = mIds(mAt(L2)): b = b - 1: q = q - 1
    If b - a = q - p Then
        For k = a To b: r(k) = mIds(mAt(p + k - a)): Next
    Else
        Do While a <= b And p <= q
            If Trim$(rows(a)) <> Trim$(Item(p)) Then Exit Do
            r(a) = mIds(mAt(p)): a = a + 1: p = p + 1
        Loop
        Do While a <= b And p <= q
            If Trim$(rows(b)) <> Trim$(Item(q)) Then Exit Do
            r(b) = mIds(mAt(q)): b = b - 1: q = q - 1
        Loop
        If a <= b And p > q Then
            For k = mNow - 1 To 0 Step -1
                If mNow - k > 200 Then Exit For
                If mSteps(k).HasIds And Len(mSteps(k).Gone) = Len(Text) Then If mSteps(k).Gone = Text Then Exit For
            Next
            If k >= 0 And mNow - k <= 200 Then
                For q = a To b
                    If LineOf(mSteps(k).GoneIds(q)) < 0 Then r(q) = mSteps(k).GoneIds(q)
                Next
            End If
        End If
    End If
    For k = 0 To UBound(r)
        If r(k) = 0 Then r(k) = NewId()
    Next
    IdsAfter = r
End Function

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
        .HasIds = False
        .Whole = 0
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

' NotesText: what hangs on its lines then. HasIds: and they are the ones with the numbers Ids (else there is one line, which stays).
Private Sub DoChange(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal C2 As Long, ByVal Text As String, ByVal NotesText As String, ByRef EndL As Long, ByRef EndC As Long, _
    ByVal HasIds As Boolean, ByRef Ids() As Long)
    Dim rows() As String, n As Long, old As Long, k As Long, front As String, rear As String, lastEnd As String, shift As Long, were() As Long
    front = Left$(Item(L1), C1)
    rear = Mid$(Item(L2), C2 + 1)
    lastEnd = mEnds(mAt(L2))
    If Text = "" Then ReDim rows(0 To 0) Else rows = Split(Text, vbCrLf)
    n = UBound(rows)
    old = L2 - L1
    shift = n - old
    If HasIds Then
        were = IdsAt(L1, L2)
        For k = L1 To L2: KeepMarks mAt(k): Next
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
    If HasIds Then
        For k = 0 To n
            mIds(mAt(L1 + k)) = Ids(k)
            If mLostCount > 0 Then TakeMarks mAt(L1 + k)
        Next
        DropIds were, Ids
    End If
    mPool(mAt(L1)) = front & rows(0)
    If n > 0 Or old > 0 Then mEnds(mAt(L1)) = mEnd
    mPool(mAt(L1 + n)) = mPool(mAt(L1 + n)) & rear
    mEnds(mAt(L1 + n)) = lastEnd
    If HidesNotes Then PutNotes L1, n, NotesText
    mVersion = mVersion + 1
    RaiseEvent Changed(L1, old + 1, n + 1)
End Sub

' ---------------------------------------------------------------- the text at another moment

' The text as it is now.
Private Function TakePicture() As Picture1
    Dim k As Long, n As Long, inFile As Long
    Place
    With TakePicture
        .Head = Head: .Count = mCount: .Version = mVersion
        ReDim .Row(0 To mCount): ReDim .Notes(0 To mCount): ReDim .At(0 To mCount): ReDim .Id(0 To mCount)
        inFile = HeadLines
        For k = 0 To mCount - 1
            inFile = inFile + 1
            .Row(k) = mPool(mAt(k))
            .At(k) = inFile
            .Id(k) = mIds(mAt(k))
            If n < mPlaces Then If mPlaceAt(n) = k Then .Notes(k) = Notes(k): inFile = inFile + mPlaceOf(n): n = n + 1
        Next
    End With
End Function

' A compiler works on the text as it is now: when it is done, KeepHeld says that the program has that one, whatever has changed meanwhile.
Public Sub Hold()
    mHeld = TakePicture()
    mHolds = True
End Sub

' The program has the text as it is now.
Public Sub Keep()
    mKept = TakePicture()
    mKeeps = True: mHolds = False
End Sub

Public Sub KeepHeld()
    If mHolds Then mKept = mHeld: mKeeps = True: mHolds = False Else Keep
End Sub

' It is another text than the program has. (Only capitals: the program is the same.)
Public Property Get IsOther() As Boolean
    Dim k As Long
    If Not mKeeps Then Exit Property
    If mVersion = mKept.Version And Head = mKept.Head Then Exit Property
    IsOther = True
    If mCount <> mKept.Count Or Head <> mKept.Head Then Exit Property
    Place
    For k = 0 To mCount - 1
        If mPool(mAt(k)) <> mKept.Row(k) Then If Not IsSameCode(mPool(mAt(k)), mKept.Row(k)) Then Exit Property
        If mNotes(mAt(k)) <> "" Or mKept.Notes(k) <> "" Then If NotesHere(k) <> mKept.Notes(k) Then Exit Property
    Next
    IsOther = False
End Property

Private Function NotesHere(ByVal L As Long) As String
    Dim n As Long
    For n = 0 To mPlaces - 1
        If mPlaceAt(n) = L Then NotesHere = Notes(L): Exit Function
    Next
End Function

' For the compiler's -moved: "from-to>new ...", as the file counts. "": every line is where it was.
Public Function Moves() As String
    Dim k As Long, first As Long, j As Long, isSame As Boolean, now() As Long, here As Picture1
    If Not mKeeps Then Exit Function
    here = TakePicture()
    ReDim now(0 To mKept.Count)
    For k = 0 To mKept.Count - 1
        now(k) = LineOf(mKept.Id(k))
    Next
    isSame = True
    k = 0
    Do While k < mKept.Count
        If now(k) < 0 Then
            isSame = False
            k = k + 1
        Else
            first = k
            If here.At(now(k)) <> mKept.At(k) Then isSame = False
            Do
                k = k + 1
                If k >= mKept.Count Then Exit Do
                If now(k) <> now(first) + k - first Then Exit Do
                j = mKept.At(k) - mKept.At(first)
                If j <> here.At(now(k)) - here.At(now(first)) Then Exit Do
            Loop
            Moves = Moves & mKept.At(first) & "-" & mKept.At(k - 1) & ">" & here.At(now(first)) & " "
        End If
    Loop
    If isSame Then Moves = "" Else If Moves = "" Then Moves = "1-1>0 "
End Function

' The line that was line InFile of the file that the program has; when it is gone, the one after it.
Public Function LineShown(ByVal InFile As Long) As Long
    Dim k As Long, low As Long, high As Long
    LineShown = -1
    If mKeeps Then If mVersion <> mKept.Version Then LineShown = 0
    If LineShown < 0 Then LineShown = LineAt(InFile): Exit Function
    ' (the last one that begins there or before)
    high = mKept.Count - 1
    Do While low < high
        k = (low + high + 1) \ 2
        If mKept.At(k) <= InFile Then low = k Else high = k - 1
    Loop
    For k = low To mKept.Count - 1
        LineShown = LineOf(mKept.Id(k))
        If LineShown >= 0 Then Exit Function
    Next
    LineShown = mCount - 1
End Function

' And back: the line of that file; 0: it is new.
Public Function LineThere(ByVal L As Long) As Long
    Dim k As Long, id As Long
    If Not mKeeps Then LineThere = FileLine(L): Exit Function
    id = LineId(L)
    For k = 0 To mKept.Count - 1
        If mKept.Id(k) = id Then LineThere = mKept.At(k): Exit Function
    Next
End Function

' The lines of the text that the program has, L from 0.
Public Property Get KeptCount() As Long
    If mKeeps Then KeptCount = mKept.Count
End Property

Public Property Get KeptItem(ByVal L As Long) As String
    KeptItem = mKept.Row(L)
End Property

' The text that the program has is here again; one step for Undo, which brings the changes back.
Public Sub PutKeptBack()
    If Not IsOther Then Exit Sub
    mGoal = mKept
    Become True
    If Not IsOther Then Keep
End Sub

' Some statements are again as the program has them, one step for Undo: those of NowLines (lines here, with commas between) go, and those that they were, and
' those of HadLines (lines of the program's file), come back. A Type is taken as a whole.
Public Sub PutLinesBack(ByVal NowLines As String, ByVal HadLines As String)
    Dim goes() As Boolean, comes() As Boolean, w() As String, k As Long, j As Long, n As Long, first As Long, last As Long, ofKept() As Long, spot As Long
    If Not mKeeps Then Exit Sub
    ReDim goes(0 To mCount): ReDim comes(0 To mKept.Count): ReDim ofKept(0 To mLastId)
    For k = 0 To mKept.Count - 1: ofKept(mKept.Id(k)) = k + 1: Next
    w = Split(HadLines, ",")
    For k = 0 To UBound(w)
        For j = mKept.Count - 1 To 1 Step -1
            If mKept.At(j) <= Val(w(k)) Then Exit For
        Next
        StatementAt True, j, first, last
        For j = first To last
            comes(j) = True
            If LineOf(mKept.Id(j)) >= 0 Then goes(LineOf(mKept.Id(j))) = True
        Next
    Next
    w = Split(NowLines, ",")
    For k = 0 To UBound(w)
        StatementAt False, Val(w(k)), first, last
        For j = first To last
            goes(j) = True
            If ofKept(mIds(mAt(j))) > 0 Then comes(ofKept(mIds(mAt(j))) - 1) = True
        Next
    Next
    Place
    n = mCount + mKept.Count
    ReDim mGoal.Row(0 To n): ReDim mGoal.Notes(0 To n): ReDim mGoal.Id(0 To n)
    mGoal.Count = 0
    spot = -1
    For k = 0 To mCount - 1
        If goes(k) And spot < 0 And UBound(w) = 0 And ofKept(mIds(mAt(k))) = 0 Then spot = mGoal.Count
        If Not goes(k) Then
            GoalLine mGoal.Count, mPool(mAt(k)), NotesHere(k), mIds(mAt(k))
        Else
            j = ofKept(mIds(mAt(k))) - 1
            If j >= 0 Then If comes(j) Then GoalLine mGoal.Count, mKept.Row(j), mKept.Notes(j), mKept.Id(j): comes(j) = False
        End If
    Next
    ' (those that are not here: in the place of the one that goes, else after the one that is before them in the program)
    For k = 0 To mKept.Count - 1
        If comes(k) And spot >= 0 Then
            GoalLine spot, mKept.Row(k), mKept.Notes(k), mKept.Id(k)
            spot = spot + 1
        ElseIf comes(k) Then
            last = -1
            For j = k - 1 To 0 Step -1
                For n = mGoal.Count - 1 To 0 Step -1
                    If mGoal.Id(n) = mKept.Id(j) Then last = n: Exit For
                Next
                If last >= 0 Then Exit For
            Next
            GoalLine last + 1, mKept.Row(k), mKept.Notes(k), mKept.Id(k)
        End If
    Next
    If mGoal.Count = 0 Then GoalLine 0, "", "", mIds(mAt(0))
    Become True
End Sub

Private Sub GoalLine(ByVal At As Long, ByVal Row As String, ByVal Notes As String, ByVal Id As Long)
    Dim k As Long
    For k = mGoal.Count To At + 1 Step -1
        mGoal.Row(k) = mGoal.Row(k - 1): mGoal.Notes(k) = mGoal.Notes(k - 1): mGoal.Id(k) = mGoal.Id(k - 1)
    Next
    mGoal.Row(At) = Row: mGoal.Notes(At) = Notes: mGoal.Id(At) = Id
    mGoal.Count = mGoal.Count + 1
End Sub

' The lines of the statement (or of the whole Type) that line L is of. Kept: of the program's text.
Private Sub StatementAt(ByVal Kept As Boolean, ByVal L As Long, ByRef First As Long, ByRef Last As Long)
    Dim n As Long, w As String
    n = IIf(Kept, mKept.Count, mCount)
    If L < 0 Then L = 0
    If L >= n Then L = n - 1
    First = L: Last = L
    Do While First > 0
        If Not GoesOn(RowAt(Kept, First - 1)) Then Exit Do
        First = First - 1
    Loop
    Do While Last < n - 1
        If Not GoesOn(RowAt(Kept, Last)) Then Exit Do
        Last = Last + 1
    Loop
    w = StartWords(RowAt(Kept, First), 2)
    If Not w Like "type ?*" Then Exit Sub
    Do While Last < n - 1
        Last = Last + 1
        If StartWords(RowAt(Kept, Last), 2) = "end type" Then Exit Do
    Loop
End Sub

' Both lines are of one statement, or of one Type.
Public Function IsInOne(ByVal L1 As Long, ByVal L2 As Long) As Boolean
    Dim first As Long, last As Long
    StatementAt False, L1, first, last
    IsInOne = (L2 >= first And L2 <= last)
End Function

Private Function RowAt(ByVal Kept As Boolean, ByVal L As Long) As String
    If Kept Then RowAt = mKept.Row(L) Else RowAt = mPool(mAt(L))
End Function

' The file has another text now (a change from outside), and this becomes it; one step for Undo, which brings this text back with its line ends, and by
' WholeAsked what belongs to it: State, not 0.
Public Sub TakeAgain(ByVal Text As String, Optional ByVal State As Long)
    Dim other As TextBuffer, k As Long
    BeginGroup
    If State <> 0 Then
        mTyping = False
        mWholeCount = mWholeCount + 1
        ReDim Preserve mWholes(0 To mWholeCount)
        mWholes(mWholeCount).State = State: mWholes(mWholeCount).NewEnd = mEnd
        mWholes(mWholeCount).Ends = EndsNow()
        NewStep 0, 0, "", "", "", "", 0, 0
        mSteps(mNow - 1).Whole = mWholeCount
    End If
    Set other = New TextBuffer
    other.HidesNotes = HidesNotes: other.KeepsCopyMarks = KeepsCopyMarks
    other.Take Text
    other.GiveGoal Me
    Become False
    mEnd = other.LineEnd
    For k = 0 To mCount - 1
        mEnds(mAt(k)) = other.EndOf(k)
    Next
    EndGroup
    mVersion = mVersion + 1
    Saved
End Sub

Private Function EndsNow() As String()
    Dim e() As String, k As Long
    ReDim e(0 To mCount)
    For k = 0 To mCount - 1: e(k) = mEnds(mAt(k)): Next
    EndsNow = e
End Function

' The lines are those of the other side of TakeAgain Number already: the rest. Ends, NewEnd: what was here.
Private Sub Exchange(ByVal Number As Long, ByRef Ends() As String, ByVal NewEnd As String)
    Dim k As Long
    With mWholes(Number)
        For k = 0 To mCount - 1
            If k <= UBound(.Ends) Then mEnds(mAt(k)) = .Ends(k)
        Next
        mEnd = .NewEnd
        .Ends = Ends: .NewEnd = NewEnd
        mVersion = mVersion + 1
        mWasWhole = True
        RaiseEvent WholeAsked(.State)
    End With
End Sub

' The last Undo or Redo went over a TakeAgain.
Public Property Get WasWhole() As Boolean
    WasWhole = mWasWhole
End Property

' The next Undo (Back) or Redo does.
Public Property Get NextIsWhole(ByVal Back As Boolean) As Boolean
    Dim k As Long
    If Not Back Then
        If mNow < mStepCount Then NextIsWhole = (mSteps(mNow).Whole <> 0)
        Exit Property
    End If
    For k = mNow - 1 To 0 Step -1
        If mSteps(k).Group <> mSteps(mNow - 1).Group Then Exit For
        If mSteps(k).Whole <> 0 Then NextIsWhole = True
    Next
End Property

Friend Sub GiveGoal(ByVal Dst As TextBuffer)
    Dst.TakeGoal Me
End Sub

Friend Sub TakeGoal(ByVal Src As TextBuffer)
    Dim k As Long
    mGoal.Count = Src.Count
    ReDim mGoal.Row(0 To mGoal.Count): ReDim mGoal.Notes(0 To mGoal.Count): ReDim mGoal.Id(0 To mGoal.Count)
    For k = 0 To mGoal.Count - 1
        mGoal.Row(k) = Src.Item(k)
        mGoal.Notes(k) = Src.NotesOn(k)
    Next
End Sub

Public Property Get EndOf(ByVal L As Long) As String
    EndOf = mEnds(mAt(L))
End Property

' What stands in the file after line L, hidden here.
Public Function NotesOn(ByVal L As Long) As String
    Place
    NotesOn = NotesHere(L)
End Function

' The text becomes mGoal. Only what differs is touched: the lines that stay keep their bookmarks and breakpoints, also when it is undone.
' ByIds: a line of it is the one with its number, and what has gone comes back with its number; else the lines with the same text are the same.
Private Sub Become(ByVal ByIds As Boolean)
    Dim ks() As Long, nows() As Long, n As Long, j As Long, k As Long, a As Long, following As Long
    Place
    If ByIds Then n = Steady(ks, nows) Else n = SameRows(ks, nows)
    mTyping = False
    BeginGroup
    If n = 0 Then
        Bring 0, 0, mCount - 1, Len(Item(mCount - 1)), GoalRows(0, mGoal.Count - 1), 0, 0, mGoal.Count - 1, ByIds
    Else
        ' first the lines that do not stay go (a line that only moved keeps its marks), then those between them come
        If nows(n - 1) < mCount - 1 Then Bring nows(n - 1), Len(Item(nows(n - 1))), mCount - 1, Len(Item(mCount - 1)), "", 0, 1, 0, ByIds
        For j = n - 1 To 0 Step -1
            If j > 0 Then a = nows(j - 1) Else a = -1
            If nows(j) > a + 1 Then Bring a + 1, 0, nows(j), 0, "", 0, 0, -1, ByIds
        Next
        following = mGoal.Count
        For j = n - 1 To -1 Step -1
            If j >= 0 Then k = ks(j) Else k = -1
            If following > k + 1 Then
                If j = n - 1 Then
                    Bring j, Len(Item(j)), j, Len(Item(j)), vbCrLf & GoalRows(k + 1, following - 1), k + 1, 1, following - k - 1, ByIds
                Else
                    Bring j + 1, 0, j + 1, 0, GoalRows(k + 1, following - 1) & RowEnd(following - 1), k + 1, 0, following - k - 2, ByIds
                End If
            End If
            If j >= 0 Then If Item(j) <> mGoal.Row(k) Then Change j, 0, j, Len(Item(j)), mGoal.Row(k)
            following = k
        Next
    End If
    If Not IsGoal() Then Bring 0, 0, mCount - 1, Len(Item(mCount - 1)), GoalRows(0, mGoal.Count - 1), 0, 0, mGoal.Count - 1, ByIds
    EndGroup
    RaiseEvent MarksChanged
End Sub

' A Change that brings lines of mGoal, the first of them line Line: they are the rows First to Last of Text, what is before and after them stays.
Private Sub Bring(ByVal L1 As Long, ByVal C1 As Long, ByVal L2 As Long, ByVal C2 As Long, ByVal Text As String, ByVal Line As Long, ByVal First As Long, ByVal Last As Long, ByVal ByIds As Boolean)
    mForced = True: mForceIds = ByIds
    mForceLine = Line: mForceFirst = First: mForceLast = Last
    Change L1, C1, L2, C2, Text
    mForced = False
End Sub

' The most lines of mGoal (Ks, from 0) that are still here in the same order with the same hidden lines, and where (Nows). How many.
Private Function Steady(ByRef Ks() As Long, ByRef Nows() As Long) As Long
    Dim ends() As Long, before() As Long, now() As Long, n As Long, k As Long, low As Long, high As Long, half As Long
    ReDim ends(0 To mGoal.Count): ReDim before(0 To mGoal.Count): ReDim now(0 To mGoal.Count): ReDim Ks(0 To mGoal.Count): ReDim Nows(0 To mGoal.Count)
    For k = 0 To mGoal.Count - 1
        now(k) = LineOf(mGoal.Id(k))
        If now(k) >= 0 Then
            If NotesHere(now(k)) = mGoal.Notes(k) Then
                ' (ends(i): the line that ends a row of i + 1 lines and is the first in the text now)
                low = 0: high = n
                Do While low < high
                    half = (low + high) \ 2
                    If now(ends(half)) < now(k) Then low = half + 1 Else high = half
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
        Ks(low) = k: Nows(low) = now(k)
        k = before(k)
    Next
    Steady = n
End Function

' The same by the text of the lines. Between two that are the same, as many lines as before count as the same ones, edited.
Private Function SameRows(ByRef Ks() As Long, ByRef Nows() As Long) As Long
    Dim hit() As Long, k As Long, a As Long, b As Long, j As Long, n As Long
    ReDim hit(0 To mGoal.Count): ReDim Ks(0 To mGoal.Count): ReDim Nows(0 To mGoal.Count)
    For k = 0 To mGoal.Count: hit(k) = -1: Next
    PairUp 0, mGoal.Count - 1, 0, mCount - 1, hit
    a = -1: b = -1
    hit(mGoal.Count) = mCount
    For k = 0 To mGoal.Count
        If hit(k) >= 0 Then
            If k - a = hit(k) - b Then
                For j = 1 To k - a - 1
                    If NotesHere(b + j) = mGoal.Notes(a + j) Then hit(a + j) = b + j
                Next
            End If
            a = k: b = hit(k)
        End If
    Next
    For k = 0 To mGoal.Count - 1
        If hit(k) >= 0 Then Ks(n) = k: Nows(n) = hit(k): n = n + 1
    Next
    SameRows = n
End Function

Private Function SameRow(ByVal K As Long, ByVal L As Long) As Boolean
    If mGoal.Row(K) = mPool(mAt(L)) Then
        If mGoal.Notes(K) = "" And mNotes(mAt(L)) = "" Then SameRow = True Else SameRow = (NotesHere(L) = mGoal.Notes(K))
    End If
End Function

' Hit: for the lines A1 to A2 of mGoal which of the lines B1 to B2 here are the same.
Private Sub PairUp(ByVal A1 As Long, ByVal A2 As Long, ByVal B1 As Long, ByVal B2 As Long, Hit() As Long)
    Dim n As Long, m As Long, i As Long, j As Long, t() As Long, d As Long, x As Long, tries As Long, found As Boolean
    Do While A1 <= A2 And B1 <= B2
        If Not SameRow(A1, B1) Then Exit Do
        Hit(A1) = B1: A1 = A1 + 1: B1 = B1 + 1
    Loop
    Do While A1 <= A2 And B1 <= B2
        If Not SameRow(A2, B2) Then Exit Do
        Hit(A2) = B2: A2 = A2 - 1: B2 = B2 - 1
    Loop
    n = A2 - A1 + 1: m = B2 - B1 + 1
    If n <= 0 Or m <= 0 Then Exit Sub
    If CDbl(n) * m <= 1000000 Then
        ReDim t(0 To n, 0 To m)
        For i = n - 1 To 0 Step -1
            For j = m - 1 To 0 Step -1
                If SameRow(A1 + i, B1 + j) Then
                    t(i, j) = t(i + 1, j + 1) + 1
                ElseIf t(i + 1, j) >= t(i, j + 1) Then
                    t(i, j) = t(i + 1, j)
                Else
                    t(i, j) = t(i, j + 1)
                End If
            Next
        Next
        i = 0: j = 0
        Do While i < n And j < m
            If SameRow(A1 + i, B1 + j) Then
                Hit(A1 + i) = B1 + j
                i = i + 1: j = j + 1
            ElseIf t(i + 1, j) >= t(i, j + 1) Then
                i = i + 1
            Else
                j = j + 1
            End If
        Loop
        Exit Sub
    End If
    ' (too many to compare each with each: after a difference, the nearest two places that go on the same)
    Do While A1 <= A2 And B1 <= B2
        If SameRow(A1, B1) Then
            Hit(A1) = B1: A1 = A1 + 1: B1 = B1 + 1
        Else
            found = False
            For d = 1 To 4000
                For x = 0 To d
                    If A1 + x <= A2 And B1 + d - x <= B2 Then
                        tries = tries + 1
                        If SameRow(A1 + x, B1 + d - x) Then If Len(Trim$(mGoal.Row(A1 + x))) > 8 Or x = 0 Or x = d Then found = True: Exit For
                    End If
                Next
                If found Or tries > 20000000 Then Exit For
            Next
            If Not found Then Exit Sub
            A1 = A1 + x: B1 = B1 + d - x
        End If
    Loop
End Sub

' The lines L1 to L2 of mGoal with their hidden lines, but what hangs on the last one.
Private Function GoalRows(ByVal L1 As Long, ByVal L2 As Long) As String
    Dim sb As TextBuilder, k As Long
    Set sb = New TextBuilder
    For k = L1 To L2
        sb.Append mGoal.Row(k)
        If k < L2 Then sb.Append RowEnd(k)
    Next
    GoalRows = sb.ToText()
End Function

' What follows line L of mGoal, up to the next line.
Private Function RowEnd(ByVal L As Long) As String
    RowEnd = vbCrLf & mGoal.Notes(L)
    If mGoal.Notes(L) <> "" And Right$(mGoal.Notes(L), 1) <> vbLf Then RowEnd = RowEnd & vbCrLf
End Function

' It is that text, letter by letter.
Private Function IsGoal() As Boolean
    Dim k As Long
    If mCount <> mGoal.Count Then Exit Function
    Place
    For k = 0 To mCount - 1
        If mPool(mAt(k)) <> mGoal.Row(k) Then Exit Function
        If mNotes(mAt(k)) <> "" Or mGoal.Notes(k) <> "" Then If NotesHere(k) <> mGoal.Notes(k) Then Exit Function
    Next
    IsGoal = True
End Function

' How many steps Undo can take back.
Public Property Get StepsDone() As Long
    StepsDone = mNow
End Property

Public Property Get CanUndo() As Boolean
    CanUndo = mNow > 0
End Property

Public Property Get CanRedo() As Boolean
    CanRedo = mNow < mStepCount
End Property

' Takes back the last step; L, C: where the cursor goes.
Public Function Undo(ByRef L As Long, ByRef C As Long) As Boolean
    Dim g As Long, el As Long, ec As Long, whole As Long, ends() As String, newEnd As String
    mWasWhole = False
    If mNow = 0 Then Exit Function
    mTyping = False
    If NextIsWhole(True) Then ends = EndsNow(): newEnd = mEnd
    g = mSteps(mNow - 1).Group
    Do While mNow > 0
        With mSteps(mNow - 1)
            If .Group <> g Then Exit Do
            If .Whole <> 0 Then
                whole = .Whole
            Else
                Reach .L1, .C1, .Came, el, ec
                DoChange .L1, .C1, el, ec, .Gone, .GoneNotes, L, C, .HasIds, .GoneIds
                L = .CaretL: C = .CaretC
            End If
        End With
        mNow = mNow - 1
    Loop
    If whole <> 0 Then Exchange whole, ends, newEnd
    Undo = True
End Function

Public Function Redo(ByRef L As Long, ByRef C As Long) As Boolean
    Dim g As Long, el As Long, ec As Long, whole As Long, ends() As String, newEnd As String
    mWasWhole = False
    If mNow = mStepCount Then Exit Function
    mTyping = False
    If NextIsWhole(False) Then ends = EndsNow(): newEnd = mEnd
    g = mSteps(mNow).Group
    Do While mNow < mStepCount
        With mSteps(mNow)
            If .Group <> g Then Exit Do
            If .Whole <> 0 Then
                whole = .Whole
            Else
                Reach .L1, .C1, .Gone, el, ec
                DoChange .L1, .C1, el, ec, .Came, .CameNotes, L, C, .HasIds, .CameIds
            End If
        End With
        mNow = mNow + 1
    Loop
    If whole <> 0 Then Exchange whole, ends, newEnd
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
