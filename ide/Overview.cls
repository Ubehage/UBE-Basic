VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Overview"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The code overview at the right of an editor, without its window (CodeMap has that): a module drawn small, as pixels in memory, and the sums for the
' mouse (ide/DESIGN.md "The code overview"). What was drawn of a line is kept until the line changes, so a key costs one line, and a step of scrolling the lines that come in.
Option Explicit

Public Enum MapColor
    mcPaper = 0
    mcInk = 1
    mcWord = 2
    mcComment = 3
    mcEdge = 4
    mcPage = 5             ' laid over the part that the editor shows
    mcChosen = 6           ' selected lines
    mcCaret = 7
    mcWrong = 8
    mcBreak = 9
    mcBook = 10
    mcCalling = 11
    mcRunning = 12
End Enum
Private Const COLORS As Long = 12

Private WithEvents mBuffer As TextBuffer
Private mTab As Long
Private mScale As Double                   ' pixels for one on a usual screen
Private mC(0 To COLORS) As Long            ' as the picture has them: blue lowest

' places
Private mW As Long, mH As Long             ' in pixels
Private mHigh As Long                      ' of a line
Private mRows As Long                      ' lines that are seen, also a part of one; mFull: without that
Private mFull As Long
Private mFirst As Long                     ' the first of them
Private mLeft As Long                      ' where the text begins; the signs are before it
Private mGrab As Long

' what the editor shows
Private mTotal As Long, mTop As Long, mPage As Long
Private mCaret As Long, mOther As Long, mRun As Long, mCall As Long
Private mWrongL() As Long, mWrongs As Long
Private mStrong As Long                    ' the mark: 0 as always, 1 the mouse is over it, 2 it is pulled

' the lines that are drawn: every row has a slot, which goes with its line
Private mSlot() As Long, mNext() As Long, mTaken() As Boolean
Private mGood() As Boolean                 ' by slot: it is as the text
Private mFrom() As Boolean, mTo() As Boolean       ' a comment goes on from the line before, and into the next
Private mInk() As Long                     ' mHigh * mW pixels for each slot, the uppermost row first: the colour, and above it the strength, 0 to 127

Private mShot() As Long                    ' the picture as it is shown, and as it is to be: the lowest row first
Private mMade() As Long
Private mAll As Boolean                    ' nothing of it is shown yet
Private mBack() As Long                    ' behind each row

Private mUpper(0 To 127) As Long, mLower(0 To 127) As Long      ' how much of its upper and lower half a letter fills

Private Sub Class_Initialize()
    Dim k As Long
    mTab = 4: mScale = 1
    For k = 33 To 127: mUpper(k) = 88: mLower(k) = 95: Next
    Weigh "acegmnopqrsuvwxyz", 34, 95
    Weigh "ij", 40, 60
    Weigh ".,_", 0, 46
    Weigh "-=+~", 34, 40
    Weigh "'""^`", 58, 0
    Weigh "()[]{}|/\", 60, 60
    Weigh ":;!?*<>", 40, 46
    mWrongs = 0
    ReDim mWrongL(0 To 7)
    Shape
End Sub

Private Sub Weigh(ByVal Letters As String, ByVal Up As Long, ByVal Low As Long)
    Dim k As Long
    For k = 1 To Len(Letters)
        mUpper(Asc(Mid$(Letters, k, 1))) = Up: mLower(Asc(Mid$(Letters, k, 1))) = Low
    Next
End Sub

Public Property Set Buffer(ByVal NewBuffer As TextBuffer)
    Set mBuffer = NewBuffer
    mFirst = 0
    Forget
End Property

' Width and height in pixels; PerUnit: how many of them one of a usual screen is.
Public Sub SetSize(ByVal Wide As Long, ByVal High As Long, ByVal PerUnit As Double)
    If Wide = mW And High = mH And PerUnit = mScale Then Exit Sub
    mW = Wide: mH = High: mScale = PerUnit
    Shape
End Sub

Public Sub SetColor(ByVal Which As MapColor, ByVal Color As Long)
    Color = (Color And 255) * 65536 + (Color And 65280) + (Color \ 65536 And 255)
    If mC(Which) <> Color Then mC(Which) = Color: Forget
End Sub

Public Property Let TabSize(ByVal Size As Long)
    If Size <> mTab Then mTab = Size: Forget
End Property

Private Sub Shape()
    Dim r As Long
    If mW < 1 Then mW = 1
    If mH < 1 Then mH = 1
    mHigh = Int(2 * mScale + 0.5)
    If mHigh < 1 Then mHigh = 1
    mLeft = Int(6 * mScale + 0.5)
    mFull = mH \ mHigh
    mRows = (mH + mHigh - 1) \ mHigh
    ReDim mSlot(0 To mRows): ReDim mNext(0 To mRows): ReDim mTaken(0 To mRows): ReDim mGood(0 To mRows): ReDim mFrom(0 To mRows): ReDim mTo(0 To mRows): ReDim mBack(0 To mRows)
    ReDim mInk(0 To mRows * mHigh * mW)
    ReDim mShot(0 To mH * mW): ReDim mMade(0 To mH * mW)
    For r = 0 To mRows: mSlot(r) = r: Next
    mAll = True
End Sub

' Nothing that was drawn is of use any more.
Private Sub Forget()
    Dim r As Long
    For r = 0 To mRows: mGood(r) = False: Next
End Sub

' ---------------------------------------------------------------- the lines go with the text

Private Sub mBuffer_Changed(ByVal First As Long, ByVal Removed As Long, ByVal Added As Long)
    Dim r As Long
    If First >= mFirst + mRows Then Exit Sub
    If Added = Removed Then
        For r = First - mFirst To First - mFirst + Added - 1
            If r >= 0 And r < mRows Then mGood(mSlot(r)) = False
        Next
    Else
        Keep mFirst, First, Added, Added - Removed
    End If
End Sub

' The rows begin with line NewFirst now. The lines Added lines from First on are new, and those below them have moved by Shift.
Private Sub Keep(ByVal NewFirst As Long, ByVal First As Long, ByVal Added As Long, ByVal Shift As Long)
    Dim r As Long, l As Long, k As Long, free As Long
    For r = 0 To mRows - 1: mTaken(r) = False: Next
    For r = 0 To mRows - 1
        mNext(r) = -1
        l = NewFirst + r
        If l >= First Then If l >= First + Added Then l = l - Shift Else l = -1
        k = l - mFirst
        If l >= 0 And k >= 0 And k < mRows Then mNext(r) = mSlot(k): mTaken(mSlot(k)) = True
    Next
    For r = 0 To mRows - 1
        If mNext(r) < 0 Then
            Do While mTaken(free): free = free + 1: Loop
            mGood(free) = False
            mNext(r) = free
            free = free + 1
        End If
    Next
    For r = 0 To mRows - 1: mSlot(r) = mNext(r): Next
    mFirst = NewFirst
End Sub

' ---------------------------------------------------------------- drawing

' What the editor shows now: of Total lines (with the empty ones below the text) the ones from Top on, Page of them; the cursor and the other end of what
' is selected; the running statement and the call that is shown, -1: none; the lines with mistakes. True: the picture is another one from row Y1 to row Y2.
Public Function Follow(ByVal Total As Long, ByVal Top As Long, ByVal Page As Long, ByVal Caret As Long, ByVal Other As Long, ByVal RunLine As Long, ByVal CallLine As Long, _
    ByRef WrongL() As Long, ByVal Wrongs As Long, ByRef Y1 As Long, ByRef Y2 As Long) As Boolean
    Dim k As Long
    mTotal = Total: mTop = Top: mPage = Page
    mCaret = Caret: mOther = Other: mRun = RunLine: mCall = CallLine
    If Wrongs > UBound(mWrongL) Then ReDim mWrongL(0 To 2 * Wrongs)
    For k = 0 To Wrongs - 1: mWrongL(k) = WrongL(k): Next
    mWrongs = Wrongs
    Follow = Again(Y1, Y2)
End Function

' The mark stands out more: 1 the mouse is over it, 2 it is pulled.
Public Property Let Strong(ByVal How As Long)
    mStrong = How
End Property

Public Property Get Strong() As Long
    Strong = mStrong
End Property

' The picture once more, with what Follow said.
Public Function Again(ByRef Y1 As Long, ByRef Y2 As Long) As Boolean
    Dim r As Long, f As Long, goesIn As Boolean
    If mBuffer Is Nothing Then Exit Function
    f = FirstFor(mTop)
    If f <> mFirst Then Keep f, &H7FFFFFFF, 0, 0
    For r = 0 To mRows - 1
        f = mSlot(r)
        If r = 0 Then goesIn = ComesIn(mFirst) Else goesIn = mTo(mSlot(r - 1))
        If Not mGood(f) Or mFrom(f) <> goesIn Then DrawText f, mFirst + r, goesIn
    Next
    Behind
    Lay
    Signs
    Again = Differs(Y1, Y2)
End Function

' The editor shows the whole of a long text while it goes from one end to the other, and so does this: both reach their ends together.
Private Function FirstFor(ByVal Top As Long) As Long
    If mTotal <= mFull Or mTotal <= mPage Then Exit Function
    FirstFor = CLng(CDbl(Top) * (mTotal - mFull) / (mTotal - mPage))
    If FirstFor > mTotal - mFull Then FirstFor = mTotal - mFull
    If FirstFor < 0 Then FirstFor = 0
End Function

' Line L belongs to a comment that began before it.
Private Function ComesIn(ByVal L As Long) As Boolean
    Dim k As Long
    k = L
    Do While k > 0
        If Not GoesOn(mBuffer.Item(k - 1)) Then Exit Do
        k = k - 1
    Loop
    Do While k < L
        If EndsInComment(mBuffer.Item(k)) Then ComesIn = True: Exit Function
        k = k + 1
    Loop
End Function

' The text of line L into a slot.
Private Sub DrawText(ByVal Slot As Long, ByVal L As Long, ByVal GoesIn As Boolean)
    Dim t As String, p() As Piece, n As Long, k As Long, j As Long, c As Long, col As Long, a As Long, x As Long, x1 As Long, x2 As Long, y As Long, tint As Long, up As Long, low As Long, s As Long, wide As Long
    a = Slot * mHigh * mW
    For k = a To a + mHigh * mW - 1: mInk(k) = 0: Next
    mGood(Slot) = True: mFrom(Slot) = GoesIn: mTo(Slot) = False
    t = mBuffer.Item(L)
    If t = "" Then Exit Sub
    n = Pieces(t, p, GoesIn)
    If GoesOn(t) Then mTo(Slot) = GoesIn: If n > 0 Then If p(n - 1).Kind = PC_COMMENT Then mTo(Slot) = True
    j = 1
    For k = 0 To n - 1
        Select Case p(k).Kind
        Case PC_WORD: tint = mC(mcWord)
        Case PC_COMMENT: tint = mC(mcComment)
        Case Else: tint = mC(mcInk)
        End Select
        Do While j < p(k).At + p(k).Size
            c = AscW(Mid$(t, j, 1)) And 65535
            wide = 1
            If c = 9 Then
                wide = mTab - col Mod mTab
            ElseIf c >= 4352 Then
                wide = 2
            End If
            If c > 32 And c <> 160 Then
                If c < 128 Then up = mUpper(c): low = mLower(c) Else up = 80: low = 90
                x1 = mLeft + Int(col * mScale + 0.5): x2 = mLeft + Int((col + wide) * mScale + 0.5) - 1
                If x1 >= mW Then Exit Sub
                If x2 < x1 Then x2 = x1
                If x2 >= mW Then x2 = mW - 1
                For y = 0 To mHigh - 1
                    If mHigh > 2 And y = mHigh - 1 Then s = low \ 4 Else If 2 * y + 1 < mHigh Then s = up Else s = low
                    If s > 0 Then
                        For x = x1 To x2: mInk(a + y * mW + x) = tint Or s * &H1000000: Next
                    End If
                Next
            End If
            col = col + wide
            j = j + 1
        Loop
    Next
End Sub

' Color over Under, Part of 128.
Private Function Mixed(ByVal Under As Long, ByVal Color As Long, ByVal Part As Long) As Long
    Dim a As Long, b As Long
    ' (red and blue together: between them there is room for what each of them carries)
    a = ((Under And &HFF00FF) * (128 - Part) + (Color And &HFF00FF) * Part) \ 128 And &HFF00FF
    b = ((Under And &HFF00&) * (128 - Part) + (Color And &HFF00&) * Part) \ 128 And &HFF00&
    Mixed = a Or b
End Function

' The colour behind each row.
Private Sub Behind()
    Dim r As Long, l As Long, k As Long, a As Long, b As Long
    For r = 0 To mRows - 1
        l = mFirst + r
        mBack(r) = mC(mcPaper)
        If l >= mTop And l < mTop + mPage Then mBack(r) = Mixed(mBack(r), mC(mcPage), 24 + 12 * mStrong)
    Next
    If mCaret < mOther Then a = mCaret: b = mOther Else a = mOther: b = mCaret
    If a < b Then
        For r = a - mFirst To b - mFirst
            If r >= 0 And r < mRows Then mBack(r) = mC(mcChosen)
        Next
    End If
    PutBack mCaret, mcCaret, 64
    For k = 0 To mWrongs - 1: PutBack mWrongL(k), mcWrong, 20: Next
    PutBack mCall, mcCalling, 90
    PutBack mRun, mcRunning, 110
End Sub

Private Sub PutBack(ByVal L As Long, ByVal Which As MapColor, ByVal Part As Long)
    If L >= mFirst And L < mFirst + mRows Then mBack(L - mFirst) = Mixed(mBack(L - mFirst), mC(Which), Part)
End Sub

' The text over what is behind it.
Private Sub Lay()
    Dim y As Long, r As Long, x As Long, a As Long, b As Long, back As Long, c As Long, lastC As Long, lastMade As Long
    For y = 0 To mH - 1
        r = y \ mHigh
        back = mBack(r)
        a = mSlot(r) * mHigh * mW + (y - r * mHigh) * mW
        b = (mH - 1 - y) * mW
        lastC = 0: lastMade = back
        For x = 0 To mW - 1
            c = mInk(a + x)
            If c <> lastC Then
                lastC = c
                If c = 0 Then lastMade = back Else lastMade = Mixed(back, c And &HFFFFFF, c \ &H1000000)
            End If
            mMade(b + x) = lastMade
        Next
        mMade(b) = mC(mcEdge)
    Next
End Sub

' Breakpoints, bookmarks and the running line at the left, mistakes at the right.
Private Sub Signs()
    Dim r As Long, m As Long, k As Long, size As Long
    size = Int(4 * mScale + 0.5)
    For r = 0 To mRows - 1
        m = mBuffer.Mark(mFirst + r)
        If (m And 3) <> 0 Then
            If (m And 1) <> 0 Then Sign mFirst + r, 1, size, mcBook
            If (m And 2) <> 0 Then Sign mFirst + r, 1, size, mcBreak
        End If
    Next
    For k = 0 To mWrongs - 1: Sign mWrongL(k), mW - size, size, mcWrong: Next
    Sign mCall, 1, size, mcCalling
    Sign mRun, 1, size, mcRunning
End Sub

Private Sub Sign(ByVal L As Long, ByVal X As Long, ByVal Size As Long, ByVal Which As MapColor)
    Dim y As Long, y0 As Long, k As Long
    If L < mFirst Or L >= mFirst + mRows Then Exit Sub
    y0 = (L - mFirst) * mHigh + (mHigh - Size) \ 2
    If y0 < 0 Then y0 = 0
    If y0 > mH - Size Then y0 = mH - Size
    If y0 < 0 Or X < 0 Or X + Size > mW Then Exit Sub
    For y = y0 To y0 + Size - 1
        For k = (mH - 1 - y) * mW + X To (mH - 1 - y) * mW + X + Size - 1: mMade(k) = mC(Which): Next
    Next
End Sub

' What is made becomes what is shown. False: it is the same.
Private Function Differs(ByRef Y1 As Long, ByRef Y2 As Long) As Boolean
    Dim a As Long, b As Long, k As Long, n As Long
    n = mH * mW
    b = n - 1
    If Not mAll Then
        Do While a < n
            If mShot(a) <> mMade(a) Then Exit Do
            a = a + 1
        Loop
        If a = n Then Exit Function
        Do While mShot(b) = mMade(b): b = b - 1: Loop
    End If
    mAll = False
    Y2 = mH - 1 - a \ mW: Y1 = mH - 1 - b \ mW
    For k = a To b: mShot(k) = mMade(k): Next
    Differs = True
End Function

' Where the pixels of the rows that end with Y2 begin.
Public Function PixelsAt(ByVal Y2 As Long) As LongPtr
    PixelsAt = VarPtr(mShot((mH - 1 - Y2) * mW))
End Function

' One pixel, for the tests: blue lowest.
Public Property Get Pixel(ByVal X As Long, ByVal Y As Long) As Long
    Pixel = mShot((mH - 1 - Y) * mW + X)
End Property

Public Property Get FirstLine() As Long
    FirstLine = mFirst
End Property

Public Property Get LineHigh() As Long
    LineHigh = mHigh
End Property

' ---------------------------------------------------------------- the mouse

Public Property Get MarkAt() As Long
    MarkAt = (mTop - mFirst) * mHigh
End Property

Public Function IsOnMark(ByVal Y As Long) As Boolean
    IsOnMark = (Y >= MarkAt And Y < MarkAt + mPage * mHigh)
End Function

' The first line to show so that the line at Y stands in the middle.
Public Function TopFor(ByVal Y As Long) As Long
    TopFor = Within(mFirst + Y \ mHigh - mPage \ 2)
End Function

' The mark is taken hold of at Y, and is pulled to Y: the first line to show then.
Public Sub Grab(ByVal Y As Long)
    mGrab = Y - MarkAt
End Sub

Public Function Pulled(ByVal Y As Long) As Long
    Dim at As Double
    at = (Y - mGrab) / mHigh
    If mTotal > mFull And mFull > mPage Then at = at * (mTotal - mPage) / (mFull - mPage)
    If at < 0 Then at = 0
    If at > mTotal Then at = mTotal
    Pulled = Within(CLng(at))
End Function

Private Function Within(ByVal Top As Long) As Long
    If Top > mTotal - mPage Then Top = mTotal - mPage
    If Top < 0 Then Top = 0
    Within = Top
End Function
